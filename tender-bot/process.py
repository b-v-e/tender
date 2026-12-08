# -*- coding: utf-8 -*-
"""Обработка входящего КП: парсинг xlsx → матчинг → результирующий xlsx."""
import json
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from etl import parse_sheet, norm_key, map_object, map_worktype
from matcher import Matcher

FILL = {
    "exact": PatternFill("solid", fgColor="C6EFCE"),
    "close": PatternFill("solid", fgColor="FFEB9C"),
    "none":  PatternFill("solid", fgColor="FFC7CE"),
}
STATUS_RU = {"exact": "аналог", "close": "близкий вариант", "none": "нет аналога"}

HEADERS = ["№", "Наименование", "Ед. изм.", "Кол-во", "Цена поставщика",
           "Ист. цена (последняя)", "Медиана", "Мин", "Макс", "Источников",
           "Дата ист. КП", "Объект", "Поставщик (ист.)", "Файл-источник", "Строка",
           "Откл. поставщика, %", "Статус", "Совпавшая позиция базы"]


def parse_incoming(path, sheet=None):
    """Возвращает (sheet_name, meta, items, colmap) с позициями входящего КП (цены не обязательны).
    sheet — явный выбор листа (из чата); иначе лучший по эвристике."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    best, best_score = (None, None, [], None), 0.0
    try:
        for sn in wb.sheetnames[:12]:
            if sheet is not None and sn != sheet:
                continue
            meta, items, cm = parse_sheet(wb[sn], os.path.basename(path), require_price=False)
            score = len(items) * (1.5 if "кп" in sn.lower() else 1.0)
            if score > best_score:
                best, best_score = (sn, meta, items, cm), score
    finally:
        wb.close()
    return best


def list_sheets(path):
    """Листы-кандидаты для проверки: [{name, n}] + имя лучшего по эвристике."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out, best, best_score = [], None, 0.0
    try:
        for sn in wb.sheetnames[:12]:
            _meta, items, _cm = parse_sheet(wb[sn], os.path.basename(path), require_price=False)
            if items:
                out.append({"name": sn, "n": len(items)})
                score = len(items) * (1.5 if "кп" in sn.lower() else 1.0)
                if score > best_score:
                    best, best_score = sn, score
    finally:
        wb.close()
    return out, best


def run_matching(items, db_path, use_llm=True, progress=None):
    """Общий этап: матчинг всех позиций + LLM-арбитр. Возвращает results[].
    progress(p: int) — колбэк процента выполнения (5..80)."""
    def prog(p):
        if progress:
            try:
                progress(int(p))
            except Exception:
                pass
    m = Matcher(db_path)
    results = []
    for i, it in enumerate(items):
        results.append(m.match(it["name"], it["unit"]))
        if i % 10 == 0:
            prog(5 + 30 * i / max(1, len(items)))
    prog(35)
    if use_llm:
        from concurrent.futures import ThreadPoolExecutor
        from matcher import llm_config
        bs = llm_config().get("batch_size", 15)
        idxs = [i for i, r in enumerate(results) if r["status"] != "exact" and r["cands"]]
        batches = [idxs[b:b + bs] for b in range(0, len(idxs), bs)]

        def judge(batch):
            payload = [(items[i]["name"], items[i]["unit"], results[i]["cands"]) for i in batch]
            return m.llm_judge(payload)

        all_verdicts = [None] * len(batches)
        done = 0
        from concurrent.futures import as_completed
        with ThreadPoolExecutor(max_workers=4) as pool:
            futs = {pool.submit(judge, b): bi for bi, b in enumerate(batches)}
            for f in as_completed(futs):
                all_verdicts[futs[f]] = f.result()
                done += 1
                prog(35 + 45 * done / max(1, len(batches)))
        for batch, verdicts in zip(batches, all_verdicts):
            if verdicts is None:
                continue
            for i, v in zip(batch, verdicts):
                best, close, conf = v[0], v[1], v[2]
                note = v[3] if len(v) > 3 else None
                cands = results[i]["cands"]
                if best is not None and 0 <= best < len(cands):
                    chosen = [cands[best]] + [c for c in cands if c is not cands[best]]
                    results[i]["status"] = "close" if close else "exact"
                    results[i]["agg"] = Matcher.aggregate(chosen)
                    results[i]["alternatives"] = chosen[1:4]
                    results[i]["conf"] = conf
                    results[i]["note"] = note
                elif best == -1 and results[i]["status"] == "close":
                    results[i]["status"] = "none"
                    results[i]["agg"] = None
                    results[i]["alternatives"] = cands[:3]
    return m, results


def fmt_price(p):
    return f"{p:,.2f}".replace(",", " ").replace(".00", "") if p is not None else "—"


def annotate_kp(path, db_path, out_path, use_llm=True, sheet=None, progress=None):
    """Правит исходный файл КП:
    - неверная цена: зачёркнутая красная + с новой строки верная (последняя согласованная);
    - пустая цена: проставляется синим;
    - примечание бота — в новом столбце справа от таблицы."""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Alignment as XAlign, Font as XFont
    from openpyxl.utils import get_column_letter

    def prog(p):
        if progress:
            try:
                progress(int(p))
            except Exception:
                pass

    prog(2)
    sheet, meta, items, cm = parse_incoming(path, sheet=sheet)
    if not items:
        return {"ok": False, "error": "Не удалось найти табличную часть КП (шапка «Наименование / Ед.изм / …»)."}
    m, results = run_matching(items, db_path, use_llm, progress=progress)
    prog(82)

    # ВАЖНО: без rich_text=True — этот режим чтения повреждает некоторые книги
    # (Excel требует восстановления). Запись CellRichText в примечания работает и так;
    # цена компромисса — существующее многоцветное оформление ВНУТРИ ячеек становится плоским.
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    price_cols = [j + 1 for j in cm["price"]] if cm and cm["price"] else []

    # кеш числовых значений формульных ячеек цен: {(row, col): число}.
    # wb выше хранит формулы строкой ("=..."), для сравнения нужно кешированное значение.
    # Читаем потоково (read_only) + data_only → бережём память, закрываем сразу.
    price_cache = {}
    if price_cols:
        try:
            wb_cache = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws_cache = wb_cache[sheet]
            pset = set(price_cols)
            lo, hi = min(pset), max(pset)
            # values_only: read_only-режим отдаёт EmptyCell без .column — по ним нельзя итерироваться как по Cell
            for ridx, row in enumerate(ws_cache.iter_rows(min_col=lo, max_col=hi, values_only=True), 1):
                for cidx, v in zip(range(lo, hi + 1), row):
                    if cidx in pset and isinstance(v, (int, float)):
                        price_cache[(ridx, cidx)] = float(v)
            wb_cache.close()
        except Exception as e:
            print(f"[annotate] кеш цен не построен: {e}", flush=True)
            price_cache = {}

    wrap = XAlign(wrap_text=True, vertical="top")
    blue = XFont(color="1F6FEB", bold=True)
    dim = XFont(size=9, color="555555")
    n_exact = n_close = n_none = n_filled = n_fixed = n_low = 0
    hdr_row = cm.get("header_row", items[0]["row"] - 1)

    # столбец примечаний — сразу после последней колонки таблицы; если занят — правее
    table_last = max([cm["name"], cm["unit"]] +
                     [c for c in (cm["qty"], cm["mark"], cm["vendor"]) if c is not None] +
                     cm["price"] + cm["total"]) + 1
    from openpyxl.cell.cell import MergedCell

    def col_free(col):
        for rr in rows_probe:
            c = ws.cell(row=rr, column=col)
            if isinstance(c, MergedCell) or c.value not in (None, ""):
                return False
        return True

    note_col = table_last + 1
    rows_probe = [hdr_row] + [it["row"] for it in items]
    while note_col < table_last + 40 and not col_free(note_col):
        note_col += 1
    if not col_free(note_col):
        note_col = ws.max_column + 1
    hc = ws.cell(row=hdr_row, column=note_col)
    hc.value = "Примечание Тендер-бота"
    hc.font = XFont(bold=True)
    hc.alignment = wrap
    ws.column_dimensions[get_column_letter(note_col)].width = 50

    for it, r in zip(items, results):
        agg, st = r["agg"], r["status"]
        if st == "exact":
            n_exact += 1
        elif st == "close":
            n_close += 1
        else:
            n_none += 1
        lines = []
        if agg:
            src = agg["src"]
            # разбивка последней цены на материалы/работу, если она есть у источника
            try:
                src_parts = json.loads(src.get("parts") or "null")
            except Exception:
                src_parts = None
            if src_parts and len(src_parts) == 2 and any(src_parts):
                p0, p1 = (src_parts[0] or 0), (src_parts[1] or 0)
                detail = f"материалы {fmt_price(p0)} + работа {fmt_price(p1)} = {fmt_price(p0 + p1)}"
            else:
                detail = fmt_price(agg["price_latest"])
            when = f" ({src['kp_date']})" if src["kp_date"] else ""
            if agg["approved"]:
                lines.append(f"Последняя согласованная цена: {detail} ₽/{src['unit'] or '-'}{when}")
            else:
                lines.append(f"В СОГЛАСОВАННЫХ КП не найдено — цена не проставлена. "
                             f"Справочно: {detail} ₽/{src['unit'] or '-'}{when}")
            if st == "close":
                lines.append(f"Близкий вариант: {src['name'][:90]}")
                if r.get("note"):
                    lines.append(f"Отличие: {r['note']}")
            # ряд последних трёх согласованных цен этой позиции
            def _dk(c):
                return "" if not c["kp_date"] else "/".join(reversed(c["kp_date"].split(".")))
            hist = [c for c in r["cands"]
                    if c["name_key"] == src["name_key"] and c["unit"] == src["unit"] and c.get("approved")]
            hist.sort(key=_dk, reverse=True)
            series, seen_hist = [], set()
            for c in hist:
                key = (c["unit_price"], c["kp_date"])
                if key in seen_hist:
                    continue
                seen_hist.add(key)
                series.append(f"{fmt_price(c['unit_price'])} ({c['kp_date'] or 'без даты'})")
                if len(series) == 3:
                    break
            if len(series) > 1:
                lines.append("Последние согласованные: " + " · ".join(series))
            wt_src = map_worktype(src["worktype"]) if src["worktype"] else None
            lines.append(f"Объект: {map_object(src['object']) or '—'}"
                         + (f" · {wt_src}" if wt_src else "")
                         + (f" · {src['supplier']}" if src["supplier"] else ""))
            lines.append(f"Файл: {src_file(m, src) or '—'} (строка {src['row']})")
        else:
            lines.append("Аналог в базе не найден.")
            for alt in r["alternatives"][:3]:
                lines.append(f"• похожее: {alt['name'][:70]} — {fmt_price(alt['unit_price'])} ₽/{alt['unit'] or '-'}"
                             + (f" ({alt['kp_date']})" if alt["kp_date"] else ""))

        # правка ячеек цены (до примечания — чтобы «было» попало в него)
        fixes_this, lows_this = [], []
        if price_cols and agg and agg["approved"] and st != "none":  # цены — ТОЛЬКО из согласованных КП
            src = agg["src"]
            if len(price_cols) == 1:
                col_vals = [agg["price_latest"]]
            else:
                # несколько колонок (материалы/работа): нужен источник с теми же компонентами
                def get_parts(c):
                    try:
                        p = json.loads(c.get("parts") or "null")
                    except Exception:
                        return None
                    return p if p and len(p) == len(price_cols) else None
                col_vals = get_parts(src)
                if not col_vals:
                    # ищем разбивку у других источников той же позиции: согласованные и свежие раньше
                    def date_key(c):
                        return "" if not c["kp_date"] else "/".join(reversed(c["kp_date"].split(".")))
                    same = [c for c in r["cands"]
                            if c["name_key"] == src["name_key"] and c["unit"] == src["unit"]
                            and c.get("approved")]  # разбивку тоже берём только из согласованных
                    same.sort(key=date_key, reverse=True)          # свежие раньше
                    same.sort(key=lambda c: 0 if c.get("approved") else 1)  # согласованные раньше
                    for c in same:
                        col_vals = get_parts(c)
                        if col_vals:
                            break
            if col_vals:
                plabels = (cm.get("price_labels") or [None] * len(price_cols))
                for pi, (col, good) in enumerate(zip(price_cols, col_vals)):
                    clabel = plabels[pi] if pi < len(plabels) and plabels[pi] else get_column_letter(col)
                    if good is None or good <= 0:
                        continue
                    good = round(float(good), 2)
                    pc = ws.cell(row=it["row"], column=col)
                    cur = pc.value

                    def correct(old_val):
                        """Завышена → срезаем до согласованной (красная заливка).
                        Занижена → НЕ трогаем, только предупреждение в примечании."""
                        nonlocal n_fixed
                        if old_val > good:
                            fixes_this.append((clabel, float(old_val), good))
                            pc.value = good
                            pc.font = blue
                            pc.fill = PatternFill("solid", fgColor="FFC7CE")
                            n_fixed += 1
                        else:
                            lows_this.append((clabel, float(old_val), good))

                    if isinstance(cur, str) and cur.startswith("="):
                        # формула: сравниваем по кешированному значению (как его считает Excel)
                        cur_num = price_cache.get((it["row"], col))
                        if cur_num is not None and abs(cur_num - good) > 0.01:
                            correct(cur_num)
                        # без кеша или формула верна — не трогаем
                    elif cur in (None, "", 0):
                        pc.value = good          # ячейка остаётся ЧИСЛОМ — формулы работают
                        pc.font = blue
                        n_filled += 1
                    elif isinstance(cur, (int, float)) and abs(float(cur) - good) > 0.01:
                        correct(float(cur))

        # примечание — в столбец справа; «было» зачёркнуто (rich text в тексте безопасен)
        nc = ws.cell(row=it["row"], column=note_col)
        n_low += len(lows_this)
        if fixes_this or lows_this:
            blocks = []
            for colL, old, new in fixes_this:
                # цену понизили (была завышена) — зачёркивание красным
                blocks.append(TextBlock(InlineFont(strike=True, color="FF0000"),
                                        f"Было ({colL}): {fmt_price(old)}"))
                blocks.append(f" → проставлено {fmt_price(new)}\n")
            for colL, old, new in lows_this:
                # цена изначально занижена — предупреждение зелёным (без зачёркивания).
                # ВАЖНО: \n внутри текста блока — отдельный блок "\n" повреждает книгу
                blocks.append(TextBlock(InlineFont(color="2E7D32", b=True),
                                        f"Цена ({colL}) НИЖЕ согласованной: {fmt_price(old)} против "
                                        f"{fmt_price(new)} — оставлена цена поставщика\n"))
            blocks.append("\n".join(lines))
            nc.value = CellRichText(*blocks)
        else:
            nc.value = "\n".join(lines)
        nc.font = dim
        nc.alignment = wrap
    prog(85)
    wb.save(out_path)
    prog(90)
    res = {"ok": True, "sheet": sheet, "n": len(items), "exact": n_exact,
           "close": n_close, "none": n_none, "filled": n_filled, "fixed": n_fixed, "low": n_low}

    # -------- аналитическая записка (сильная модель, весь файл целиком)
    try:
        prog(92)  # аналитическая записка (reasoner) — самый долгий хвост
        analysis = _analyze_file(os.path.basename(path), wb, ws, sheet, meta, items, results, cm, m)
        if analysis:
            res["analysis"] = analysis
    except Exception:
        pass
    return res


def _analyze_file(fname, wb, ws, sheet, meta, items, results, cm, m):
    """Готовит полный контекст файла и запрашивает справку+хинты у сильной модели."""
    from matcher import Matcher, llm_config
    cfg = llm_config().get("analysis", {})
    if not cfg.get("enabled", True):
        return None

    item_rows = {it["row"] for it in items}
    outside = []
    for row in ws.iter_rows(max_row=min(ws.max_row, 400), max_col=16):
        if row[0].row in item_rows:
            continue
        txt = " | ".join(str(c.value).strip()[:120] for c in row[:14]
                         if c.value is not None and not hasattr(c.value, "rich") and str(c.value).strip())
        if len(txt) > 3:
            outside.append(txt[:300])
        if len(outside) >= 80:
            break

    max_full = cfg.get("max_items_full", 600)
    pos = []
    sup_sum = hist_sum = 0.0
    for i, (it, r) in enumerate(zip(items, results), 1):
        agg, st = r["agg"], r["status"]
        sp, hp = it["unit_price"], (agg["price_latest"] if agg else None)
        q = it["qty"] or 0
        if sp:
            sup_sum += sp * q
        if hp:
            hist_sum += hp * q
        dev = round((sp / hp - 1) * 100, 1) if sp and hp else None
        if i <= max_full:
            src = agg["src"] if agg else None
            sup_parts = it.get("parts")
            try:
                hist_parts = json.loads(src.get("parts") or "null") if src else None
            except Exception:
                hist_parts = None
            pos.append({
                "n": i, "наименование": it["name"], "ед": it["unit"], "колво": it["qty"],
                "цена_поставщика": sp, "ист_цена": hp, "откл_%": dev,
                "поставщик_материалы": sup_parts[0] if sup_parts and len(sup_parts) == 2 else None,
                "поставщик_работа": sup_parts[1] if sup_parts and len(sup_parts) == 2 else None,
                "ист_материалы": hist_parts[0] if hist_parts and len(hist_parts) == 2 else None,
                "ист_работа": hist_parts[1] if hist_parts and len(hist_parts) == 2 else None,
                "статус": {"exact": "аналог", "close": "близкий", "none": "нет аналога"}[st],
                "медиана": agg["price_median"] if agg else None,
                "источников": agg["n_sources"] if agg else 0,
                "ист_файл": src_file(m, src) if src else None,
                "ист_дата": src["kp_date"] if src else None,
                "ист_объект": map_object(src["object"]) if src else None,
                "пояснение_llm": r.get("note") or None,
            })
    payload = {
        "файл": fname,
        "листы_книги": wb.sheetnames,
        "лист_кп": sheet,
        "шапка": meta,
        "текст_вне_таблицы": outside,
        "итоги": {
            "позиций": len(items),
            "аналог": sum(1 for r in results if r["status"] == "exact"),
            "близкий": sum(1 for r in results if r["status"] == "close"),
            "нет_аналога": sum(1 for r in results if r["status"] == "none"),
            "сумма_по_ценам_поставщика": round(sup_sum, 2),
            "сумма_по_историческим_ценам": round(hist_sum, 2),
        },
        "позиции": pos,
    }
    if len(items) > max_full:
        payload["примечание"] = f"Показаны первые {max_full} из {len(items)} позиций."
    return Matcher.analyze(payload)


def process_kp(path, db_path, out_path, use_llm=True):
    sheet, meta, items, _cm = parse_incoming(path)
    if not items:
        return {"ok": False, "error": "Не удалось найти табличную часть КП (шапка «Наименование / Ед.изм / …»)."}
    m, results = run_matching(items, db_path, use_llm)

    # -------- результирующий xlsx
    out = openpyxl.Workbook()
    ws = out.active
    ws.title = "Расценка"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    n_exact = n_close = n_none = 0
    for i, (it, r) in enumerate(zip(items, results), 1):
        agg, st = r["agg"], r["status"]
        src = agg["src"] if agg else None
        supp_price = it["unit_price"]
        dev = (round((supp_price / agg["price_latest"] - 1) * 100, 1)
               if supp_price and agg and agg["price_latest"] else None)
        if st == "exact":
            n_exact += 1
        elif st == "close":
            n_close += 1
        else:
            n_none += 1
        ws.append([
            i, it["name"], it["unit"], it["qty"], supp_price,
            agg["price_latest"] if agg else None,
            agg["price_median"] if agg else None,
            agg["price_min"] if agg else None,
            agg["price_max"] if agg else None,
            agg["n_sources"] if agg else None,
            src["kp_date"] if src else None,
            src["object"] if src else None,
            src["supplier"] if src else None,
            os.path.basename(src["path"]) if src and src.get("path") else
                (src_file(m, src) if src else None),
            src["row"] if src else None,
            dev, STATUS_RU[st],
            src["name"] if src else None,
        ])
        for c in ws[ws.max_row]:
            c.fill = FILL[st]
    widths = [5, 55, 8, 9, 12, 14, 12, 10, 10, 9, 11, 22, 18, 34, 7, 10, 16, 45]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    # -------- лист вариантов для «нет аналога» и «близкий»
    ws2 = out.create_sheet("Варианты")
    ws2.append(["№ позиции", "Позиция входящего КП", "Вариант из базы", "Ед.изм",
                "Цена", "Дата", "Объект", "Файл-источник", "Сходство, %"])
    for c in ws2[1]:
        c.font = Font(bold=True)
    for i, (it, r) in enumerate(zip(items, results), 1):
        if r["status"] == "exact":
            continue
        for alt in r["alternatives"]:
            ws2.append([i, it["name"], alt["name"], alt["unit"], alt["unit_price"],
                        alt["kp_date"], alt["object"], src_file(m, alt), round(alt["score"])])
    for j, w in enumerate([9, 50, 50, 8, 12, 11, 22, 34, 11], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    out.save(out_path)
    return {"ok": True, "sheet": sheet, "n": len(items),
            "exact": n_exact, "close": n_close, "none": n_none}


def src_file(m, item):
    try:
        r = m.con.execute("SELECT path FROM files WHERE id=?", (item["file_id"],)).fetchone()
        if not r:
            return None
        # пути в базе виндовые — на Linux os.path.basename их не режет
        return r["path"].replace("\\", "/").rsplit("/", 1)[-1]
    except Exception:
        return None
