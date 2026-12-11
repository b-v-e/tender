# -*- coding: utf-8 -*-
"""
Обработка входящего КП v2: тот же файл возвращается с проверенными ценами.

  * цены — ТОЛЬКО из действующих согласованных КП (tender2.db), минимальная за период (6/12/24 мес.);
  * завышена → срезается до согласованной (красная заливка, «было» зачёркнуто в примечании);
    занижена → не трогаем, зелёное предупреждение;
  * пусто/ноль/формула → НЕ заполняем: цена подрядчика — верхний предел, только пояснение;
  * аналог есть только старше периода → цену не меняем, ячейка жёлтая, «старая расценка — проверьте индексацию»;
  * примечания — ДВА столбца справа: «работы (СМР)» и «материалы и оборудование»;
  * режим «только СМР» — материалы не проверяются;
  * КП-эталон (корректировка / следующий этап): сначала сверка с ним, остальное — по базе.
"""
import datetime as dt
import json
import math
import os
import re
import sqlite3

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

import etl
import etl2
from matcher2 import Matcher2, features

try:                       # строгий режим — отдельный модуль правил; без него работает прежний режим
    import strict_policy as _strict
except Exception:          # pragma: no cover - в поставке модуль есть
    _strict = None

try:                       # решения/лист проверки цен — необязательный, но поставляемый модуль
    import tender_decisions as _td
except Exception:          # pragma: no cover - без него строгий режим работает как раньше
    _td = None

RED = PatternFill("solid", fgColor="FFC7CE")
YELLOW = PatternFill("solid", fgColor="FFEB9C")
GREEN = PatternFill("solid", fgColor="C6EFCE")
GREY = PatternFill("solid", fgColor="E7E6E6")
MONTHS = "январь февраль март апрель май июнь июль август сентябрь октябрь ноябрь декабрь".split()


def fmt_price(p):
    if p is None:
        return "—"
    s = f"{p:,.2f}".replace(",", " ")
    return s[:-3] if s.endswith(".00") else s


def fmt_date(iso):
    if not iso:
        return "без даты"
    y, m, d = iso.split("-")
    return f"{d}.{m}.{y}"


# ------------------------------------------------------------------ разбор входящего КП

def parse_rows_incoming(rows, fname):
    """Позиции входящего КП (цены могут быть пустыми — их проставим)."""
    hdr = etl2.find_header2(rows)
    if hdr is None:
        return None, [], None
    hdr_i, data_start, cm = hdr
    cm["header_row"] = hdr_i + 1
    meta = etl.extract_meta(rows, fname)
    items = []
    empty = 0
    for r in range(data_start, len(rows)):
        row = rows[r]

        def cell(j):
            return row[j] if j is not None and j < len(row) else None
        name = etl.norm_text(cell(cm["name"]))
        if not name:
            empty += 1
            if empty > 25:
                break
            continue
        empty = 0
        if etl.RX_STOP.search(name) or etl2.RX_TOTAL_ROW.search(name):
            continue
        unit = etl.norm_unit(cell(cm["unit"]))
        qty = etl.to_num(cell(cm["qty"]))
        parts = [etl.to_num(cell(j)) for j in cm["price"]]
        prices = [p for p in parts if p is not None and p > 0]
        if not unit and qty is None:
            continue
        if not prices and unit not in etl.KNOWN_UNITS and qty is None:
            continue
        price, _m, _w = etl2.unit_price(parts, cm.get("price_labels"))
        items.append({"row": r + 1, "name": name[:300], "unit": unit or None, "qty": qty,
                      "price": price, "parts": parts})
    return meta, items, cm


def list_sheets(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out, best, best_score = [], None, 0
    try:
        for sn in wb.sheetnames[:12]:
            _m, items, _cm = parse_rows_incoming(etl2.read_rows(wb[sn]), os.path.basename(path))
            if items:
                out.append({"name": sn, "n": len(items)})
                sc = len(items) * (1.5 if "кп" in sn.lower() else 1.0)
                if sc > best_score:
                    best, best_score = sn, sc
    finally:
        wb.close()
    return out, best


def parse_incoming(path, sheet=None):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    best, best_score = (None, None, [], None), 0
    try:
        for sn in wb.sheetnames[:12]:
            if sheet is not None and sn != sheet:
                continue
            meta, items, cm = parse_rows_incoming(etl2.read_rows(wb[sn]), os.path.basename(path))
            sc = len(items) * (1.5 if "кп" in sn.lower() else 1.0)
            if sc > best_score:
                best, best_score = (sn, meta, items, cm), sc
    finally:
        wb.close()
    return best


# ------------------------------------------------------------------ объект КП

OBJECT_RULES = [   # (регулярка по шапке КП, имени файла и листа) → объект в базе; порядок важен
    (r"шкиперск|парусн|ак-?0?5[.\- ]23|васильевск\w*\s+остров", "Парусная, 1"),
    (r"новосел|ломоносовск|аннин|атрм|(?<![а-я])лот\s*\d|ббн|белых ночей|1300\s*мест|школ\w*\s*1300|"
     r"до[уо]\s*(?:20|33)|(?<![а-я])удс(?![а-я])|фонарн|петропавловск", "Новый Питер"),
    (r"константинов|а04-11-21|жк\s*наука|(?<![а-я])ак(?![а-я])", "Наука"),
    (r"русановск|октябрьск\w*\s+наб|фзу\s*11|речн\w*\s+квартал", "Речной квартал"),
    (r"орехов", "4. Орехово"), (r"политехническ", "11. Политехническая"), (r"школ\w*\s+искусств", "7. Школа искусств"),
    (r"рощин", "5. Рощино"), (r"попова", "6. Офис на Попова"), (r"заусадебн", "2. Заусадебная, 25А"),
    (r"лиственн|листва", "1. Лиственная 22 (ЖК Листва)"), (r"пархоменко", "6. Пархоменко"),
    (r"кудрово|храм", "Храм в Кудрово"), (r"петергоф", "7. Петергоф"),
]


def object_title(obj):
    """«4. Орехово» → «Орехово»: номер папки в названии не нужен."""
    return re.sub(r"^\d+\.\s*", "", obj or "").strip() or "—"


def objects_list(db_path):
    con = sqlite3.connect(db_path)
    rows = con.execute("SELECT object, COUNT(*) FROM files WHERE object<>'' GROUP BY object ORDER BY 2 DESC").fetchall()
    con.close()
    return [{"v": o, "name": object_title(o), "n": n} for o, n in rows]


def guess_object(path, sheet, known):
    """Объект по шапке КП (объект, адрес, шифр проекта: «АК-05-23» — Парусная, «АТРМ» — школа Новоселья),
    имени файла и названию листа. → (объект, откуда) или (None, None)."""
    header, sn = "", sheet
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            if sn is None or sn not in wb.sheetnames:
                sn = parse_incoming(path, None)[0] or wb.sheetnames[0]
            rows = []
            for row in wb[sn].iter_rows(max_row=18, max_col=20, values_only=True):
                rows.append(" ".join(str(v) for v in row if v not in (None, "")))
            header = " ".join(rows)
        finally:
            wb.close()
    except Exception:
        pass
    for where, text in (("шапке КП", header), ("имени файла", os.path.basename(path)), ("названию листа", sn or "")):
        low = (text or "").lower().replace("ё", "е")
        for rx, obj in OBJECT_RULES:
            if obj in known and re.search(rx, low):
                return obj, where
    return None, None


# ------------------------------------------------------------------ вспомогательное

def position_tip(it, res):
    """работа / материал — для раскладки примечаний и режима «только СМР»."""
    f = features(it["name"], it["unit"])
    if f["acts"] & {"montazh", "demontazh", "peremontazh", "remont", "ispytaniya"}:
        return "работа"
    ch = res.get("chosen") or {}
    agg = res.get("agg") or {}
    tip = (agg.get("ref") or {}).get("tip")
    if tip in ("материал", "оборудование"):
        return "материал"
    if tip in ("работа",):
        return "работа"
    return "материал" if not f["acts"] else "работа"


def component_ref(agg, comp, history_rows=None):
    """Согласованная цена компонента: total / работа / материалы. Для компонента берём строку-эталон;
    если у неё нет разбивки — самую дешёвую за период строку С разбивкой."""
    ref = agg["ref"]
    if comp == "total":
        return ref["price"], ref
    key = "price_work" if comp == "работа" else "price_mat"
    if ref.get(key) is not None:
        return ref[key], ref
    rows = [r for r in (history_rows or []) if r.get(key) is not None and (r["kp_date"] or "") >= agg["since"]]
    if rows:
        r = min(rows, key=lambda x: x[key])
        return r[key], r
    return None, None


# ------------------------------------------------------------------ защита записи цен
# Legacy-режим тоже обязан соблюдать «потолок»: цена подрядчика — верхний
# предел. В ячейку можно записать только положительное конечное число строго
# ниже уже известной положительной числовой цены. Пустые/нулевые/формульные
# ячейки не заполняются, отсутствие согласованной цены — fail closed.

LEGACY_PRICE_EPS = 0.009


def _is_formula_value(value):
    """Ячейка содержит формулу: строка «=…» или объект формулы openpyxl."""
    if isinstance(value, str):
        return value.startswith("=")
    return type(value).__name__ in ("ArrayFormula", "DataTableFormula")


def _finite_number(value):
    """float для конечного числа (int/float, не bool), иначе None."""
    if value is None or isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    num = float(value)
    return num if math.isfinite(num) else None


def _finite_positive(value):
    num = _finite_number(value)
    return num if num is not None and num > 0 else None


def _finite_non_negative(value):
    num = _finite_number(value)
    return num if num is not None and num >= 0 else None


def _legacy_price_plan(cur_value, good, is_formula=False):
    """Fail-closed решение по одной ценовой ячейке legacy-режима.

    Разрешены только два исхода без записи (``low``/``equal``) и один с
    записью (``fix``): снижение до согласованной цены. ``blocked`` означает,
    что ячейка пустая, нулевая, формула, текст или согласованная цена
    отсутствует/не положительна — тогда писать нельзя.

    Возвращает dict: action, value, current, source, reason.
    """
    formula = bool(is_formula) or _is_formula_value(cur_value)
    cur_num = None if formula else _finite_number(cur_value)
    plan = {"action": "blocked", "value": None, "current": cur_num,
            "source": None, "reason": ""}
    if formula:
        plan["reason"] = "текущая цена — формула: не изменяем"
        return plan
    if cur_num is None:
        plan["reason"] = "текущая цена не число: не заполняем"
        return plan
    if cur_num <= 0:
        plan["reason"] = "текущая цена пустая/нулевая: не заполняем"
        return plan
    good_num = _finite_positive(good)
    if good_num is None:
        plan["reason"] = "нет положительной согласованной цены: fail closed"
        return plan
    good_round = round(good_num, 2)
    if good_round <= 0:
        plan["reason"] = "согласованная цена после округления не положительна"
        return plan
    plan["source"] = good_round
    if cur_num > good_round + LEGACY_PRICE_EPS:
        plan.update(action="fix", value=good_round,
                    reason="завышено — снижаем до согласованной")
    elif cur_num < good_round - LEGACY_PRICE_EPS:
        plan.update(action="low", reason="ниже согласованной — оставляем")
    else:
        plan.update(action="equal", reason="цена равна согласованной")
    return plan


def _legacy_unit_total_plan(cur_value, component_values, is_formula=False):
    """Fail-closed пересчёт «итого за ед.» в legacy-режиме.

    ``component_values`` — значения только существующих колонок (материалы и
    работа). Любой отсутствующий/формульный/нечисловой/отрицательный компонент
    означает fail closed: итог не пересчитывается. Записывается только число
    строго ниже текущего положительного числового итога; округление до копеек
    не может сделать запись выше (равенство в пределах eps — без записи).
    """
    formula = bool(is_formula) or _is_formula_value(cur_value)
    cur_num = None if formula else _finite_number(cur_value)
    plan = {"action": "blocked", "value": None, "current": cur_num, "reason": ""}
    if formula:
        plan["reason"] = "итог — формула: не изменяем"
        return plan
    if cur_num is None or cur_num <= 0:
        plan["reason"] = "итог пустой/нулевой/нечисловой: не заполняем"
        return plan
    nums = []
    for value in component_values:
        num = _finite_non_negative(value)
        if num is None:
            plan["reason"] = "компонент цены отсутствует или не число: fail closed"
            return plan
        nums.append(num)
    if not nums:
        plan["reason"] = "нет компонентов для пересчёта"
        return plan
    new_total = round(sum(nums), 2)
    if new_total <= 0:
        plan["reason"] = "новый итог не положителен"
        return plan
    if new_total < cur_num - LEGACY_PRICE_EPS:
        plan.update(action="fix", value=new_total,
                    reason="итог снижен по компонентам")
    elif new_total > cur_num + LEGACY_PRICE_EPS:
        plan["reason"] = "новый итог выше текущего: не пишем"
    else:
        plan.update(action="equal", reason="итог не изменился")
    return plan


# ------------------------------------------------------------------ основной метод

def annotate_kp(path, db_path, out_path, use_llm=True, sheet=None, ref_file=None, period_months=12,
                only_smr=False, progress=None, object_pref=None, scope=None, decision_mode=None):
    """Проверка КП. scope=None — прежний «скользящий» режим; scope задан — строгий режим:
    фиксированные даты/объекты, цены и формулы не изменяются, спорное уходит на решение.

    decision_mode — только для строгого режима: True — создать лист решений
    «Проверка цен (решение)»; None — включить его для файлов .xlsm (совместимость),
    False — не создавать. Явный параметр важнее расширения: промежуточный .xlsx
    тоже может получить лист решений для последующей макросной упаковки.
    """
    if scope is not None:
        return _annotate_strict(path, db_path, out_path, use_llm=use_llm, sheet=sheet,
                                ref_file=ref_file, period_months=period_months, only_smr=only_smr,
                                progress=progress, object_pref=object_pref, scope=scope,
                                decision_mode=decision_mode)

    from openpyxl.cell.cell import MergedCell
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Alignment, Font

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
    m = Matcher2(db_path)
    today = dt.date.today()
    results = m.match_many([{"name": it["name"], "unit": it["unit"]} for it in items], use_llm=use_llm,
                           ref_file=ref_file, today=today, period_months=period_months,
                           progress=lambda p: prog(p), prefer_object=object_pref or None)
    prog(80)

    wb = openpyxl.load_workbook(path)   # без rich_text=True — этот режим портит часть книг
    ws = wb[sheet]
    price_cols = [j + 1 for j in cm["price"]] if cm and cm["price"] else []
    labels = (cm.get("price_labels") or [None] * len(price_cols)) if price_cols else []

    def first_col(kind):
        return next((c for c, k in zip(price_cols, labels) if k == kind), None)
    mat_col, work_col, ut_col = first_col("материалы"), first_col("работа"), first_col("итог_ед")
    gen_col = next((c for c, k in zip(price_cols, labels) if k is None), None)
    multi = bool(mat_col or work_col)

    wrap = Alignment(wrap_text=True, vertical="top")
    blue = Font(color="1F6FEB", bold=True)
    dim = Font(size=9, color="555555")
    hdr_row = cm.get("header_row", items[0]["row"] - 1)
    table_last = max([cm["name"], cm["unit"]] + [c for c in (cm["qty"], cm["mark"], cm["vendor"]) if c is not None]
                     + cm["price"] + cm["total"]) + 1
    probe = [hdr_row] + [it["row"] for it in items]

    def col_free(col):
        for rr in probe:
            c = ws.cell(row=rr, column=col)
            if isinstance(c, MergedCell) or c.value not in (None, ""):
                return False
        return True
    note_smr = table_last + 1
    while note_smr < table_last + 40 and not (col_free(note_smr) and col_free(note_smr + 1)):
        note_smr += 1
    if not (col_free(note_smr) and col_free(note_smr + 1)):
        note_smr = ws.max_column + 1
    note_mat = note_smr + 1
    for col, title in ((note_smr, "Тендер-бот: работы (СМР)"), (note_mat, "Тендер-бот: материалы и оборудование")):
        hc = ws.cell(row=hdr_row, column=col)
        hc.value = title
        hc.font = Font(bold=True)
        hc.alignment = wrap
        ws.column_dimensions[get_column_letter(col)].width = 48

    st = {"n": len(items), "exact": 0, "close": 0, "none": 0, "ref": 0, "fixed": 0, "low": 0, "filled": 0,
          "old": 0, "saved": 0.0, "under": 0.0, "skipped_mat": 0, "own_object": 0, "other_object": 0}
    obj_name = object_title(object_pref) if object_pref else None
    hist_cache = {}

    for it, res in zip(items, results):
        status, agg = res["status"], res.get("agg")
        st[status] = st.get(status, 0) + 1
        if res.get("src") == "ref":
            st["ref"] += 1
        tip = position_tip(it, res)
        # компоненты цены: (колонка, компонент, куда писать примечание)
        if multi:
            comps = [(c, k, n) for c, k, n in ((work_col, "работа", note_smr), (mat_col, "материалы", note_mat)) if c]
        else:
            comps = [(ut_col or gen_col or (price_cols[0] if price_cols else None), "total",
                      note_smr if tip == "работа" else note_mat)]
        changed_row = False
        src_lines = []
        if agg and object_pref and res["status"] == "exact" and res.get("src") != "ref":
            st["own_object" if agg.get("scope") == "object" else "other_object"] += 1
        if agg:
            ref, last = agg["ref"], agg["last"]
            where = " · ".join(x for x in (etl.map_object(ref.get("object")) or "", ref.get("razdel") or "",
                                            ref.get("vid") or "", ref.get("supplier") or "") if x)
            src_lines.append(f"Объект: {where}" if where else "")
            src_lines.append(f"Файл: {ref.get('fname') or '—'} (строка {ref.get('row')})")
            if res["status"] == "close":
                src_lines.insert(0, f"Близкая позиция (цена НЕ применена): {res['chosen']['name'][:110]}"
                                    + (f" — {res['why']}" if res.get("why") else ""))
            elif res.get("src") == "ref":
                src_lines.insert(0, "По КП-эталону")
            if obj_name and res["status"] == "exact" and res.get("src") != "ref":
                if agg.get("scope") == "all":
                    src_lines.insert(0, f"По объекту «{obj_name}» согласованных аналогов нет — цена по другим объектам")
                elif agg.get("other"):
                    o = agg["other"]
                    src_lines.append(f"Справочно, по всем объектам: {fmt_price(o['price'])} ₽ "
                                     f"({fmt_date(o['kp_date'])}, {object_title(o.get('object'))})")
            if len(agg["series"]) > 1:
                src_lines.append("Последние согласованные: " + " · ".join(
                    f"{fmt_price(r['price'])} ({fmt_date(r['kp_date'])}, {etl.map_object(r.get('object')) or '—'})"
                    for r in agg["series"]))
        elif res["status"] == "none":
            alts = [c for c in res.get("cands", [])[:2]]
            src_lines.append("В согласованных КП аналога нет.")
            for c in alts:
                src_lines.append(f"• похожее: {c['name'][:80]} [{c['unit'] or '-'}]")
        src_lines = [x for x in src_lines if x]

        notes = {note_smr: [], note_mat: []}
        fills = []
        for col, comp, ncol in comps:
            is_mat = (comp == "материалы") or (comp == "total" and tip != "работа")
            if only_smr and is_mat:
                st["skipped_mat"] += 1
                continue
            blocks = []
            if agg and res["status"] == "exact":
                key = tuple(sorted({(c["name_key"], c["unit"] or "") for c in (res.get("same") or [res["chosen"]])}))
                if comp != "total" and key not in hist_cache:
                    hist_cache[key] = m.history(list(key))
                good, src = component_ref(agg, comp, hist_cache.get(key))
                lbl = {"total": "", "работа": " (работа)", "материалы": " (материалы)"}[comp]
                if _finite_positive(good) is None:
                    good = None        # нет выделенной положительной согласованной цены — fail closed
                if good is None:
                    blocks.append(f"Согласованная цена{lbl}: нет разбивки по материалам/работе — "
                                  f"полная {fmt_price(agg['ref']['price'])} ₽/{agg['ref']['unit'] or '-'}")
                elif agg["status"] == "old":
                    st["old"] += 1
                    blocks.append(TextBlock(InlineFont(color="9C6500", b=True),
                                            f"Старая расценка{lbl}: {fmt_price(good)} ₽ ({fmt_date(src['kp_date'])}) — "
                                            f"за последние {agg['period_months']} мес. не согласовывалась, "
                                            f"проверьте индексацию\n"))
                    if col:
                        fills.append((col, YELLOW))
                else:
                    when = fmt_date(src["kp_date"])
                    scope = f" по объекту «{obj_name}»" if (obj_name and agg.get("scope") == "object") else ""
                    head = (f"Мин. согласованная за {agg['period_months']} мес.{scope}{lbl}: {fmt_price(good)} ₽/"
                            f"{src['unit'] or '-'} ({when})")
                    last = agg["last"]
                    if last["id"] != src["id"] and comp == "total":
                        head += f"; последняя: {fmt_price(last['price'])} ₽ ({fmt_date(last['kp_date'])})"
                    blocks.append(head + "\n")
                    if col:
                        pc = ws.cell(row=it["row"], column=col)
                        plan = _legacy_price_plan(pc.value, good)
                        cur_num = plan["current"]
                        if plan["action"] == "fix":
                            old_num, new_num = cur_num, plan["value"]
                            blocks.insert(0, TextBlock(InlineFont(strike=True, color="FF0000"),
                                                       f"Было: {fmt_price(old_num)}"))
                            blocks.insert(1, f" → {fmt_price(new_num)} (завышено на "
                                             f"{(old_num / new_num - 1) * 100:.0f}%)\n")
                            pc.value = new_num
                            pc.font = blue
                            fills.append((col, RED))
                            changed_row = True
                            st["fixed"] += 1
                            st["saved"] += (old_num - new_num) * (it["qty"] or 0)
                        elif plan["action"] == "low":
                            blocks.insert(0, TextBlock(InlineFont(color="2E7D32", b=True),
                                                       f"Ниже согласованной на "
                                                       f"{(1 - cur_num / plan['source']) * 100:.0f}%: "
                                                       f"{fmt_price(cur_num)} против "
                                                       f"{fmt_price(plan['source'])} — оставлено\n"))
                            st["low"] += 1
                            st["under"] += (plan["source"] - cur_num) * (it["qty"] or 0)
            elif res["status"] == "close" and agg:
                blocks.append(f"Похожее: {fmt_price(agg['ref']['price'])} ₽/{agg['ref']['unit'] or '-'} "
                              f"({fmt_date(agg['ref']['kp_date'])}) — справочно\n")
            notes[ncol].extend(blocks)
        for col, fill in fills:
            ws.cell(row=it["row"], column=col).fill = fill
        # «итого за ед.» числом (не формулой): только снижение и только из
        # известных неотрицательных компонентов — иначе fail closed (не пишем).
        if multi and ut_col and changed_row:
            uc = ws.cell(row=it["row"], column=ut_col)
            component_values = []
            for c in (mat_col, work_col):
                if c is None:
                    component_values.append(0.0)
                else:
                    component_values.append(ws.cell(row=it["row"], column=c).value)
            total_plan = _legacy_unit_total_plan(uc.value, component_values)
            if total_plan["action"] == "fix":
                uc.value = total_plan["value"]
                uc.font = blue
        for ncol, blocks in notes.items():
            if not blocks and not (ncol == comps[0][2] and src_lines):
                continue
            text_tail = "\n".join(src_lines) if (ncol == comps[0][2] or len(comps) > 1) else ""
            parts = list(blocks) + ([text_tail] if text_tail else [])
            # безопасная сборка rich text: без «голых» "\n" блоков
            parts = [p for p in parts if not (isinstance(p, str) and not p.strip())]
            c = ws.cell(row=it["row"], column=ncol)
            if any(isinstance(p, TextBlock) for p in parts):
                c.value = CellRichText(*parts)
            else:
                c.value = "".join(parts).strip()
            c.font = dim
            c.alignment = wrap
    prog(86)
    wb.save(out_path)
    prog(90)
    out = {"ok": True, "sheet": sheet, **{k: (round(v) if isinstance(v, float) else v) for k, v in st.items()},
           "period_months": period_months, "only_smr": only_smr, "ref_file": ref_file,
           "object": object_pref or None, "object_name": obj_name}
    try:
        prog(92)
        analysis = analyze(os.path.basename(path), meta, items, results, period_months, labels)
        if analysis:
            out["analysis"] = analysis
    except Exception:
        pass
    return out


# ------------------------------------------------------------------ строгий режим

def _make_decision_source_lookup(con, scope):
    """Точная проверка строки-источника для листа решений.

    Вариант становится действием, только если его файл/лист/строка находятся в
    базе однозначно, файл входит в охват, а имя/единица/цены совпадают.
    Возвращает callable(option)->dict|None.
    """
    cache = {}

    def lookup(option):
        fname = str(option.get("file") or option.get("fname") or "").strip()
        sheet = str(option.get("sheet") or "").strip()
        try:
            row = int(option.get("row"))
        except (TypeError, ValueError):
            return None
        if not fname or not sheet or row <= 0:
            return None
        key = (fname, sheet, row, str(option.get("object") or ""),
               str(option.get("unit") or ""))
        if key in cache:
            return cache[key]
        rows = [dict(r) for r in con.execute("""
            SELECT i.id, i.file_id, i.name, i.name_key, i.unit, i.sheet, i.row,
                   i.price, i.price_mat, i.price_work,
                   f.fname, f.object, f.kp_date, IFNULL(f.archived,0) AS archived
            FROM items i JOIN files f ON f.id = i.file_id
            WHERE f.fname = ? AND i.sheet = ? AND i.row = ?
        """, (fname, sheet, row))]
        rows = [r for r in rows
                if _strict.file_in_scope(r, scope)
                and str(r.get("object") or "").strip() == str(option.get("object") or "").strip()
                and (not option.get("unit") or
                     _strict.norm_unit(r.get("unit")) == _strict.norm_unit(option.get("unit")))]
        if option.get("name_key"):
            rows = [r for r in rows if r.get("name_key") == option.get("name_key")]
        if len(rows) != 1:
            cache[key] = None
            return None
        r = rows[0]
        # Цены варианта не должны расходиться с найденной строкой.
        for src, dst in (("price", "price"), ("price_mat", "price_mat"), ("price_work", "price_work")):
            if option.get(src) is not None and r.get(dst) is not None:
                try:
                    if abs(float(option[src]) - float(r[dst])) > 0.02:
                        cache[key] = None
                        return None
                except (TypeError, ValueError):
                    cache[key] = None
                    return None
        cache[key] = r
        return r

    return lookup


def _decision_targets(price_cols, labels, only_smr):
    """Какие цены вообще можно предлагать менять в этой таблице."""
    cols = _first_component_columns(price_cols, labels)
    mat, work, ut = cols.get("материалы"), cols.get("работа"), cols.get("итог_ед")
    if only_smr:
        return [{"column": work, "component": "work"}] if work else []
    targets = []
    if mat and work:
        targets = [{"column": mat, "component": "mat"},
                   {"column": work, "component": "work"}]
    elif mat:
        targets = [{"column": mat, "component": "mat"}]
    elif work:
        targets = [{"column": work, "component": "work"}]
    elif ut:
        targets = [{"column": ut, "component": "total"}]
    elif price_cols:
        targets = [{"column": price_cols[0], "component": "total"}]
    return targets


def _strict_fail(message):
    return {"ok": False, "error": message, "mode": "strict"}


def _make_matcher(db_path, scope):
    """Строгий режим обязан получить матчер с охватом; без scope не подменяем его общим поиском."""
    try:
        return Matcher2(db_path, scope=scope)
    except TypeError as e:
        raise RuntimeError("Матчер не поддерживает обязательный охват scope: "
                           "общий поиск по всей базе в строгом режиме запрещён.") from e


WORK_ACTS = {"montazh", "demontazh", "peremontazh", "remont", "ispytaniya"}


def _first_component_columns(price_cols, labels):
    """Первая колонка каждого вида цены — так же, как etl2.unit_price не суммирует
    повторяющиеся блоки («Изм.1 / Изм.3»)."""
    first = {}
    for col, lab in zip(price_cols or [], labels or []):
        if lab and lab not in first:
            first[lab] = col
    return first


def _is_material_only_input(item, labels, mat_value=None):
    """Входная позиция — только материалы (это не монтаж/работа).

    В режиме «только СМР» такие строки не проверяются и НЕ попадают в счётчики
    проверенных/подтверждённых/на проверку. Достаточно материальной цены или
    колонки материалов; пустая работа у материальной строки — не «отсутствие
    разбивки», а её отсутствие по существу.
    """
    has_mat = "материалы" in (labels or []) or mat_value is not None
    if not has_mat:
        return False
    f = features(item.get("name"), item.get("unit"))
    return not (f.get("acts") & WORK_ACTS)


def _price_state(ws, ws_data, row, col, get_letter):
    """(формула?, значение/кэш) одной ценовой ячейки."""
    c = ws.cell(row=row, column=col)
    v = c.value
    if isinstance(v, str) and v.startswith("="):
        coord = f"{get_letter(col)}{row}"
        try:
            cached = ws_data[coord].value
        except Exception:
            cached = None
        return True, (float(cached) if isinstance(cached, (int, float))
                      and not isinstance(cached, bool) else None)
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return False, float(v)
    return False, None


def _raw_part(item, col, price_cols):
    """Значение ценовой колонки из разобранных частей КП (parts идут в порядке cm["price"])."""
    parts = item.get("parts") or []
    try:
        idx = list(price_cols or []).index(col)
    except ValueError:
        return None
    return parts[idx] if 0 <= idx < len(parts) else None


def _checked_price_state(item, ws, ws_data, price_cols, labels, only_smr, get_letter):
    """Состояние КОНКРЕТНО проверяемого компонента цены.

    Возвращает dict:
      has_formula — формула именно в проверяемой цене (или в её компонентах);
      cached      — кэш только проверяемого компонента (без суммирования чужих
                    колонок: итог + материалы + работа одновременно не складываются);
      value       — числовое значение проверяемого компонента из данных КП;
      missing     — компонент не выделен (fail closed);
      material_only — строка только про материалы (пропускается в режиме СМР).
    """
    cols = _first_component_columns(price_cols, labels)
    out = {"has_formula": False, "cached": None, "value": None,
           "missing": False, "material_only": False}
    if only_smr:
        work_col = cols.get("работа")
        mat_col = cols.get("материалы")
        mat_value = _raw_part(item, mat_col, price_cols) if mat_col is not None else None
        if work_col is None:
            out["material_only"] = _is_material_only_input(item, labels, mat_value)
            out["missing"] = not out["material_only"]
            return out
        formula, cached = _price_state(ws, ws_data, item["row"], work_col, get_letter)
        if formula:
            out["has_formula"] = True
            out["cached"] = cached
            return out
        raw = _raw_part(item, work_col, price_cols)
        if raw is None:
            # Пустая работа: материальная строка — пропускаем, рабочая — fail closed.
            if _is_material_only_input(item, labels, mat_value):
                out["material_only"] = True
            else:
                out["missing"] = True
            return out
        try:
            out["value"] = float(raw)
        except (TypeError, ValueError):
            out["missing"] = True
        return out

    ut_col = cols.get("итог_ед")
    if ut_col is not None:
        formula, cached = _price_state(ws, ws_data, item["row"], ut_col, get_letter)
        if formula:
            out["has_formula"] = True
            out["cached"] = cached
            return out
        if cached is not None and cached > 0:
            out["value"] = cached
            return out
        # Пустой/нулевой итог не мешает unit_price взять материалы+работу ниже.
    mat_col, work_col = cols.get("материалы"), cols.get("работа")
    if mat_col is not None or work_col is not None:
        parts, formula_any, complete = [], False, True
        for col in (mat_col, work_col):
            if col is None:
                continue
            formula, cached = _price_state(ws, ws_data, item["row"], col, get_letter)
            if formula:
                formula_any = True
                if cached is None:
                    complete = False
                else:
                    parts.append(cached)
            elif cached is not None:
                parts.append(cached)
        if formula_any:
            out["has_formula"] = True
            # Только связанные компоненты ИТОГА (мат.+раб.), без чужих колонок.
            out["cached"] = round(sum(parts), 2) if (parts and complete) else None
        else:
            out["value"] = round(sum(parts), 2) if parts else None
        return out
    general = [c for c, lab in zip(price_cols or [], labels or []) if not lab]
    # etl2.unit_price: ровно две колонки без подписи суммируются, иначе берётся первая.
    used = general if len(general) == 2 else general[:1]
    if used:
        parts, formula_any, complete = [], False, True
        for col in used:
            formula, cached = _price_state(ws, ws_data, item["row"], col, get_letter)
            if formula:
                formula_any = True
                if cached is None:
                    complete = False
            if cached is not None:
                parts.append(cached)
        if formula_any:
            out["has_formula"] = True
            out["cached"] = round(sum(parts), 2) if (parts and complete) else None
        else:
            out["value"] = round(sum(parts), 2) if parts else None
    return out


# ------------------------------------------------------------------ строгий режим: низкая цена
#
# Строгий режим не меняет цены. Но если цена КП НИЖЕ сопоставимого ориентира,
# это нужно показать отдельной заметкой (как в обычном режиме): не «завышение»,
# а повод проверить комплектность/условия. Заметка строится ПО КОМПОНЕНТАМ
# (материалы/работа), а при наличии — по внутреннему расчёту-основанию.
# Нулевые, пустые и формульные цены не сравниваются и не предлагаются к записи.

_COMPONENT_INPUT = {"total": "price", "mat": "mat", "work": "work"}
_COMPONENT_LABEL = {"total": "", "mat": "материалы", "work": "работа"}


def _is_reference_role(role):
    """Точная строка основания/охвата (в т.ч. внутренний расчёт), НЕ «похожая»."""
    s = str(role or "").strip().lower().replace("ё", "е")
    if not s or any(x in s for x in ("похож", "справочн", "близк", "вариант")):
        return False
    return (s.startswith("источник") or s.startswith("охват")
            or "внутрен" in s or "расчет" in s or "калькуляц" in s)


def _comp_key(value):
    """'mat'/'материалы'/... → 'total'|'mat'|'work' (или None)."""
    if _td is None:
        raw = str(value or "").strip().lower().replace("ё", "е")
        if raw.startswith("матер") or raw in ("mat", "material"):
            return "mat"
        if raw.startswith("работ") or raw in ("work", "labor", "labour", "смр"):
            return "work"
        if raw in ("total", "итог", "итого", "price", "цена"):
            return "total"
        return None
    return _td._normal_component(value)


def _positive_number(value):
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    if v != v or v in (float("inf"), float("-inf")) or v <= 0:
        return None
    return v


def _component_current(inp, comp):
    """Текущая цена компонента КП; None для пустого/нулевого (запись недоступна)."""
    return _positive_number((inp or {}).get(_COMPONENT_INPUT.get(comp, "price")))


def _option_source_text(option):
    """Короткая, но полная ссылка на источник варианта (файл/лист/строка/объект)."""
    option = option or {}
    bits = []
    fname = str(option.get("file") or "").strip()
    if fname and fname != "—":
        bits.append(f"«{fname}»")
    sheet = str(option.get("sheet") or "").strip()
    if sheet and sheet != "—":
        bits.append(f"лист «{sheet}»")
    row = option.get("row")
    if row not in (None, ""):
        bits.append(f"строка {row}")
    obj = str(option.get("object_name") or "").strip()
    if not obj and option.get("object") not in (None, ""):
        try:
            obj = str(_strict.display_object(option.get("object")) or "").strip()
        except Exception:
            obj = ""
    if obj and obj != "—":
        bits.append(obj)
    return ", ".join(bits)


def _strict_reference_values(pos, item_unit=None):
    """Сопоставимые ориентиры по компонентам: только точные строки охвата/основания.

    «Похожие» и «справочные» варианты ориентиром не считаются. Если по компоненту
    встречается несколько разных цен — ориентир неоднозначен и не используется
    (минимум не выбираем). Пустые/нулевые значения пропускаются.
    """
    buckets = {"total": {}, "mat": {}, "work": {}}
    unit_key = _strict.norm_unit(item_unit) if item_unit else None
    for option in (pos or {}).get("options") or []:
        if not _is_reference_role(option.get("role")):
            continue
        opt_unit = str(option.get("unit") or "").strip()
        if unit_key is not None:
            if not opt_unit or _strict.norm_unit(opt_unit) != unit_key:
                continue
        for comp, key in (("total", "price"), ("mat", "price_mat"), ("work", "price_work")):
            value = _positive_number(option.get(key))
            if value is None:
                continue
            buckets[comp].setdefault(round(value, 2), option)
    out = {}
    for comp, values in buckets.items():
        if len(values) == 1:
            value, option = next(iter(values.items()))
            out[comp] = {"value": value, "option": option}
    return out


def _strict_low_notes(pos, inp, targets, internal=False):
    """Компоненты, где цена КП строго НИЖЕ сопоставимого ориентира.

    Возвращает список dict с готовым текстом. Сравнение не выполняется для
    формульных, пустых и нулевых цен; особые условия/близкие/«нет аналога» —
    не сопоставимый ориентир. Источники сохраняются в тексте.
    """
    if not pos or pos.get("has_formula") or pos.get("special") or pos.get("close") or pos.get("no_analogue"):
        return []
    refs = _strict_reference_values(pos, (pos.get("item") or {}).get("unit"))
    out = []
    for target in targets or []:
        comp = _comp_key(target.get("component"))
        if comp not in refs:
            continue
        cur = _component_current(inp, comp)
        if cur is None:
            continue
        ref = refs[comp]["value"]
        if cur >= ref - _strict.PRICE_EPS:
            continue
        pct = max(0.0, (1.0 - cur / ref) * 100.0)
        label = _COMPONENT_LABEL.get(comp, "")
        suffix = f" ({label})" if label else ""
        where = "внутреннего расчёта" if internal else "сопоставимого ориентира"
        unit = str((pos.get("item") or {}).get("unit") or "ед.").strip() or "ед."
        text = (f"Ниже {where}{suffix} на {pct:.0f}%: {_strict.fmt_price(cur)} против "
                f"{_strict.fmt_price(ref)} ₽/{unit} — цена КП не изменяется.")
        source = _option_source_text(refs[comp].get("option"))
        if source:
            text += f" Источник: {source}."
        out.append({"component": comp, "current": cur, "reference": ref,
                    "percent": pct, "text": text, "source": source,
                    "internal": bool(internal)})
    return out


def _strict_low_text(notes):
    return " ".join(n["text"] for n in notes if n.get("text"))


def _strict_option_groups(pos, inp, targets):
    """Разложить варианты по направлениям для каждого компонента.

    lower — ниже текущей цены КП (кандидаты к принятию);
    higher — выше (ТОЛЬКО справочно, не действие);
    same — совпадает; blocked — цену нельзя записать (пусто/0/формула).
    """
    groups = {}
    if _td is None:
        return groups
    for target in targets or []:
        comp = _comp_key(target.get("component"))
        if not comp:
            continue
        cur = _component_current(inp, comp)
        slot = {"current": cur, "lower": [], "higher": [], "same": [], "blocked": []}
        seen = set()
        for option in (pos or {}).get("options") or []:
            value = _td.component_value(option, comp)
            if value is None:
                continue
            sig = (round(float(value), 2), option.get("file"), option.get("sheet"), option.get("row"))
            if sig in seen:
                continue
            seen.add(sig)
            if cur is None:
                slot["blocked"].append(option)
            elif value < cur - _strict.PRICE_EPS:
                slot["lower"].append(option)
            elif value > cur + _strict.PRICE_EPS:
                slot["higher"].append(option)
            else:
                slot["same"].append(option)
        groups[comp] = slot
    return groups


def _strict_option_numbered(options):
    return "\n".join(f"{i}. {_strict.option_text(o)}" for i, o in enumerate(options or [], 1))


def _strict_option_groups_text(groups):
    """Текст комментария: ниже и выше цены КП — РАЗДЕЛЬНО, источники сохранены."""
    blocks = []
    for comp in ("mat", "work", "total"):
        slot = (groups or {}).get(comp)
        if not slot:
            continue
        label = _COMPONENT_LABEL.get(comp, "")
        suffix = f" ({label})" if label else ""
        if slot.get("lower"):
            blocks.append(f"Ниже цены КП{suffix} — возможные предложения:\n"
                          + _strict_option_numbered(slot["lower"]))
        if slot.get("higher"):
            blocks.append(f"Выше цены КП{suffix} — ТОЛЬКО справочно, НЕ применяется:\n"
                          + _strict_option_numbered(slot["higher"]))
        if slot.get("blocked"):
            blocks.append(f"Цена КП{suffix} не задана/0 или формула — запись недоступна, "
                          f"варианты ТОЛЬКО справочно:\n" + _strict_option_numbered(slot["blocked"]))
    return "\n\n".join(blocks)


def _strict_high_summary(groups):
    """Короткая пометка в основной заметке: выше/не записывается — не действие."""
    higher = sum(len((s or {}).get("higher") or []) for s in (groups or {}).values())
    blocked = sum(len((s or {}).get("blocked") or []) for s in (groups or {}).values())
    bits = []
    if higher:
        bits.append(f"Вариантов выше цены КП: {higher} — только справочно, не применяется.")
    if blocked:
        bits.append("Цена не задана/0 — запись вариантов недоступна.")
    return " ".join(bits)


def _strict_note_marker(pos):
    """Короткий префикс видимой заметки (M): низкая цена / высокие варианты."""
    marks = []
    low = (pos or {}).get("low") or []
    if low:
        names = []
        for n in low:
            label = _COMPONENT_LABEL.get(n.get("component"), "")
            names.append((label + " " if label else "") + f"−{n.get('percent', 0):.0f}%")
        marks.append("Ниже ориентира: " + ", ".join(names))
    groups = (pos or {}).get("_option_groups") or {}
    if any((s or {}).get("higher") for s in groups.values()):
        marks.append("выше КП: справочно")
    if any((s or {}).get("blocked") for s in groups.values()):
        marks.append("цена не задана: запись недоступна")
    return ("[" + "; ".join(marks) + "] ") if marks else ""


def _strict_filter_actionable(ws, rows):
    """Оставить только предложения НИЖЕ текущей цены и только в записываемую ячейку.

    Выше/равно, пусто/0 и формула — не действия (возвращаются в dropped со
    ссылкой на источник, чтобы их можно было показать справочно).
    """
    if _td is None:
        return list(rows or []), []
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    kept, dropped = [], []
    for rec in rows or []:
        coord = str(rec.get("target_cell") or "")
        info, cur = {}, None
        try:
            letters, row = coordinate_from_string(coord)
            info = _td.target_info(ws, row, column_index_from_string(letters))
        except Exception:
            info = {}
        if info.get("ok"):
            cur = info.get("value")
        price = _positive_number(rec.get("price"))
        cur_pos = _positive_number(cur)
        if not info.get("ok"):
            if info.get("formula"):
                reason = "целевая ячейка содержит формулу — не перезаписывается"
            elif info.get("merged"):
                reason = "целевая ячейка входит в объединённый диапазон"
            else:
                reason = "целевая ячейка недоступна: " + str(info.get("reason") or "")
        elif cur_pos is None:
            reason = "цена КП пустая/0 — запись не предлагается"
        elif price is None:
            reason = "у предложения нет числовой цены"
        elif price >= cur_pos - _strict.PRICE_EPS:
            reason = (f"цена не ниже текущей: {_strict.fmt_price(price)} против "
                      f"{_strict.fmt_price(cur)}")
        else:
            kept.append(rec)
            continue
        item = dict(rec)
        item["_drop_reason"] = reason
        item["_current"] = cur
        dropped.append(item)
    return kept, dropped


# RETAINED_PRICE_BLUE: color the contractor's price, not the offer or status.
def _price_overlay(ws, initial):
    from openpyxl.styles import PatternFill
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.formatting.rule import CellIsRule
    blue = PatternFill('solid', fgColor='FFA9CEFA', bgColor='FFA9CEFA')
    reduced = PatternFill('solid', fgColor='FFC6EFCE', bgColor='FFC6EFCE')
    static, interactive = [], []
    for key, original in initial.items():
        c = ws[key]
        if c.value == original:
            static.append(key)
        elif isinstance(original, (int, float)) and c.data_type == 'f':
            interactive.append((key, original))
        else:
            continue
        c.fill = blue
    # Our price-cell rules must outrank the existing row-wide accept/reject colors.
    n = (len(static)+149)//150 + 2*len(interactive)
    if n:
        cf = ws.conditional_formatting
        for rng in list(cf):
            for rule in cf[rng]: rule.priority += n
        priority = 0
        def add(ref, rule):
            nonlocal priority
            priority += 1
            rule.priority = priority
            cf.add(ref, rule)
        for start in range(0,len(static),150):
            add(' '.join(static[start:start+150]), FormulaRule(formula=['TRUE'], fill=blue, stopIfTrue=True))
        for key, orig in interactive:
            # Test the actual result, not the dropdown: rejected/invalid offers retain the original.
            add(key, CellIsRule(operator='equal', formula=[str(orig)], fill=blue, stopIfTrue=True))
            add(key, CellIsRule(operator='notEqual', formula=[str(orig)], fill=reduced, stopIfTrue=True))


def _annotate_strict(path, db_path, out_path, use_llm=True, sheet=None, ref_file=None,
                     period_months=None, only_smr=False, progress=None, object_pref=None, scope=None,
                     decision_mode=None):
    """Строгая проверка: фиксированный охват, никаких правок цен/формул, консервативные статусы."""
    if _strict is None:
        return _strict_fail("Модуль strict_policy.py не найден — строгая проверка недоступна.")
    from openpyxl.cell.cell import MergedCell
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    _ext_decision = str(out_path).lower().endswith(".xlsm")
    if decision_mode is None:
        decision_mode = _ext_decision
    else:
        # True включает лист и для промежуточного .xlsx; .xlsm остаётся
        # решающим файлом даже при явном False.
        decision_mode = bool(decision_mode) or _ext_decision

    def prog(p):
        if progress:
            try:
                progress(int(p))
            except Exception:
                pass

    prog(2)
    try:
        norm = _strict.normalize_scope(scope, db_path)
    except _strict.ScopeError as e:
        return _strict_fail(str(e))
    except Exception as e:
        return _strict_fail(f"Не удалось проверить охват: {type(e).__name__}: {e}")

    # Явно выбранный КП-эталон проверяем сразу: он должен быть в охвате, иначе
    # никакого общего поиска по остальным файлам не будет (fail closed).
    ref_id = None
    if ref_file not in (None, ""):
        try:
            con_ref = _strict.open_ro(db_path)
            try:
                _strict.resolve_ref_file(con_ref, ref_file, norm)
            finally:
                con_ref.close()
            ref_id = int(ref_file)
        except _strict.ScopeError as e:
            return _strict_fail(str(e))
        except (TypeError, ValueError):
            return _strict_fail(f"КП-эталон: некорректный идентификатор «{ref_file}».")
        except Exception as e:
            return _strict_fail(f"Не удалось проверить КП-эталон: {type(e).__name__}: {e}")

    sheet, meta, items, cm = parse_incoming(path, sheet=sheet)
    if not items:
        return _strict_fail("Не удалось найти табличную часть КП (шапка «Наименование / Ед.изм / …»).")

    matcher_scope = {"date_from": norm["date_from"], "date_to": norm["date_to"],
                     "objects": list(norm["objects"])}
    try:
        m = _make_matcher(db_path, matcher_scope)
        results = m.match_many([{"name": it["name"], "unit": it["unit"]} for it in items],
                               use_llm=use_llm, ref_file=ref_id,
                               progress=lambda p: prog(p), prefer_object=None)
    except Exception as e:
        return _strict_fail(f"Строгая сверка не выполнена: {type(e).__name__}: {e}")
    results = list(results or [])
    while len(results) < len(items):
        results.append({"status": "none", "agg": None, "cands": [], "chosen": None,
                        "why": "", "src": "base"})
    prog(80)

    wb = openpyxl.load_workbook(path, keep_vba=str(path).lower().endswith(".xlsm"))
    ws = wb[sheet]
    try:
        wb_data = openpyxl.load_workbook(path, data_only=True,
                                         keep_vba=str(path).lower().endswith(".xlsm"))
    except Exception:
        wb_data = wb
    ws_data = wb_data[sheet] if sheet in wb_data.sheetnames else ws

    price_cols = [j + 1 for j in cm["price"]] if cm and cm.get("price") else []
    labels = (cm.get("price_labels") or [None] * len(price_cols)) if price_cols else []
    hdr_row = cm.get("header_row", items[0]["row"] - 1)
    hdr_i = max(0, hdr_row - 1)

    # «Обоснование стоимости»: колонка в таблице или строка над ней.
    all_rows = etl2.read_rows(ws)
    basis_col = _strict.find_basis_column(all_rows, hdr_i, cm)
    global_basis = _strict.read_global_basis(all_rows, hdr_i)

    table_last = max([cm["name"], cm["unit"]]
                     + [c for c in (cm.get("qty"), cm.get("mark"), cm.get("vendor")) if c is not None]
                     + (cm.get("price") or []) + (cm.get("total") or [])) + 1
    if basis_col is not None:
        table_last = max(table_last, basis_col + 1)
    probe = [hdr_row] + [it["row"] for it in items]

    def col_free(col):
        for rr in probe:
            c = ws.cell(row=rr, column=col)
            if isinstance(c, MergedCell) or c.value not in (None, ""):
                return False
            if getattr(c, "comment", None) is not None or getattr(c, "hyperlink", None) is not None:
                return False
            for rng in ws.merged_cells.ranges:
                if rng.min_row <= rr <= rng.max_row and rng.min_col <= col <= rng.max_col:
                    return False
        return True

    # Колонки бота: M — короткая заметка, затем «Решение» (Принять/Отклонить)
    # и «Предлагаемая цена» на каждый изменяемый компонент. Без макросов:
    # выпадающий список + формула в ячейке цены. Если M занята — первая
    # свободная полоса колонок после таблицы.
    inline_targets = _decision_targets(price_cols, labels, only_smr) if (_td is not None and not decision_mode) else []
    # Компоненты для заметок о низкой цене и для разделения вариантов «ниже/выше»
    # считаем ВСЕГДА: даже в режиме листа решений и без модуля решений.
    note_targets = _decision_targets(price_cols, labels, only_smr)
    width_needed = 1 + (1 + len(inline_targets) if inline_targets else 1)

    def run_free(start):
        return all(col_free(start + i) for i in range(width_needed))
    if table_last <= 13 and run_free(13):
        note_main = 13
    else:
        note_main = table_last + 1
        while note_main < table_last + 40 and not run_free(note_main):
            note_main += 1
        if not run_free(note_main):
            note_main = ws.max_column + 1
    note_alts = note_main + 1          # «Решение» (или «варианты» в режиме листа решений)
    offer_cols = {}
    for i, t in enumerate(inline_targets):
        offer_cols[_td._normal_component(t["component"])] = note_main + 2 + i

    period = f"{_strict.human_date(norm['date_from'])}–{_strict.human_date(norm['date_to'])}"
    obj_names = "; ".join(_strict.display_object(o) for o in norm["objects"])
    wrap = Alignment(wrap_text=True, vertical="top")
    dim = Font(size=9, color="555555")
    heads = [(note_main, f"Тендер-бот ({period}; {obj_names})", 46)]
    if inline_targets:
        heads.append((note_alts, "Решение:\nПринять / Отклонить", 13))
        multi_t = len(offer_cols) > 1
        for comp, col in offer_cols.items():
            heads.append((col, "Предлагаемая цена" + (f" ({_td.COMPONENT_TITLES[comp]})" if multi_t else ""), 14))
    else:
        heads.append((note_alts, "Строгая проверка: варианты в охвате (НЕ применены)", 40))
    for col, title, width in heads:
        hc = ws.cell(row=hdr_row, column=col)
        hc.value = title
        hc.font = Font(bold=True)
        hc.alignment = wrap
        ws.column_dimensions[get_column_letter(col)].width = width

    counts = {k: 0 for k in ("confirmed", "differs", "review", "no_analogue", "disputed",
                             "special", "close", "basis_found", "basis_not_found",
                             "basis_ambiguous", "basis_out_of_scope", "skipped_mat",
                             "low", "higher_blocked")}
    positions = []
    initial_price_cells = {}
    # First actual component column only; ignore duplicated amendment blocks, subtotals and non-price cells.
    checked_cols = _first_component_columns(price_cols, labels)
    parts = [checked_cols.get(k) for k in (('работа',) if only_smr else ('работа', 'материалы'))]
    parts = [c for c in parts if c is not None]
    if not parts and not only_smr:
        total = checked_cols.get('итог_ед')
        general = [c for c,lab in zip(price_cols, labels) if not lab]
        parts = [total] if total is not None else (general if len(general)==2 else general[:1])
    import arsenal_basis
    calc_book = arsenal_basis.Workbook(path, loaded=wb)
    calc_cols = tuple(next((c for c, k in zip(price_cols, labels) if k == kind), None) for kind in ('материалы', 'работа'))
    wb_cache = {}
    con = _strict.open_ro(db_path)
    try:
        file_index = _strict.FileIndex(con)
        for n, (it, res) in enumerate(zip(items, results), 1):
            if not isinstance(res, dict):
                res = {"status": "none", "agg": None, "cands": [], "chosen": None,
                       "why": "", "src": "base"}
            inp = _strict.incoming_from_item(it, labels)
            cstate = _checked_price_state(it, ws, ws_data, price_cols, labels,
                                          only_smr, get_column_letter)
            has_formula, cached_total = cstate["has_formula"], cstate["cached"]
            if only_smr:
                if cstate["material_only"]:
                    # Материальная позиция: в режиме «только СМР» не проверяется и
                    # НЕ входит в счётчики проверенных/подтверждённых/на проверку.
                    counts["skipped_mat"] += 1
                    c0 = ws.cell(row=it["row"], column=note_main)
                    c0.value = "Режим «только СМР»: позиция по материалам — не проверяется."
                    c0.font = dim
                    c0.alignment = wrap
                    c0.fill = GREY
                    continue
                # Проверяем ТОЛЬКО работу; итог и материалы не участвуют.
                inp["work"] = None if (has_formula or cstate["missing"]) else cstate["value"]
            elif has_formula:
                # Формулу не пересчитываем: только её собственный кэш, без суммы
                # посторонних ценовых колонок.
                inp["price"] = None
                inp["mat"] = None
                inp["work"] = None

            keys, cand_keys = _strict.keys_from_result(res)
            rows = _strict.fetch_rows(con, keys, norm, only_file=ref_id)
            alt_rows = []
            if (res or {}).get("status") in ("none", "close") or not rows:
                alt_rows = _strict.fetch_rows(con, cand_keys, norm, only_file=ref_id)

            cell = None
            if basis_col is not None:
                cell = _strict.read_basis_cell(ws, wb_data, it["row"], basis_col)
            if cell is None and global_basis:
                cell = {"text": global_basis, "number": None, "internal": None}
            basis = None
            if cell:
                try:
                    ev = arsenal_basis.lookup(path, sheet, it['row'], cell.get('text'), price_cols=calc_cols, wb=calc_book)
                    basis = (arsenal_basis.to_strict_result(ev) if ev is not None else
                             _strict.verify_basis(it, cell, con, norm, file_index, inp,
                                                  wb_cache=wb_cache, only_file=ref_id, only_smr=only_smr))
                except Exception as e:
                    basis = {"present": True, "state": _strict.STATE_REVIEW,
                             "basis": f"Не удалось проверить основание: {type(e).__name__}: {e}",
                             "reference_price": None, "options": [],
                             "doc_status": "not_found", "resolved": []}

            pos = _strict.classify(it, inp, res, rows, alt_rows, basis,
                                   has_formula=has_formula, cached=cached_total,
                                   only_smr=only_smr)
            pos["_allowed_keys"] = keys          # для проверки точного источника решений
            pos["internal_basis"] = bool(cell and cell.get("internal")) or bool(
                basis and basis.get("doc_status") == "internal_calc")
            pos["has_formula"] = bool(has_formula)

            # Низкая цена: сравнение по компонентам с СОПОСТАВИМЫМ ориентиром
            # (точная строка основания/охвата, в т.ч. внутренний расчёт).
            low_notes = _strict_low_notes(pos, inp, note_targets,
                                          internal=pos["internal_basis"])
            if low_notes:
                pos["low"] = low_notes
                counts["low"] += 1
                pos["basis"] = ((pos.get("basis") or "").rstrip() + " "
                                + _strict_low_text(low_notes)).strip()
            # Варианты «ниже/выше» разделяем уже здесь: выше цены КП не должно
            # выглядеть действием, источники остаются в примечании.
            option_groups = _strict_option_groups(pos, inp, note_targets)
            if option_groups:
                pos["_option_groups"] = option_groups
                counts["higher_blocked"] += sum(
                    len((s or {}).get("higher") or []) for s in option_groups.values())
                high_summary = _strict_high_summary(option_groups)
                if high_summary:
                    pos["basis"] = ((pos.get("basis") or "").rstrip() + " "
                                    + high_summary).strip()
            positions.append(pos)
            for col in parts:
                c = ws.cell(it['row'], col)
                if c.data_type == 'f' or (isinstance(c.value, (int, float)) and not isinstance(c.value, bool)):
                    initial_price_cells[c.coordinate] = c.value

            state = pos["state"]
            if state == _strict.STATE_CONFIRMED:
                counts["confirmed"] += 1
            elif state == _strict.STATE_DIFFERS:
                counts["differs"] += 1
            elif state == _strict.STATE_NONE:
                counts["no_analogue"] += 1
            else:
                counts["review"] += 1
            if pos.get("disputed"):
                counts["disputed"] += 1
            if pos.get("special"):
                counts["special"] += 1
            if pos.get("close"):
                counts["close"] += 1
            if basis and basis.get("doc_status") == "found":
                counts["basis_found"] += 1
            if pos.get("basis_not_found"):
                counts["basis_not_found"] += 1
            if pos.get("basis_ambiguous"):
                counts["basis_ambiguous"] += 1
            if pos.get("basis_result") == "out_of_scope":
                counts["basis_out_of_scope"] += 1

            main, alt = _strict.note_lines(pos)
            split_text = _strict_option_groups_text(pos.get("_option_groups") or {})
            if split_text:
                # Ниже и выше цены КП — отдельными блоками; выше помечено как
                # справочное и не выглядит доступным действием.
                alt = split_text
            opts_count = len(pos.get("options") or [])
            if _td is not None:
                # окончательный короткий текст — после построения предложений (ниже)
                visible = _td.compact_note(pos)
                comment_text = _td.detail_text(pos, main, alt)
            else:                                  # совместимость: без модуля решений
                visible = (f"Статус: {pos['state']}"
                           + (f" · подробности в примечании" if main else ""))[:240]
                comment_text = (main + ("\n\n" + alt if alt else "")).strip()
            visible = _strict_note_marker(pos) + visible
            c1 = ws.cell(row=it["row"], column=note_main)
            c1.value = visible
            c1.font = dim
            c1.alignment = wrap
            if not inline_targets:
                c2 = ws.cell(row=it["row"], column=note_alts)
                c2.value = (f"Вариантов: {opts_count} — подробности в примечании" if opts_count
                            else "Вариантов нет")
                c2.font = dim
                c2.alignment = wrap
            c1.fill = GREEN if state == _strict.STATE_CONFIRMED else (
                GREY if state == _strict.STATE_NONE else YELLOW)
            if comment_text:
                try:
                    if _td is not None:
                        _td.set_comment(c1, comment_text)
                    else:
                        from openpyxl.comments import Comment
                        c1.comment = Comment(comment_text[:32000], "Тендер-бот")
                except Exception:
                    pass
            if n % 20 == 0:
                prog(80 + 8 * n / max(1, len(items)))
    finally:
        con.close()

    review_positions = [p for p in positions if p.get("review")]
    _add_strict_summary(wb, norm, counts, positions, os.path.basename(path))
    prog(90)
    if os.path.abspath(out_path) == os.path.abspath(path):
        return _strict_fail("Выходной файл совпадает с входным — книга не перезаписывается.")
    try:
        if wb_data is not wb:
            wb_data.close()
    except Exception:
        pass

    # ---- решения: только предложения, ни одна цена/формула книги не меняется
    decision_sheet, decision_range = None, None
    decisions, decision_unsupported = [], []
    close_suggestions = []
    if _td is not None:
        close_suggestions = _td.build_suggestions(positions, only_smr=only_smr)
        if inline_targets:
            inline_rows = []
            dec_con = None
            try:
                dec_con = _strict.open_ro(db_path)
                lookup = _make_decision_source_lookup(dec_con, norm)
                inline_rows, _unsup = _td.build_decisions(
                    positions, sheet_name=sheet, ws=ws, targets=inline_targets,
                    only_smr=only_smr, source_lookup=lookup)
            except Exception as e:
                print(f"[strict] предложения не построены: {type(e).__name__}: {e}", flush=True)
            finally:
                if dec_con is not None:
                    try:
                        dec_con.close()
                    except Exception:
                        pass
            # Только НИЖЕ текущей цены и только в записываемую ячейку. Всё, что
            # выше/равно, пусто/0 или формула, — не действие (остаётся в
            # примечании со ссылкой на источник).
            inline_rows, dropped_inline = _strict_filter_actionable(ws, inline_rows)
            offers = _td.pick_inline_offers(inline_rows)
            hint_by_row = {}
            for h in close_suggestions:
                hint_by_row.setdefault(h.get("row"), h)
            for p in positions:
                r = (p.get("item") or {}).get("row")
                if r is None:
                    continue
                c1 = ws.cell(row=r, column=note_main)
                visible = _td.compact_note(p, offers.get(r), None if r in offers else hint_by_row.get(r))
                c1.value = _strict_note_marker(p) + visible
            rows_all = [it["row"] for it in items]
            counts["inline_decisions"] = _td.apply_inline_decisions(
                ws, offers, decision_col=note_alts, price_cols=offer_cols,
                first_row=min(rows_all), last_row=max(rows_all))
            if counts["inline_decisions"]:
                try:
                    from openpyxl.workbook.properties import CalcProperties
                    wb.calculation = wb.calculation or CalcProperties()
                    wb.calculation.fullCalcOnLoad = True
                except Exception:
                    pass
                _td.set_comment(ws.cell(row=hdr_row, column=note_alts),
                                "Выберите в строке «Принять» — в ячейку цены КП встанет предлагаемая цена "
                                "(синяя, справа). «Отклонить» или пусто — останется цена КП. "
                                "Макросы не нужны: в ячейке цены формула ЕСЛИ.")
        if decision_mode:
            targets = _decision_targets(price_cols, labels, only_smr)
            dec_con = None
            try:
                dec_con = _strict.open_ro(db_path)
                lookup = _make_decision_source_lookup(dec_con, norm)
                decisions, decision_unsupported = _td.build_decisions(
                    positions, sheet_name=sheet, ws=ws, targets=targets,
                    only_smr=only_smr, source_lookup=lookup)
            except Exception as e:
                decision_unsupported = [{
                    "row": None, "name": None, "state": None,
                    "reason": f"Лист решений не построен: {type(e).__name__}: {e}",
                    "skipped_options": [], "partial": False}]
            finally:
                if dec_con is not None:
                    try:
                        dec_con.close()
                    except Exception:
                        pass
            # Ниже цены КП — можно принять; выше/равно, пусто/0, формула —
            # только справочно. Из листа решений такие строки исключаются.
            decisions, dropped_dec = _strict_filter_actionable(ws, decisions)
            if dropped_dec:
                from openpyxl.utils.cell import coordinate_from_string as _cfs
                kept_rows = set()
                for _rec in decisions:
                    try:
                        kept_rows.add(_cfs(str(_rec.get("target_cell") or ""))[1])
                    except Exception:
                        pass
                for _rec in dropped_dec:
                    try:
                        _row = _cfs(str(_rec.get("target_cell") or ""))[1]
                    except Exception:
                        _row = None
                    if _row in kept_rows:
                        continue       # у строки есть более низкий вариант — решение остаётся
                    decision_unsupported.append({
                        "row": _row, "name": _rec.get("name"), "state": None,
                        "reason": ("Вариант не применён: " + str(_rec.get("_drop_reason") or
                                                                   "цена не ниже текущей")),
                        "skipped_options": [], "partial": False})
            instructions = (
                f"Строгая проверка: {period}; объекты: {obj_names}. "
                f"Строк-предложений: {len(decisions)} (только проверенные цели и источники). "
                "Выделите ячейку в строке варианта. «Отклонить» оставит цену без изменений. "
                                "При нескольких вариантах для одной ячейки отклоните остальные, затем нажмите «Принять».")
            try:
                decision_sheet, decision_range = _td.write_review_sheet(
                    wb, decisions, instructions=instructions)
            except Exception as e:
                decision_unsupported.append({
                    "row": None, "name": None, "state": None,
                    "reason": f"Лист решений не создан: {type(e).__name__}: {e}",
                    "skipped_options": [], "partial": False})
            # Явно объясняем, почему часть позиций не стала действием (в комментарии,
            # а не отдельным «мета»-листом).
            by_row = {(p.get("item") or {}).get("row"): p for p in positions}
            from openpyxl.utils.cell import coordinate_from_string as _cfs2
            decided_rows = set()
            for _rec in decisions:
                try:
                    decided_rows.add(_cfs2(str(_rec.get("target_cell") or ""))[1])
                except Exception:
                    pass
            for u in decision_unsupported:
                p = by_row.get(u.get("row"))
                if not p:
                    continue
                # Если по строке уже есть хотя бы одно действие (например, ниже
                # цены КП), «Решение недоступно» не пишем: иначе более низкое
                # предложение выглядело бы отменённым из-за «высокого» варианта.
                prefix = ("Часть вариантов не применена: " if u.get("row") in decided_rows
                          else "Решение недоступно: ")
                c1 = ws.cell(row=u["row"], column=note_main)
                try:
                    _td.set_comment(c1, prefix + str(u.get("reason") or ""))
                except Exception:
                    pass
        elif decision_unsupported:
            by_row = {(p.get("item") or {}).get("row"): p for p in positions}
            for u in decision_unsupported:
                p = by_row.get(u.get("row"))
                if not p:
                    continue
                try:
                    _td.set_comment(ws.cell(row=u["row"], column=note_main),
                                    "Решение недоступно: " + str(u.get("reason") or ""))
                except Exception:
                    pass

    _price_overlay(ws, initial_price_cells)
    wb.save(out_path)
    prog(94)

    exact = sum(1 for r in results if isinstance(r, dict) and r.get("status") == "exact")
    close = sum(1 for r in results if isinstance(r, dict) and r.get("status") == "close")
    none = sum(1 for r in results if isinstance(r, dict) and r.get("status") == "none")
    ref = sum(1 for r in results if isinstance(r, dict) and r.get("src") == "ref")
    review_count = len(review_positions)
    hints = []
    for p in review_positions[:6]:
        item = p.get("item") or {}
        hints.append(f"Стр. {item.get('row')}: «{str(item.get('name') or '')[:90]}» — "
                     f"{p['state']}: {str(p.get('basis') or '')[:200]}")
    summary = (f"Строгий режим: {period}, объекты: {obj_names}. Позиций {len(positions)}"
               + (f" (пропущено материалов: {counts['skipped_mat']})" if only_smr else "")
               + f"; подтверждено {counts['confirmed']}, ниже ориентира {counts['low']}, "
               f"на проверку {review_count} "
               f"(спорных {counts['disputed']}, особых {counts['special']}, близких {counts['close']}). "
               f"Цены и формулы не изменялись; скользящий период не применяется.")
    review_out = []
    for p in review_positions:
        item = p.get("item") or {}
        # Не прятать конфликтующие цены: сначала по одному варианту на каждую цену.
        opt_limit = _strict.MAX_OPTIONS if p.get("disputed") else 3
        options = _strict.select_diverse(p.get("options") or [], opt_limit)
        review_out.append({
            "row": item.get("row"), "name": item.get("name"), "unit": item.get("unit"),
            "qty": item.get("qty"), "price": (p.get("incoming") or {}).get("price"),
            "state": p["state"], "basis": p.get("basis"),
            "basis_result": p.get("basis_result"),
            "special": p.get("special"), "disputed": p.get("disputed"),
            "close": p.get("close"), "no_analogue": p.get("no_analogue"),
            "low": p.get("low") or None,
            "options": options,
        })

    return {
        "ok": True, "mode": "strict", "sheet": sheet, "n": len(items),
        "tested": len(positions), "exact": exact, "close": close, "none": none, "ref": ref,
        "fixed": 0, "low": counts["low"], "filled": 0, "old": 0,
        "saved": 0.0, "under": 0.0, "skipped_mat": counts["skipped_mat"],
        "higher_blocked": counts["higher_blocked"],
        "options_blocked": counts["higher_blocked"],
        "own_object": 0, "other_object": 0,
        "period_months": None, "only_smr": bool(only_smr),
        "ref_file": ref_id if ref_id is not None else ref_file,
        "object": object_pref or None,
        "object_name": object_title(object_pref) if object_pref else None,
        "scope": _strict.scope_payload(norm),
        "scope_human": period,
        "scope_objects": [_strict.display_object(o) for o in norm["objects"]],
        "scope_objects_raw": list(norm["objects"]),
        "review_count": review_count,
        "counts": {**counts, "positions": len(positions), "tested": len(positions),
                   "incoming": len(items), "needs_review": review_count},
        "review": review_out,
        "prices_modified": False,
        "decision_mode": bool(decision_mode),
        "decision_sheet": decision_sheet,
        "decision_name": (_td.DEFINED_NAME if (decision_sheet and _td) else None),
        "decision_range": decision_range,
        "decisions_count": len(decisions),
        "decisions": decisions,
        "close_suggestions": close_suggestions,
        "decision_unsupported": decision_unsupported,
        "analysis_kind": "strict",
        "analysis": {"summary": summary[:600], "hints": hints},
    }


def _add_strict_summary(wb, norm, counts, positions, source_name):
    """Лист «Строгая проверка»: человеческие и ISO-границы, объекты, счётчики и список на проверку."""
    from openpyxl.styles import Alignment, Font
    name = "Строгая проверка"
    i = 2
    while name in wb.sheetnames:
        name = f"Строгая проверка {i}"
        i += 1
    ws = wb.create_sheet(name)
    wrap = Alignment(wrap_text=True, vertical="top")
    bold = Font(bold=True)
    ws["A1"] = "Строгая проверка КП — охват и итоги"
    ws["A1"].font = Font(bold=True, size=14)
    period = f"{_strict.human_date(norm['date_from'])}–{_strict.human_date(norm['date_to'])}"
    obj_names = [f"{_strict.display_object(o)} (ID: {o})" for o in norm["objects"]]
    rows = [
        ("Период (границы включительно)", period),
        ("Период ISO", f"{norm['date_from']} … {norm['date_to']}"),
        ("Объекты-источники", "; ".join(obj_names)),
        ("Режим", "строгий: цены, формулы и пустые ячейки не изменяются; "
                  "скользящий период не применяется"),
        ("Книга-источник", source_name),
        ("Позиций", len(positions)),
        ("Пропущено материалов (СМР)", counts.get("skipped_mat", 0)),
        ("Подтверждено", counts.get("confirmed", 0)),
        ("Ниже ориентира (цена не изменяется)", counts.get("low", 0)),
        ("Цена отличается", counts.get("differs", 0)),
        ("Требует решения", counts.get("review", 0)),
        ("Нет аналога в охвате", counts.get("no_analogue", 0)),
        ("На проверку (review)", sum(1 for p in positions if p.get("review"))),
        ("Спорных (разные цены/условия)", counts.get("disputed", 0)),
        ("Особые условия", counts.get("special", 0)),
        ("Близких позиций", counts.get("close", 0)),
        ("Основание найдено", counts.get("basis_found", 0)),
        ("Основание не найдено", counts.get("basis_not_found", 0)),
        ("Основание неоднозначно", counts.get("basis_ambiguous", 0)),
        ("Основание вне охвата", counts.get("basis_out_of_scope", 0)),
        ("Сформировано", dt.datetime.now().isoformat(timespec="seconds")),
    ]
    for r, (label, value) in enumerate(rows, 3):
        a = ws.cell(row=r, column=1, value=label)
        a.font = bold
        ws.cell(row=r, column=2, value=value).alignment = wrap
    head = 3 + len(rows) + 1
    headers = ("Строка КП", "Позиция", "Ед.", "Цена КП", "Статус", "Основание", "Вариантов")
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=head, column=c, value=h)
        cell.font = bold
    review = [p for p in positions if p.get("review")]
    for r, p in enumerate(review, head + 1):
        it = p.get("item") or {}
        vals = (it.get("row"), it.get("name"), it.get("unit"), (p.get("incoming") or {}).get("price"),
                p.get("state"), p.get("basis"), len(p.get("options") or []))
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v).alignment = wrap
    for col, width in (("A", 34), ("B", 70), ("C", 10), ("D", 14), ("E", 24), ("F", 90), ("G", 12)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = f"A{head + 1}"


# ------------------------------------------------------------------ анализ

ANALYSIS_PROMPT = """Ты — ведущий эксперт тендерного отдела генподрядчика (жилые комплексы, школы, паркинги; Санкт-Петербург).
Тебе дают разобранное входящее КП подрядчика и результат сверки каждой позиции с базой СОГЛАСОВАННЫХ КП компании:
«согласованная» — минимальная согласованная цена за последние {months} мес. (по ней бот срезает завышение),
«старая» — аналог есть только старше периода (бот цену не менял, нужна проверка индексации),
«близкий» — похожая, но не та же позиция (цена не применялась).
Напиши для специалиста:
1. summary — 1–2 предложения, не более 220 знаков: кто, что, на сколько в среднем цены выше/ниже согласованных,
   сколько позиций без аналога.
2. hints — 0–8 конкретных подсказок по 1–2 предложения с номерами позиций и процентами: аномальные отклонения;
   позиции, где работа и материалы отклоняются в разные стороны (общая сумма маскирует перекос);
   старые расценки (справочно); подозрительные единицы/количества; задвоения; позиции «близкий»,
   по которым нужна ручная проверка. Нет подсказок — пустой список, не выдумывай.
Цена подрядчика — жёсткий верхний предел. Если цена подрядчика ниже сопоставимой, только отметь разницу; никогда не предлагай повысить или проиндексировать цену КП. При равенстве не предлагай изменений.
Материалы и работу сравнивай РАЗДЕЛЬНО, если есть разбивка. Пиши сухо, по-русски, с числами.
ЗАПРЕЩЕНО упоминать ставку НДС и разницу 20%/22%. Ответ — СТРОГО JSON: {{"summary":"…","hints":["…"]}}"""


def analyze(fname, meta, items, results, period_months, labels=None):
    """Короткая справка и подсказки сильной моделью по итогам сверки (ошибки — в журнал сервиса)."""
    import llm2
    try:
        pos, rest = [], {"позиций_в_норме": 0}
        for i, (it, r) in enumerate(zip(items, results), 1):
            agg = r.get("agg")
            ref_p = agg["ref"]["price"] if (agg and r["status"] == "exact") else None
            dev = (it["price"] / ref_p - 1) if (ref_p and it.get("price")) else None
            notable = (r["status"] != "exact" or (agg and agg["status"] == "old") or dev is None or abs(dev) >= 0.05)
            if not notable or len(pos) >= 300:
                rest["позиций_в_норме"] += 1          # цена в пределах ±5% от согласованной — в справку только числом
                continue
            ref = agg["ref"] if agg else None
            parts = it.get("parts") or []
            kinds = list(labels or []) + [None] * max(0, len(parts) - len(labels or []))
            sup = {k: v for v, k in zip(parts, kinds) if k in ("материалы", "работа") and v is not None}
            pos.append({"n": i, "наименование": it["name"], "ед": it["unit"], "колво": it["qty"],
                        "цена_подрядчика": it["price"],
                        "подрядчик_материалы": sup.get("материалы"), "подрядчик_работа": sup.get("работа"),
                        "статус": {"exact": "аналог", "close": "близкий", "none": "нет аналога"}[r["status"]],
                        "согласованная": ref["price"] if ref and r["status"] == "exact" else None,
                        "согл_материалы": ref.get("price_mat") if ref else None,
                        "согл_работа": ref.get("price_work") if ref else None,
                        "старая": bool(agg and agg["status"] == "old"),
                        "дата": ref["kp_date"] if ref else None,
                        "объект": etl.map_object(ref.get("object")) if ref else None,
                        "кп_источник": ref.get("fname") if ref else None,
                        "откл_%": round(dev * 100, 1) if dev is not None else None})
        payload = {"файл": fname, "шапка": meta, "позиции": pos, "остальное": rest,
                   "итоги": {"позиций": len(items),
                             "аналог": sum(1 for r in results if r["status"] == "exact"),
                             "близкий": sum(1 for r in results if r["status"] == "close"),
                             "нет_аналога": sum(1 for r in results if r["status"] == "none")}}
        msg = [{"role": "system", "content": ANALYSIS_PROMPT.format(months=period_months)},
               {"role": "user", "content": json.dumps(payload, ensure_ascii=False, default=str)}]
        res, raw = llm2.chat(msg, model="deepseek-reasoner", json_mode=False, max_tokens=16000, timeout=300, retries=1)
        if not res:   # рассуждающая модель не уложилась — быстрая модель в JSON-режиме
            print(f"[analyze] reasoner без JSON ({str(raw)[:120]!r}) — пробую deepseek-chat", flush=True)
            res, raw = llm2.chat(msg, model="deepseek-chat", json_mode=True, temperature=0.2, max_tokens=3000,
                                 timeout=120, retries=1)
        if not res:
            print(f"[analyze] нет JSON в ответе: {str(raw)[:300]}", flush=True)
            return None
        return {"summary": str(res.get("summary", ""))[:600],
                "hints": [str(h)[:400] for h in (res.get("hints") or [])][:8]}
    except Exception as e:
        print(f"[analyze] сбой: {type(e).__name__}: {e}", flush=True)
        return None
