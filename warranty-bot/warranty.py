# -*- coding: utf-8 -*-
"""Гарантийный отдел: простановка расценок по фиксированному прайсу.

Отличие от тендерной версии: нет исторической базы и ИИ-арбитра — есть один
утверждённый прайс (price_list.json). Позиция входящего КП либо есть в прайсе,
либо её там нет — третьего не дано.
"""
import json
import os
import re
import sys
import urllib.request
from concurrent.futures import ThreadPoolExecutor

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment as XAlign, Font as XFont, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from etl import norm_key, norm_unit, parse_sheet  # noqa: E402

BASE = os.path.dirname(os.path.abspath(__file__))
PRICE_FILE = os.path.join(BASE, "price_list.json")
LLM_FILE = os.path.join(BASE, "llm_config.json")

DEEPSEEK_KEY = os.environ.get("DEEPSEEK_API_KEY", "")
DEEPSEEK_URL = os.environ.get("DEEPSEEK_URL", "https://api.deepseek.com/chat/completions")


def llm_config():
    try:
        with open(LLM_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"enabled": False}

# пороги схожести наименования
EXACT = 95      # считаем позицией прайса
CLOSE = 78      # похоже — проставляем, но помечаем на проверку

_PRICE_CACHE = {"mtime": 0, "items": None, "meta": None}

# грубый стеммер: «плинтуса» / «плинтусов» / «плинтусами» → «плинтус».
# Нужен, потому что в КП и в прайсе одна и та же работа стоит в разных падежах.
_SUFFIXES = ("ами", "ями", "ов", "ев", "ах", "ях", "ой", "ый", "ий", "ая", "яя", "ое", "ее",
             "ые", "ие", "ым", "им", "ом", "ем", "ью", "а", "я", "у", "ю", "ы", "и", "е", "о")


def stem_key(s):
    """Нормализованное наименование с отсечёнными окончаниями — для сравнения."""
    out = []
    for t in norm_key(s).split():
        for suf in _SUFFIXES:
            if len(t) - len(suf) >= 4 and t.endswith(suf):
                t = t[: -len(suf)]
                break
        out.append(t)
    return " ".join(out)


def price_list():
    """Прайс из price_list.json; перечитывается при изменении файла (без перезапуска)."""
    mt = os.path.getmtime(PRICE_FILE)
    if _PRICE_CACHE["items"] is None or mt != _PRICE_CACHE["mtime"]:
        with open(PRICE_FILE, encoding="utf-8") as f:
            d = json.load(f)
        items = []
        for sec in d.get("sections", []):
            for it in sec.get("items", []):
                items.append({**it, "section": sec["name"], "key": norm_key(it["name"]),
                              "stem": stem_key(it["name"]), "unit_n": norm_unit(it["unit"])})
        _PRICE_CACHE.update(mtime=mt, items=items,
                            meta={"title": d.get("title"), "approved": d.get("approved"),
                                  "sections": [s["name"] for s in d.get("sections", [])]})
    return _PRICE_CACHE["items"], _PRICE_CACHE["meta"]


def _score(key, stem, it):
    """Схожесть запроса с позицией прайса: нечёткое сравнение + бонус за общие значимые слова
    (иначе «шпаклевка СТЕН» проигрывает «шпаклеванию ТРЕЩИН» — у них длина ближе)."""
    base = max(fuzz.token_set_ratio(key, it["key"]), fuzz.token_set_ratio(stem, it["stem"]))
    qt = {t for t in stem.split() if len(t) > 3}
    it_t = {t for t in it["stem"].split() if len(t) > 3}
    shared = len(qt & it_t)
    missing = len(qt - it_t)
    return min(100, base + 7 * shared - 4 * missing)


def find_price(name, unit=None):
    """Ищет позицию в прайсе. Возвращает (item|None, score, status)."""
    items, _ = price_list()
    key, stem = norm_key(name), stem_key(name)
    if not key:
        return None, 0, "none"
    best, best_score = None, -1
    for it in items:
        score = 100 if it["key"] == key else _score(key, stem, it)
        if unit and it["unit_n"]:
            score += 3 if norm_unit(unit) == it["unit_n"] else -10
        score = min(score, 100)
        if score > best_score:
            best, best_score = it, score
    if best_score >= EXACT:
        return best, best_score, "exact"
    if best_score >= CLOSE:
        return best, best_score, "close"
    return None, best_score, "none"


def suggest(name, k=3):
    """Ближайшие позиции прайса — для подсказки, когда точного совпадения нет."""
    items, _ = price_list()
    key, stem = norm_key(name), stem_key(name)
    scored = sorted(items, key=lambda it: -_score(key, stem, it))
    return [{**it, "score": round(_score(key, stem, it))} for it in scored[:k]]


def price_id(it):
    """Идентификатор позиции прайса вида «раздел.номер» (1.25, 2.13…)."""
    if it.get("combo_ids"):
        return " + ".join(it["combo_ids"])
    sec = it["section"]
    num = sec.split(".")[0].replace("Раздел", "").strip() or "0"
    return f"{num}.{it['n']}"


def render_price():
    items, _ = price_list()
    return "\n".join(f"{price_id(it)} | {it['name']} | {it['unit']} | {it['price']:.0f}"
                      for it in items)


def _llm_call(cfg, price_txt, batch, model=None, max_tokens=None):
    """Один запрос к модели по батчу позиций. → {локальный_id: (price_id, kind, conf, note)}"""
    lines = []
    for i, it in batch:
        q = f", кол-во {it['qty']}" if it.get("qty") else ""
        p = f", цена подрядчика {it['unit_price']:.0f}" if it.get("unit_price") else ""
        lines.append(f"{i}. {it['name']} [{it['unit'] or 'без ед.'}]{q}{p}")
    user = (cfg.get("user_template", "{price}\n\n{items}")
            .replace("{price}", price_txt).replace("{items}", "\n".join(lines)))
    body = {
        "model": model or cfg.get("model", "deepseek-chat"),
        "messages": [{"role": "system", "content": cfg.get("system_prompt", "")},
                     {"role": "user", "content": user}],
        "temperature": cfg.get("temperature", 0),
        "max_tokens": max_tokens or cfg.get("max_tokens", 4000),
    }
    # deepseek-reasoner не поддерживает response_format=json_object — для него парсим текст
    is_reasoner = "reasoner" in (body["model"] or "")
    if not is_reasoner:
        body["response_format"] = {"type": "json_object"}
    req = urllib.request.Request(
        DEEPSEEK_URL, data=json.dumps(body).encode(),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {DEEPSEEK_KEY}"})
    try:
        with urllib.request.urlopen(req, timeout=cfg.get("timeout_sec", 120)) as resp:
            data = json.loads(resp.read())
        content = data["choices"][0]["message"]["content"] or ""
        if is_reasoner:                      # ответ может быть обёрнут в текст/```json
            m = re.search(r"\{.*\}", content, re.S)
            content = m.group(0) if m else content
        res = json.loads(content)["results"]
        # КРИТИЧНО: модель иногда перенумеровывает позиции и результаты съезжают на строку.
        # Поэтому требуем эхо наименования и сверяем его с тем, что реально просили.
        want = {i: it["name"] for i, it in batch}
        out, bad = {}, 0
        for r in res:
            try:
                i = int(r["id"])
            except Exception:
                continue
            if i not in want:
                bad += 1
                continue
            echo = (r.get("echo") or "").strip()
            if echo and fuzz.token_set_ratio(norm_key(echo), norm_key(want[i])) < 60:
                bad += 1              # ответ не про эту позицию — выбрасываем
                continue
            out[i] = (r.get("price_id"), r.get("kind") or "работа",
                      int(r.get("conf", 50)), (r.get("note") or "")[:120])
        if bad > max(1, len(batch) // 5):
            print(f"[warranty] батч отбракован: {bad} из {len(batch)} ответов не совпали с позициями",
                  flush=True)
            return None
        return out
    except Exception as e:
        print(f"[warranty] ИИ-сопоставление не удалось: {str(e)[:90]}", flush=True)
        return None


def combine(pis):
    """Одна строка сметы может объединять несколько работ прайса
    («Монтаж ламината с подложкой» = укладка ламината + укладка подложки).
    Тогда собираем виртуальную позицию с суммарной расценкой."""
    if not pis:
        return None
    if len(pis) == 1:
        return pis[0]
    if len({p["unit_n"] for p in pis}) > 1:
        return pis[0]          # разные единицы — это не одна составная работа
    return {
        "n": " + ".join(str(p["n"]) for p in pis),
        "name": " + ".join(p["name"] for p in pis),
        "unit": pis[0]["unit"],
        "unit_n": pis[0]["unit_n"],
        "price": round(sum(p["price"] for p in pis), 2),
        "section": pis[0]["section"],
        "key": pis[0]["key"],
        "stem": pis[0]["stem"],
        "combo": [f"п. {price_id(p)} {p['name']} — {p['price']:.0f} ₽" for p in pis],
        "combo_ids": [price_id(p) for p in pis],
    }


def llm_match(items, progress=None):
    """Сопоставление позиций сметы с прайсом силами модели.
    → список (price_item|None, conf, note, kind) той же длины; None если ИИ недоступен."""
    cfg = llm_config()
    if not cfg.get("enabled") or not DEEPSEEK_KEY or not items:
        return None
    plist, _ = price_list()
    by_id = {price_id(it): it for it in plist}
    price_txt = render_price()
    bs = cfg.get("batch_size", 25)
    batches = [list(enumerate(items))[b:b + bs] for b in range(0, len(items), bs)]

    merged, done = {}, 0
    with ThreadPoolExecutor(max_workers=cfg.get("max_workers", 4)) as pool:
        futs = {pool.submit(_llm_call, cfg, price_txt, b): b for b in batches}
        for f in futs:
            pass
        for f, b in futs.items():
            out = f.result()
            if out is None and len(b) > 4:      # батч «съехал» — переспросим половинками
                half = len(b) // 2
                out = {}
                for part in (b[:half], b[half:]):
                    r = _llm_call(cfg, price_txt, part)
                    if r:
                        out.update(r)
                out = out or None
            done += 1
            if progress:
                try:
                    progress(int(10 + 55 * done / max(1, len(batches))))
                except Exception:
                    pass
            if out:
                merged.update(out)
    if not merged:
        return None

    # спорные (низкая уверенность или «нет в прайсе») — перепроверяем рассуждающей моделью
    if cfg.get("reasoner_for_hard_cases"):
        hard = [(i, it) for i, it in enumerate(items)
                if i not in merged or merged[i][2] < cfg.get("min_conf", 55)
                or (merged[i][1] == "нет_в_прайсе" and merged[i][2] < 80)]
        if hard:
            out2 = _llm_call(cfg, price_txt, hard,
                             model=cfg.get("reasoner_model", "deepseek-reasoner"),
                             max_tokens=cfg.get("reasoner_max_tokens", 8000))
            if out2:
                merged.update(out2)

    res = []
    for i, it in enumerate(items):
        pid, kind, conf, note = merged.get(i, (None, "нет_в_прайсе", 0, "ИИ не ответил"))
        ids = pid if isinstance(pid, list) else ([pid] if pid else [])
        pis = [by_id[x] for x in ids if x in by_id]
        res.append((combine(pis), conf, note, kind))
    return res


def parse_incoming(path, sheet=None):
    """(лист, шапка, позиции, карта колонок) входящего КП; цены не обязательны."""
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
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out, best, best_score = [], None, 0.0
    try:
        for sn in wb.sheetnames[:12]:
            _m, items, _cm = parse_sheet(wb[sn], os.path.basename(path), require_price=False)
            if items:
                out.append({"name": sn, "n": len(items)})
                score = len(items) * (1.5 if "кп" in sn.lower() else 1.0)
                if score > best_score:
                    best, best_score = sn, score
    finally:
        wb.close()
    return out, best


def fmt(p):
    return f"{p:,.2f}".replace(",", " ").replace(".00", "") if p is not None else "—"


def match_all(items, progress=None):
    """Сопоставление всех позиций сметы с прайсом.
    Основной путь — ИИ (понимает синонимы, опечатки, другой порядок слов);
    если ИИ недоступен — откат на алгоритмическое сравнение наименований.
    → (список кортежей (позиция_прайса|None, conf, note, kind, status, by), использовался_ли_ИИ)"""
    llm = llm_match(items, progress=progress)
    out = []
    for idx, it in enumerate(items):
        if llm:
            pi, conf, note, kind = llm[idx]
            by = "ИИ"
            if pi is None and kind == "работа":
                # ИИ не нашёл — подстрахуемся точным совпадением наименования
                a_pi, a_sc, a_st = find_price(it["name"], it["unit"])
                if a_st == "exact":
                    pi, conf, note, by = a_pi, a_sc, "найдено по совпадению наименования", "поиск"
            if kind in ("материал", "служебное"):
                status = kind
            elif pi is None:
                status = "none"
            else:
                status = "exact" if conf >= 80 else "close"
        else:
            a_pi, a_sc, a_st = find_price(it["name"], it["unit"])
            pi, conf, note, kind, by = a_pi, a_sc, "", "работа", "поиск"
            status = a_st
        out.append((pi, conf, note, kind, status, by))
    return out, bool(llm)


def apply_price(path, out_path, sheet=None, progress=None):
    """Проставляет расценки прайса в файл сметы.
    Цена подрядчика выше прайса → приводим к прайсу (красная заливка).
    Цена ниже прайса → оставляем как есть, пишем зелёное предупреждение.
    Материалы и позиции вне прайса → ячейку не трогаем, поясняем в примечании."""
    def prog(p):
        if progress:
            try:
                progress(int(p))
            except Exception:
                pass

    prog(3)
    sheet, meta, items, cm = parse_incoming(path, sheet=sheet)
    if not items:
        return {"ok": False,
                "error": "Не удалось найти табличную часть сметы (шапка «Наименование / Ед. изм. / …»)."}

    results, used_llm = match_all(items, progress=progress)
    prog(70)

    wb = openpyxl.load_workbook(path)      # без rich_text — иначе Excel требует «восстановления»
    ws = wb[sheet]
    price_cols = [j + 1 for j in cm["price"]] if cm and cm["price"] else []
    plabels = cm.get("price_labels") or [None] * len(price_cols)

    # значения формульных ячеек цен (в книге лежат формулы — нужен их результат)
    price_cache = {}
    if price_cols:
        try:
            wbc = openpyxl.load_workbook(path, read_only=True, data_only=True)
            wsc = wbc[sheet]
            pset = set(price_cols)
            lo, hi = min(pset), max(pset)
            for ridx, row in enumerate(wsc.iter_rows(min_col=lo, max_col=hi, values_only=True), 1):
                for cidx, v in zip(range(lo, hi + 1), row):
                    if cidx in pset and isinstance(v, (int, float)):
                        price_cache[(ridx, cidx)] = float(v)
            wbc.close()
        except Exception as e:
            print(f"[warranty] кеш цен не построен: {e}", flush=True)

    blue = XFont(color="1F6FEB", bold=True)
    dim = XFont(size=9, color="555555")
    wrap = XAlign(wrap_text=True, vertical="top")
    hdr_row = cm.get("header_row", items[0]["row"] - 1)

    from openpyxl.cell.cell import MergedCell
    table_last = max([cm["name"], cm["unit"]] +
                     [c for c in (cm["qty"], cm["mark"], cm["vendor"]) if c is not None] +
                     cm["price"] + cm["total"]) + 1
    rows_probe = [hdr_row] + [it["row"] for it in items]

    def col_free(col):
        for rr in rows_probe:
            c = ws.cell(row=rr, column=col)
            if isinstance(c, MergedCell) or c.value not in (None, ""):
                return False
        return True

    note_col = table_last + 1
    while note_col < table_last + 40 and not col_free(note_col):
        note_col += 1
    if not col_free(note_col):
        note_col = ws.max_column + 1
    hc = ws.cell(row=hdr_row, column=note_col)
    hc.value = "Проверка по прайсу гарантийного ремонта"
    hc.font = XFont(bold=True)
    hc.alignment = wrap
    ws.column_dimensions[get_column_letter(note_col)].width = 54

    cnt = {"exact": 0, "close": 0, "none": 0, "материал": 0, "служебное": 0}
    n_filled = n_fixed = n_low = 0
    sum_contractor = sum_by_price = saved = under = 0.0

    for it, (pi, conf, note, kind, status, by) in zip(items, results):
        cnt[status] = cnt.get(status, 0) + 1
        fixes, lows, lines = [], [], []

        if pi:
            lines.append(f"Прайс п. {price_id(pi)} ({pi['section']}): {fmt(pi['price'])} ₽/{pi['unit']}")
            lines.append(f"По прайсу: {pi['name']}")
            if pi.get("combo"):
                lines.append("Составная позиция, расценка суммирована:")
                for part in pi["combo"]:
                    lines.append(f"   • {part}")
            if status == "close":
                lines.append(f"Подобрано по смыслу ({by}, уверенность {conf}%) — проверьте.")
            if note:
                lines.append(f"Пояснение: {note}")
            if it["unit"] and norm_unit(it["unit"]) != pi["unit_n"]:
                lines.append(f"Ед. изм. в смете «{it['unit']}» ≠ прайс «{pi['unit']}» — проверьте объём.")

            qty = it.get("qty") or 0
            if it.get("unit_price"):
                sum_contractor += it["unit_price"] * qty
            sum_by_price += pi["price"] * qty

            for idx2, col in enumerate(price_cols):
                clabel = plabels[idx2] if idx2 < len(plabels) and plabels[idx2] else get_column_letter(col)
                if len(price_cols) > 1 and plabels[idx2] == "материалы":
                    continue                    # прайс гарантийного ремонта — только на работы
                pc = ws.cell(row=it["row"], column=col)
                cur = pc.value
                if isinstance(cur, str) and cur.startswith("="):
                    cur = price_cache.get((it["row"], col))
                good = pi["price"]
                if cur in (None, "", 0):
                    pc.value = good
                    pc.font = blue
                    n_filled += 1
                elif isinstance(cur, (int, float)) and abs(float(cur) - good) > 0.01:
                    if float(cur) > good:       # дороже прайса — приводим к прайсу
                        fixes.append((clabel, float(cur), good))
                        saved += (float(cur) - good) * qty
                        pc.value = good
                        pc.font = blue
                        pc.fill = PatternFill("solid", fgColor="FFC7CE")
                        n_fixed += 1
                    else:                       # дешевле прайса — не трогаем
                        lows.append((clabel, float(cur), good))
                        under += (good - float(cur)) * qty
                        n_low += 1
        elif kind == "материал":
            lines.append("Материал — прайс гарантийного ремонта только на РАБОТЫ, расценка не проверяется.")
            if note:
                lines.append(note)
        elif kind == "служебное":
            lines.append("Служебная строка (заголовок раздела или итог).")
        else:
            lines.append("В прайсе гарантийного ремонта такой работы НЕТ — расценка не проставлена.")
            if note:
                lines.append(f"Пояснение ({by}): {note}")
            for sg in suggest(it["name"]):
                lines.append(f"• ближайшее: {sg['name']} — {fmt(sg['price'])} ₽/{sg['unit']} "
                             f"(схожесть {sg['score']}%)")

        nc = ws.cell(row=it["row"], column=note_col)
        tail = "\n".join(lines)
        if fixes or lows:
            blocks = []
            for clabel, old, new in fixes:
                blocks.append(TextBlock(InlineFont(strike=True, color="FF0000"),
                                        f"Было ({clabel}): {fmt(old)}"))
                blocks.append(f" → по прайсу {fmt(new)}\n")
            for clabel, old, new in lows:
                blocks.append(TextBlock(InlineFont(color="2E7D32", b=True),
                                        f"Цена ({clabel}) НИЖЕ прайса: {fmt(old)} против {fmt(new)}"
                                        f" — оставлена цена подрядчика\n"))
            blocks.append(tail)
            nc.value = CellRichText(*blocks)
        else:
            nc.value = tail
        nc.font = dim
        nc.alignment = wrap

    prog(92)
    wb.save(out_path)
    return {"ok": True, "sheet": sheet, "n": len(items),
            "exact": cnt["exact"], "close": cnt["close"], "none": cnt["none"],
            "material": cnt["материал"], "service": cnt["служебное"],
            "filled": n_filled, "fixed": n_fixed, "low": n_low,
            "sum_contractor": round(sum_contractor, 2), "sum_price": round(sum_by_price, 2),
            "saved": round(saved, 2), "under": round(under, 2),
            "ai": used_llm}
