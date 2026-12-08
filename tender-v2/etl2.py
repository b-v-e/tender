# -*- coding: utf-8 -*-
"""
ETL v2: папка тендерного отдела → master.db (все Excel-КП и их позиции, статусы согласования,
версии) → tender2.db для сервера (только ДЕЙСТВУЮЩИЕ СОГЛАСОВАННЫЕ КП с 2023 года).

Запуск:
  python -X utf8 etl2.py scan  [--workers 12]   # инвентаризация + разбор новых/изменённых файлов
  python -X utf8 etl2.py status                 # статусы согласования, двойники, протоколы, версии
  python -X utf8 etl2.py build                  # серверная база data/tender2.db

Что считается согласованным (решение пользователя 09.10.2026):
  * «согласовано / пересогласовано» (и опечатки) в имени файла или его папки;
  * подписанный двойник рядом: «<то же имя> согласовано.pdf» при «<имя>.xlsx»;
  * КП победителя, если протокол итогов тендера (или ТТ) даёт согласованную сумму и она
    совпадает с итогом ровно одного КП в папке;
  НЕ согласованы: «на согласовании», «на (пере)согласование», «не согласовано», «аннулировать»;
  тендерные таблицы и протоколы — не источник цен; архивная версия, если рядом есть более новая
  согласованная того же КП, — заменена (superseded).
"""
import argparse
import concurrent.futures as cf
import datetime as dt
import io
import json
import os
import re
import sqlite3
import sys
import time
import traceback
import zipfile

import openpyxl
from rapidfuzz import fuzz

import etl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = r"Z:\Коммерческий отдел\ТЕНДЕРНЫЙ ОТДЕЛ"
DATA = os.path.join(HERE, "data")
MASTER = os.path.join(DATA, "master.db")
SERVER_DB = os.path.join(DATA, "tender2.db")
MIN_DATE = "2023-01-01"          # раньше — не релевантно (решение пользователя)
PASSWORDS = os.path.join(DATA, "kp_passwords.txt")   # пароли запароленных КП (по строке) — только на этом ПК

SKIP_TOP = {"!БОТ", "ЭКОНОМИЧЕСКИЙ ОТДЕЛ", "ГЭСН-2001", "НР и СП", "ШАБЛОНЫ", "Реклама объектов",
            "Графики производства работ", "8. КП ПО ГАРАНТИИ"}
CLOSED = "9. ЗАКРЫТЫЕ ОБЪЕКТЫ"   # внутри — объекты уровнем ниже
XL_EXT = (".xlsx", ".xlsm")
MAX_ROWS = 12000
MAX_COLS = 60
MAX_SHEETS = 12

# ------------------------------------------------------------------ маркеры статуса
L = r"(?<![а-яёa-z])"            # «начало слова» для кириллицы (\b в комбинации с ё ненадёжен)
R = r"(?![а-яёa-z])"
RX_CANCEL = re.compile(r"аннулир", re.I)
RX_PENDING = re.compile(
    L + r"на\s*(?:пере)?согласовани[а-яё]*|" + L + r"не\s*согласован[а-яё]*|" +
    L + r"(?:пере)?согласовать" + R + "|" + L + r"для\s*(?:пере)?согласовани[а-яё]*", re.I)
RX_APPROVED = re.compile(
    L + r"(?:пере)?с[оа]?гл[ао]с[оа]?ван(?!и[еяйю])[а-яё]*|" + L + r"согл" + R + "|" +
    L + r"итогов[а-яё]*\s+(?:пере)?согласовани[а-яё]*", re.I)
RX_TT = re.compile(r"^\s*тт" + R + r"|тендерн[а-яё]*\s+таблиц", re.I)
RX_PROTOCOL = re.compile(r"протокол", re.I)
RX_BOT_OUT = re.compile(r"проверено ботом|расценено по прайсу", re.I)
RX_ARCH_DIR = re.compile(r"архив|" + L + r"стар(?:ое|ый|ые|ая)" + R, re.I)

# имя файла без статусов/версий — для поиска двойников и версий одного КП
RX_STRIP = re.compile(
    L + r"(?:пере)?с[оа]?гл[ао]с[оа]?ван[а-яё]*|" + L + r"согл" + R + "|" +
    L + r"на\s*(?:пере)?согласовани[а-яё]*|" + L + r"не\s*согласован[а-яё]*|"
    r"аннулир[а-яё]*|замена\s+(?:кп|протокола)(?:\s*\d+)?|" +
    L + r"корр(?:ектировка|ектировки|ект)?\.?" + R + "|" +
    L + r"изм(?:енение|енения|ен)?\.?\s*(?:проекта\s*)?№?\s*\d*" + R + "|" +
    L + r"итог(?:овое|овый|овая)?" + R + "|" + L + r"финал[а-яё]*|" +
    L + r"(?:новое|новый|новая|старое|старый)" + R + "|" + L + r"подписан[а-яё]*|" + L + r"скан" + R + "|"
    r"\(\d+\)|" + L + r"v\d+" + R + r"|\d{1,2}[._]\d{1,2}[._]\d{2,4}|" + L + r"от\s+\d[\d._]*",
    re.I)


def stem_name(fname):
    s = os.path.splitext(fname)[0].lower().replace("ё", "е")
    s = RX_STRIP.sub(" ", s)
    s = re.sub(r"[^a-zа-я0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def numbers_of(stem):
    return sorted(re.findall(r"\d+", stem))


def marker_status(text):
    """Статус по тексту (имя файла или папки): последний встретившийся маркер побеждает,
    «аннулировать» — всегда. Возвращает approved/pending/cancelled/None."""
    if RX_CANCEL.search(text):
        return "cancelled"
    found = [(m.start(), "pending") for m in RX_PENDING.finditer(text)]
    for m in RX_APPROVED.finditer(text):
        # «на пересогласование ПЕРЕСОГЛАСОВАНО»: approved-маркер внутри pending-фразы не считаем
        if not any(m.start() >= p.start() and m.end() <= p.end() for p in RX_PENDING.finditer(text)):
            found.append((m.start(), "approved"))
    if not found:
        return None
    return max(found)[1]


# ------------------------------------------------------------------ разбор КП

RX_SECTION_SKIP = re.compile(r"^(итого|всего|в т\.?ч|ндс|стоимость на|основные условия|примечан)", re.I)
RX_TOTAL_ROW = re.compile(r"^(итого|всего)", re.I)
RX_AGREED = re.compile(r"согласованн\w*\s+стоимост\w*[^0-9]{0,60}([\d\s\xa0.,]{4,})", re.I)
RX_CALC_SHEET = re.compile(r"кальк|расч[её]т|ресурс|смет", re.I)


def read_rows(ws):
    rows = []
    for row in ws.iter_rows(max_col=MAX_COLS, values_only=True):
        rows.append(list(row))
        if len(rows) >= MAX_ROWS:
            break
    return rows


def find_agreed_sum(rows):
    """«В результате проведения тендера согласованная стоимость составила X рублей» → X."""
    for row in rows:
        for j, c in enumerate(row):
            t = etl.norm_text(c)
            if "согласованн" not in t.lower():
                continue
            m = RX_AGREED.search(t)
            cand = []
            if m:
                cand.append(m.group(1))
            cand += [row[k] for k in range(j + 1, min(j + 8, len(row)))]
            for v in cand:
                x = etl.to_num(v)
                if x and x > 1000:
                    return x
    return None


RX_UNIT2 = re.compile(r"ед\.?\s*(ца\s*)?\s*изм|единиц|^ед\.?$", re.I)
RX_PRICE2 = re.compile(etl.RX_PRICE.pattern +
                       r"|(?:за|на)\s*(?:1\s*)?ед(?:иницу|\.|(?![а-яё]))|ед\.?\s*цена|цена\s*ед", re.I)
RX_TOTAL2 = re.compile(r"стоимост|сумма|всего|итого", re.I)
RX_DATA_TEXT = re.compile(r"[а-яёa-z]{3}", re.I)


def find_header2(rows):
    """Шапка таблицы КП. Шире etl.find_header: колонка наименования без подписи (берётся текстовая
    колонка левее «Ед.изм»), «Ед.» вместо «Ед.изм», «Материалы/Работа за ед.» и «На единицу» как цена."""
    for i, row in enumerate(rows[:60]):
        cells = [etl.norm_text(c) for c in row]
        unit_c = next((j for j, c in enumerate(cells) if c and len(c) < 40 and RX_UNIT2.search(c)), None)
        if unit_c is None:
            continue
        name_c = next((j for j, c in enumerate(cells) if c and etl.RX_NAME.search(c)), None)
        if name_c is None:
            best = None
            for j in range(unit_c):
                cnt = sum(1 for r in rows[i + 1:i + 41] if j < len(r) and isinstance(r[j], str)
                          and len(r[j].strip()) > 8 and RX_DATA_TEXT.search(r[j]))
                if cnt >= 3 and (best is None or cnt > best[1]):
                    best = (j, cnt)
            if best is None:
                continue
            name_c = best[0]
        cm = {"name": name_c, "unit": unit_c, "qty": None, "mark": None, "vendor": None, "price": [], "total": []}
        for j, c in enumerate(cells):
            if not c:
                continue
            if etl.RX_QTY.search(c) and cm["qty"] is None:
                cm["qty"] = j
            if etl.RX_MARK.search(c) and j != name_c and cm["mark"] is None:
                cm["mark"] = j
            if etl.RX_VENDOR.search(c) and cm["vendor"] is None:
                cm["vendor"] = j
        for extra in range(0, 3):
            if i + extra >= len(rows):
                break
            for j, c in enumerate(etl.norm_text(x) for x in rows[i + extra]):
                if not c or j >= MAX_COLS or j in (name_c, unit_c):
                    continue
                if RX_PRICE2.search(c) and not re.search(r"^(итого|всего)", c, re.I):
                    if j not in cm["price"] and j not in cm["total"]:
                        cm["price"].append(j)
                elif RX_TOTAL2.search(c) and j not in cm["total"] and j not in cm["price"]:
                    cm["total"].append(j)
                elif cm["qty"] is None and etl.RX_QTY.search(c):
                    cm["qty"] = j

        def own_text(j):
            parts = []
            for rr in range(i, min(i + 3, len(rows))):
                if j < len(rows[rr]) and rows[rr][j] not in (None, ""):
                    parts.append(etl.norm_text(rows[rr][j]).lower())
            return " ".join(parts)

        def group_text(j):
            # подпись объединённой ячейки над подколонками («Оборудование и материалы» над «Цена за ед.»)
            for rr in (i, i - 1):
                if rr < 0:
                    continue
                for cc in range(j, max(-1, j - 4), -1):
                    if cc < len(rows[rr]) and rows[rr][cc] not in (None, ""):
                        t = etl.norm_text(rows[rr][cc]).lower()
                        return t if len(t) <= 60 else ""
            return ""

        def price_kind(j):
            """материалы / работа / итог_ед (полная цена за единицу) / None (цена по счёту, до коэффициента…)"""
            t = own_text(j)
            if re.search(r"итог|всего", t):
                return "итог_ед"
            if re.search(r"матер|оборуд|издели", t):
                return "материалы"
            if re.search(r"работ|смр|монтаж", t):
                return "работа"
            g = group_text(j)
            if g and g != t:
                if re.search(r"матер|оборуд|издели", g):
                    return "материалы"
                if re.search(r"работ|смр|монтаж", g):
                    return "работа"
            return None
        cm["price_labels"] = [price_kind(j) for j in cm["price"]]
        if cm["price"] or cm["total"]:
            data_start = i + 1
            while data_start < min(i + 4, len(rows)):
                r_ = rows[data_start]
                nm = etl.norm_text(r_[name_c]) if name_c < len(r_) else ""
                if nm and not RX_PRICE2.search(nm) and not RX_UNIT2.search(nm) and nm not in ("1", "2", "3", "4"):
                    break
                data_start += 1
            return i, data_start, cm
    return None


RX_FNAME_DATE = re.compile(r"(?<!\d)(\d{2})[._](\d{2})[._](\d{4}|\d{2})(?!\d)|(?<!\d)(\d{2})(\d{2})(20\d{2})(?!\d)")


def fname_date(fname):
    for m in RX_FNAME_DATE.finditer(fname):
        d, mo, y = (m.group(1), m.group(2), m.group(3)) if m.group(1) else (m.group(4), m.group(5), m.group(6))
        y = int(y) + (2000 if len(y) == 2 else 0)
        try:
            v = dt.date(y, int(mo), int(d))
        except ValueError:
            continue
        if dt.date(2015, 1, 1) <= v <= dt.date.today() + dt.timedelta(days=60):
            return v.isoformat()
    return None


def unit_price(parts, kinds):
    """Цена за единицу по колонкам цен. Берётся ПЕРВАЯ колонка «материалы» и ПЕРВАЯ «работа» (повторяющиеся блоки
    «Изм.1 / Изм.3» не суммируются); колонка «итого за ед.» — если есть, это и есть цена; «цена по счёту» и прочие
    колонки без подписи при наличии материалов/работы не участвуют. → (цена, материалы, работа)"""
    kinds = list(kinds or []) + [None] * (len(parts) - len(kinds or []))
    first = {}
    for v, k in zip(parts, kinds):
        if k and k not in first and v is not None:
            first[k] = v
    m, w, ut = first.get("материалы"), first.get("работа"), first.get("итог_ед")
    if m is not None or w is not None:
        mw = (m or 0) + (w or 0)
        price = ut if ut and ut > 0 else mw
        if m is None and "материалы" not in kinds:
            m = None
        return (round(price, 2) if price else None,
                round(m, 2) if m is not None else (0.0 if "материалы" in kinds else None),
                round(w, 2) if w is not None else (0.0 if "работа" in kinds else None))
    if ut and ut > 0:
        return round(ut, 2), None, None
    gen = [v for v, k in zip(parts, kinds) if k is None and v is not None and v > 0]
    if not gen:
        return None, None, None
    # две колонки без подписи — как раньше (обычно «материалы» и «работа»); больше — берём первую
    return round(sum(gen[:2]) if len(gen) == 2 else gen[0], 2), None, None


def parse_rows(rows, fname):
    """Как etl.parse_sheet, но: раздельные цены материалы/работа, разделы внутри КП,
    кандидаты итоговой суммы (строки «Итого/Всего»)."""
    hdr = find_header2(rows)
    if hdr is None:
        return None, [], []
    hdr_i, data_start, cm = hdr
    meta = etl.extract_meta(rows, fname)
    labels = cm.get("price_labels") or []
    items, totals = [], []
    section = None
    empty_streak = 0
    for r in range(data_start, len(rows)):
        row = rows[r]

        def cell(j):
            return row[j] if j is not None and j < len(row) else None
        name = etl.norm_text(cell(cm["name"]))
        head = " ".join(etl.norm_text(x) for x in row[:max(cm["name"], 2) + 1] if x not in (None, ""))
        if RX_TOTAL_ROW.search(name) or RX_TOTAL_ROW.search(head):
            totals += [x for x in (etl.to_num(v) for v in row if not isinstance(v, str) or re.search(r"\d", v))
                       if x and x > 100]
            continue
        if not name:
            empty_streak += 1
            if empty_streak > 25:
                break
            continue
        empty_streak = 0
        if etl.RX_STOP.search(name):
            continue
        unit = etl.norm_unit(cell(cm["unit"]))
        parts = [etl.to_num(cell(j)) for j in cm["price"]]
        prices = [p for p in parts if p is not None and p > 0]
        tot = [etl.to_num(cell(j)) for j in cm["total"]]
        tot = [t for t in tot if t is not None and t > 0]
        qty = etl.to_num(cell(cm["qty"]))
        if not unit and qty is None:
            # строка без ед.изм. и кол-ва — заголовок раздела внутри КП
            if len(name) <= 160 and not RX_SECTION_SKIP.search(name) and not prices:
                section = name[:160]
            continue
        if not prices:
            continue
        price, p_mat, p_work = unit_price(parts, labels)
        if price is None or price <= 0 or price > 1e9:
            continue
        items.append({
            "row": r + 1, "section": section, "name": name[:300],
            "mark": etl.norm_text(cell(cm["mark"]))[:120] or None,
            "vendor": etl.norm_text(cell(cm["vendor"]))[:120] or None,
            "unit": unit or None, "qty": qty, "price": round(price, 2),
            "price_mat": p_mat, "price_work": p_work,
            "parts": parts if len(parts) > 1 else None,
            "total": round(tot[0], 2) if tot else None,
        })
    return meta, items, totals


def iso_date(s, mtime=None, fname=None):
    """Дата КП: шапка («Дата подачи») → дата в имени файла → дата изменения файла."""
    if s:
        m = re.match(r"(\d{2})\.(\d{2})\.(\d{4})$", s)
        if m:
            d, mo, y = map(int, m.groups())
            today = dt.date.today()
            try:
                v = dt.date(y, mo, d)
                if dt.date(2015, 1, 1) <= v <= today + dt.timedelta(days=60):
                    return v.isoformat(), "header"
            except ValueError:
                pass
    fd = fname_date(fname) if fname else None
    if fd:
        return fd, "fname"
    if mtime:
        return dt.date.fromtimestamp(mtime).isoformat(), "mtime"
    return None, None


def load_passwords():
    try:
        with open(PASSWORDS, encoding="utf-8") as f:
            return [s.strip() for s in f if s.strip()]
    except OSError:
        return []


def open_encrypted(abs_path):
    """Книга, зашифрованная паролем Excel, → расшифрованная копия в памяти; None — не зашифрована или пароль не подошёл."""
    import msoffcrypto
    with open(abs_path, "rb") as f:
        try:
            of = msoffcrypto.OfficeFile(f)
            if not of.is_encrypted():
                return None
        except Exception:
            return None
        for pw in load_passwords():
            try:
                of.load_key(password=pw, verify_password=True)
                buf = io.BytesIO()
                of.decrypt(buf)
                buf.seek(0)
                return buf
            except Exception:
                continue
    return None


def open_repaired(abs_path):
    """Книга с битыми именами диапазонов или внешними ссылками (openpyxl не открывает) → копия в памяти без них.
    Значения ячеек берутся из кеша (data_only), поэтому имена и ссылки для разбора не нужны."""
    out = io.BytesIO()
    with zipfile.ZipFile(abs_path) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for it in src.infolist():
            if it.filename.startswith("xl/externalLinks/"):
                continue
            data = src.read(it.filename)
            if it.filename in ("xl/workbook.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"):
                s = data.decode("utf-8")
                s = re.sub(r"<definedNames>.*?</definedNames>|<externalReferences>.*?</externalReferences>", "", s,
                           flags=re.S)
                s = re.sub(r"<(?:Relationship|Override) [^>]*externalLink[^>]*/>", "", s)
                data = s.encode("utf-8")
            dst.writestr(it, data)
    out.seek(0)
    return out


def parse_file(abs_path):
    """Выполняется в отдельном процессе. Разбирает все листы книги."""
    res = {"err": None, "sheets": [], "items": [], "meta": {}, "totals": [], "agreed": None}
    fname = os.path.basename(abs_path)
    try:
        wb = openpyxl.load_workbook(abs_path, read_only=True, data_only=True)
    except Exception as e:
        # запароленная книга — не zip, а OLE-контейнер: расшифровываем паролем из PASSWORDS;
        # битые имена диапазонов / внешние ссылки — вырезаем в копии
        if isinstance(e, zipfile.BadZipFile):
            buf = open_encrypted(abs_path)
        else:
            try:
                buf = open_repaired(abs_path)
            except Exception:
                buf = None
        if buf is None:
            res["err"] = f"open: {type(e).__name__}: {e}"[:300]
            return res
        try:
            wb = openpyxl.load_workbook(buf, read_only=True, data_only=True)
        except Exception as e2:
            res["err"] = f"open: и после расшифровки/ремонта {type(e2).__name__}: {e2}"[:300]
            return res
    try:
        per_sheet = []
        for sn in wb.sheetnames[:MAX_SHEETS]:
            try:
                ws = wb[sn]
                rows = read_rows(ws)
            except Exception as e:
                res["err"] = f"sheet {sn}: {e}"[:300]
                continue
            if res["agreed"] is None:
                res["agreed"] = find_agreed_sum(rows)
            meta, items, totals = parse_rows(rows, fname)
            hidden = getattr(ws, "sheet_state", "visible") != "visible"
            per_sheet.append((sn, meta, items, totals, hidden))
        # листы-калькуляции помечаем, если в книге есть «обычные» листы с позициями
        has_main = any(items and not RX_CALC_SHEET.search(sn) for sn, _, items, _, _ in per_sheet)
        for sn, meta, items, totals, hidden in per_sheet:
            calc = 1 if (has_main and RX_CALC_SHEET.search(sn)) else 0
            res["sheets"].append({"name": sn, "n": len(items), "calc": calc, "hidden": int(hidden)})
            if meta and items and not res["meta"]:
                res["meta"] = meta
            res["totals"] += totals
            for it in items:
                it["sheet"] = sn
                it["calc"] = calc
                res["items"].append(it)
    except Exception:
        res["err"] = traceback.format_exc()[-300:]
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return res


# ------------------------------------------------------------------ master.db

SCHEMA = """
CREATE TABLE IF NOT EXISTS files(
    id INTEGER PRIMARY KEY, path TEXT UNIQUE, mtime REAL, size INTEGER, ext TEXT,
    obj_folder TEXT, object TEXT, razdel_folder TEXT, subpath TEXT, fname TEXT,
    kind TEXT,                      -- kp / protocol / tender_table / bot_output / other
    marker TEXT,                    -- статус по маркеру имени/папки: approved/pending/cancelled/NULL
    status TEXT,                    -- итог: approved / submitted / pending / cancelled / superseded / ...
    status_src TEXT, superseded_by INTEGER, archived INTEGER, lineage TEXT, stem TEXT,
    parsed_mtime REAL, parse_err TEXT, n_items INTEGER, sheets TEXT,
    kp_date TEXT, date_src TEXT, supplier TEXT, totals TEXT, agreed REAL);
CREATE TABLE IF NOT EXISTS items(
    id INTEGER PRIMARY KEY, file_id INTEGER, sheet TEXT, calc INTEGER, row INTEGER, section TEXT,
    name TEXT, name_key TEXT, mark TEXT, vendor TEXT, unit TEXT, qty REAL,
    price REAL, price_mat REAL, price_work REAL, parts TEXT, total REAL);
CREATE INDEX IF NOT EXISTS idx_items_file ON items(file_id);
CREATE INDEX IF NOT EXISTS idx_items_key ON items(name_key);
"""


def open_master():
    os.makedirs(DATA, exist_ok=True)
    con = sqlite3.connect(MASTER)
    con.executescript(SCHEMA)
    return con


def split_rel(rel_dir):
    """→ (obj_folder, object_parts) где object_parts — путь от объекта (для закрытых — со 2-го уровня)."""
    parts = rel_dir.split(os.sep) if rel_dir else []
    if not parts:
        return "", []
    if parts[0] == CLOSED and len(parts) > 1:
        return parts[1], parts[1:]
    return parts[0], parts


def inventory():
    """Обход источника: все файлы (для двойников нужны и pdf/сканы), Excel — отдельно."""
    allf = []
    for dp, dn, fn in os.walk(ROOT):
        rel = os.path.relpath(dp, ROOT)
        rel = "" if rel == "." else rel
        top = rel.split(os.sep)[0] if rel else ""
        if top in SKIP_TOP:
            dn[:] = []
            continue
        dn[:] = [d for d in dn if not d.startswith("~")]
        for f in fn:
            if f.startswith("~$") or f.lower() == "thumbs.db":
                continue
            full = os.path.join(dp, f)
            try:
                st = os.stat(full)
            except OSError:
                continue
            allf.append((rel, f, st.st_mtime, st.st_size))
    return allf


def cmd_scan(workers, force=False):
    t0 = time.time()
    con = open_master()
    allf = inventory()
    print(f"inventory: {len(allf)} файлов за {time.time() - t0:.0f} с", flush=True)
    # все файлы (включая pdf) — в таблицу others для поиска двойников
    con.execute("DROP TABLE IF EXISTS allfiles")
    con.execute("CREATE TABLE allfiles(rel TEXT, fname TEXT, mtime REAL, size INTEGER)")
    con.executemany("INSERT INTO allfiles VALUES(?,?,?,?)", allf)
    known = {p: (m, s, pm, err) for p, m, s, pm, err in
             con.execute("SELECT path, mtime, size, parsed_mtime, parse_err FROM files")}
    seen = set()
    todo = []
    for rel, f, mt, sz in allf:
        if os.path.splitext(f)[1].lower() not in XL_EXT:
            continue
        path = os.path.join(rel, f)
        seen.add(path)
        obj_folder, oparts = split_rel(rel)
        razdel = etl.pick_worktype(oparts) if oparts else ""
        # путь ниже папки раздела (корпус/лот/архив…)
        sub = ""
        if razdel and razdel in oparts:
            sub = os.sep.join(oparts[oparts.index(razdel) + 1:])
        kind = ("bot_output" if RX_BOT_OUT.search(f) else "tender_table" if RX_TT.search(f)
                else "protocol" if RX_PROTOCOL.search(f) else "kp")
        k = known.get(path)
        if k is None:
            con.execute("""INSERT INTO files(path, mtime, size, ext, obj_folder, object, razdel_folder, subpath,
                           fname, kind) VALUES(?,?,?,?,?,?,?,?,?,?)""",
                        (path, mt, sz, os.path.splitext(f)[1].lower(), obj_folder, etl.map_object(obj_folder),
                         razdel, sub, f, kind))
        else:
            con.execute("""UPDATE files SET mtime=?, size=?, obj_folder=?, object=?, razdel_folder=?, subpath=?,
                           fname=?, kind=? WHERE path=?""",
                        (mt, sz, obj_folder, etl.map_object(obj_folder), razdel, sub, f, kind, path))
        # не открывшиеся (запароленные/битые) пробуем каждый раз — мог появиться пароль
        retry = k is not None and (k[3] or "").startswith("open:")
        if kind != "bot_output" and (force or k is None or k[2] is None or abs((k[2] or 0) - mt) > 1
                                     or k[1] != sz or retry):
            todo.append(path)
    gone = [p for p in known if p not in seen]
    for p in gone:   # файл удалён/переименован в источнике
        fid = con.execute("SELECT id FROM files WHERE path=?", (p,)).fetchone()[0]
        con.execute("DELETE FROM items WHERE file_id=?", (fid,))
        con.execute("DELETE FROM files WHERE id=?", (fid,))
    con.commit()
    print(f"к разбору: {len(todo)} (новые/изменённые), удалено из источника: {len(gone)}", flush=True)

    done = n_items = 0
    with cf.ProcessPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(parse_file, os.path.join(ROOT, p)): p for p in todo}
        for fu in cf.as_completed(futs):
            p = futs[fu]
            try:
                res = fu.result()
            except Exception as e:
                res = {"err": f"worker: {e}"[:300], "sheets": [], "items": [], "meta": {}, "totals": [],
                       "agreed": None}
            fid, mt = con.execute("SELECT id, mtime FROM files WHERE path=?", (p,)).fetchone()
            con.execute("DELETE FROM items WHERE file_id=?", (fid,))
            meta = res.get("meta") or {}
            kp_date, date_src = iso_date(meta.get("date"), mt, os.path.basename(p))
            con.executemany(
                """INSERT INTO items(file_id, sheet, calc, row, section, name, name_key, mark, vendor, unit, qty,
                   price, price_mat, price_work, parts, total) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                [(fid, it["sheet"], it["calc"], it["row"], it["section"], it["name"], etl.norm_key(it["name"]),
                  it["mark"], it["vendor"], it["unit"], it["qty"], it["price"], it["price_mat"],
                  it["price_work"], json.dumps(it["parts"]) if it.get("parts") else None, it["total"])
                 for it in res["items"]])
            con.execute("""UPDATE files SET parsed_mtime=?, parse_err=?, n_items=?, sheets=?, kp_date=?,
                           date_src=?, supplier=?, totals=?, agreed=? WHERE id=?""",
                        (mt, res.get("err"), len(res["items"]), json.dumps(res["sheets"], ensure_ascii=False),
                         kp_date, date_src, meta.get("supplier"),
                         json.dumps(sorted(set(round(x, 2) for x in res["totals"]))[-40:]), res.get("agreed"),
                         fid))
            done += 1
            n_items += len(res["items"])
            if done % 100 == 0:
                con.commit()
                el = time.time() - t0
                print(f"  {done}/{len(todo)} файлов, {n_items} позиций, {el / 60:.1f} мин", flush=True)
    con.commit()
    print(f"scan готов: {done} файлов разобрано, {n_items} позиций, {(time.time() - t0) / 60:.1f} мин", flush=True)


# ------------------------------------------------------------------ статусы и версии

def lineage_of(rel_dir):
    parts = rel_dir.split(os.sep) if rel_dir else []
    for i, p in enumerate(parts):
        if RX_ARCH_DIR.search(p):
            return os.sep.join(parts[:i]), 1
    return rel_dir, 0


def same_kp(a, b):
    """Две версии одного КП: имена без статусов/версий совпадают, либо почти совпадают при равных числах."""
    if a == b:
        return True
    if numbers_of(a) != numbers_of(b):
        return False
    return fuzz.token_sort_ratio(a, b) >= 88


def cmd_status():
    con = open_master()
    rows = con.execute("""SELECT id, path, fname, kind, kp_date, mtime, totals, agreed, n_items, obj_folder
                          FROM files""").fetchall()
    allf = con.execute("SELECT rel, fname FROM allfiles").fetchall()
    # двойники: в той же папке файл с тем же «стемом» и маркером согласования
    twins = {}
    for rel, f in allf:
        st = marker_status(f)
        if st:
            twins.setdefault((rel, stem_name(f)), set()).add(st)
    F = {}
    for fid, path, fname, kind, kp_date, mtime, totals, agreed, n_items, obj_folder in rows:
        rel = os.path.dirname(path)
        _, oparts = split_rel(rel)
        # маркер: имя файла, затем папки (глубже — приоритетнее), без папки объекта
        m = marker_status(fname)
        src = "name" if m else None
        if not m:
            for p in reversed(oparts[1:]):
                m = marker_status(p)
                if m:
                    src = "folder"
                    break
        lin, arch = lineage_of(rel)
        F[fid] = dict(id=fid, path=path, rel=rel, fname=fname, kind=kind, marker=m, src=src,
                      date=kp_date or dt.date.fromtimestamp(mtime).isoformat(), mtime=mtime,
                      totals=json.loads(totals or "[]"), agreed=agreed, n=n_items or 0,
                      lineage=lin, archived=arch, stem=stem_name(fname), status=None, status_src=None,
                      superseded_by=None)
    # 1) прямой маркер
    for f in F.values():
        if f["kind"] == "bot_output":
            f["status"] = "bot_output"
        elif f["marker"] in ("cancelled", "pending"):
            f["status"], f["status_src"] = f["marker"], f["src"]
        elif f["marker"] == "approved":
            f["status"], f["status_src"] = "approved", f["src"]
    # 2) подписанный двойник (pdf/скан «… согласовано») — только если в папке нет Excel-версии
    #    того же КП, согласованной по имени
    by_dir = {}
    for f in F.values():
        by_dir.setdefault(f["rel"], []).append(f)
    n_twin = 0
    for f in F.values():
        if f["status"] is not None:
            continue
        st = twins.get((f["rel"], f["stem"]), set())
        if "approved" in st and not ({"pending", "cancelled"} & st):
            rivals = [g for g in by_dir[f["rel"]] if g is not f and g["stem"] == f["stem"]
                      and g["status"] == "approved"]
            if not rivals:
                f["status"], f["status_src"] = "approved", "twin"
                n_twin += 1
    # 3) протокол итогов / ТТ → КП победителя по согласованной сумме
    n_prot = 0
    for rel, group in by_dir.items():
        prots = [g for g in group if g["kind"] in ("protocol", "tender_table") and g["agreed"]
                 and g["status"] not in ("pending", "cancelled")]
        for pr in prots:
            s = pr["agreed"]
            cands = [g for g in group if g["kind"] == "kp" and g["n"] > 0
                     and any(abs(t - s) / s < 0.005 for t in g["totals"])]
            if len(cands) == 1 and cands[0]["status"] is None:
                cands[0]["status"], cands[0]["status_src"] = "approved", "protocol"
                n_prot += 1
    for f in F.values():
        if f["status"] is None:
            f["status"] = "submitted" if f["kind"] == "kp" else f["kind"]
        if f["kind"] in ("protocol", "tender_table") and f["status"] == "approved":
            f["status"] = f["kind"] + "_approved"   # не источник цен
    # 4) версии: в пределах «линии» (папка до архива) новое согласованное заменяет старое того же КП
    lines = {}
    for f in F.values():
        if f["status"] == "approved":
            lines.setdefault(f["lineage"], []).append(f)

    def rank(f):   # новее = позже дата; при равенстве — не архив, «пере…», прямой маркер, mtime
        return (f["date"], 1 - f["archived"], 1 if re.search(r"пересоглас", f["fname"], re.I) else 0,
                1 if f["status_src"] == "name" else 0, f["mtime"])
    n_sup = 0
    for lin, group in lines.items():
        group.sort(key=rank, reverse=True)
        kept = []
        for f in group:
            newer = next((k for k in kept if same_kp(k["stem"], f["stem"])), None)
            if newer is None and f["archived"]:
                # архивная версия без явного «двойника»: заменена, если в линии есть более новая
                # согласованная с теми же номерами (корпус/лот/изм.)
                newer = next((k for k in kept if not k["archived"]
                              and numbers_of(k["stem"]) == numbers_of(f["stem"])), None)
            if newer is not None:
                f["status"], f["superseded_by"] = "superseded", newer["id"]
                n_sup += 1
            else:
                kept.append(f)
    con.executemany("""UPDATE files SET marker=?, status=?, status_src=?, superseded_by=?, archived=?,
                       lineage=?, stem=? WHERE id=?""",
                    [(f["marker"], f["status"], f["status_src"], f["superseded_by"], f["archived"],
                      f["lineage"], f["stem"], f["id"]) for f in F.values()])
    con.commit()
    print(f"двойники: +{n_twin}, по протоколам: +{n_prot}, заменено версиями: {n_sup}")
    for st, n, ni in con.execute("""SELECT status, COUNT(*), SUM(n_items) FROM files GROUP BY status
                                   ORDER BY 2 DESC"""):
        print(f"  {st:<24} {n:>6} файлов {ni or 0:>9} позиций")
    q = con.execute(f"""SELECT COUNT(*), SUM(n_items) FROM files WHERE status='approved' AND n_items>0
                        AND kp_date >= '{MIN_DATE}'""").fetchone()
    print(f"действующие согласованные с {MIN_DATE}: {q[0]} файлов, {q[1]} позиций")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=["scan", "status", "build"])
    ap.add_argument("--workers", type=int, default=12)
    ap.add_argument("--force", action="store_true", help="переразобрать все файлы (после правки парсера)")
    a = ap.parse_args()
    if a.cmd == "scan":
        cmd_scan(a.workers, a.force)
    elif a.cmd == "status":
        cmd_status()
    else:
        import build2
        build2.build()
