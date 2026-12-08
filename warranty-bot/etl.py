# -*- coding: utf-8 -*-
"""
ETL: обход папки «ТЕНДЕРНЫЙ ОТДЕЛ», извлечение позиций (наименование/ед.изм/цена)
из исторических КП в SQLite-базу tender.db с FTS5-индексом.

Запуск:  python -X utf8 etl.py [--root PATH] [--db tender.db] [--limit N]
"""
import argparse
import datetime as dt
import json
import os
import re
import sqlite3
import sys
import traceback

import openpyxl

# ---------------------------------------------------------------- нормализация

def norm_text(s):
    if s is None:
        return ""
    s = str(s).replace("\xa0", " ").replace("\n", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s

def norm_key(s):
    """Ключ для дедупликации/точного поиска: нижний регистр, ё→е, без пунктуации."""
    s = norm_text(s).lower().replace("ё", "е")
    s = re.sub(r"[^a-zа-я0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

UNIT_MAP = {
    "м2": "м2", "м²": "м2", "кв.м": "м2", "кв.м.": "м2", "кв м": "м2", "m2": "м2",
    "м3": "м3", "м³": "м3", "куб.м": "м3", "куб.м.": "м3",
    "п.м": "мп", "п.м.": "мп", "пм": "мп", "м.п": "мп", "м.п.": "мп", "мп": "мп",
    "шт": "шт", "шт.": "шт", "ш т": "шт",
    "компл": "компл", "компл.": "компл", "к-т": "компл", "кт": "компл", "комплект": "компл",
    "комп": "компл", "ком": "компл", "к/т": "компл",
    "м/п": "мп", "п/м": "мп", "пог.м": "мп", "погм": "мп", "п.м.": "мп",
    "чел/дн": "чел/дн", "ч/д": "чел/дн", "чел.дн": "чел/дн", "чел-дн": "чел/дн",
    "чел/день": "чел/дн", "человек/день": "чел/дн", "чел/ден": "чел/дн",
    "чел.ден": "чел/дн", "челден": "чел/дн", "чел-день": "чел/дн", "ч/дн": "чел/дн",
    "м": "м", "т": "т", "кг": "кг", "л": "л", "точка": "точка", "тчк": "точка",
}

KNOWN_UNITS = set(UNIT_MAP.values()) | {"м2", "м3", "мп", "шт", "компл", "м", "т", "кг", "л",
                                        "точка", "га", "м/п", "уп", "рулон", "лист", "пог.м"}

def norm_unit(s):
    k = norm_text(s).lower().replace(" ", "").rstrip(".")
    k2 = norm_text(s).lower().rstrip(".")
    for key in (k, k2):
        if key in UNIT_MAP:
            return UNIT_MAP[key]
    return norm_text(s).lower()[:12]

def to_num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = norm_text(v).replace(" ", "").replace(",", ".")
    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in ("-", "."):
        return None
    try:
        return float(s)
    except ValueError:
        return None

# ------------------------------------------------------- коммерческие названия объектов

_OBJ_MAP = None
_WT_MAP = None

# подобъекты, а не виды работ: «1. ЖД», «2. Социальные объекты», «ДОУ 20», «ФОС», «ОДЦ»…
# Внутри них вид работ лежит ГЛУБЖЕ, причём вложенность бывает двойной
# (2. Социальные объекты → ОДЦ → АППЗ), поэтому спускаемся в цикле.
RX_SUBOBJ = re.compile(
    r"^\d+\.\s|^живи клуб$|^архив$|^!?архив|корпус|^школа|^доу\b|^поликлиника|"
    r"^паркинг\s*\d|секция|^фос$|^одц$|^лот\s*\d|^\d+\.\d+$", re.I)


def pick_worktype(parts):
    """parts — компоненты пути ПАПКИ относительно корня ([объект, ур.2, ур.3, …]).
    Возвращает сырое имя вида работ, пропуская уровни-подобъекты."""
    i = 1
    while i < len(parts) - 1 and RX_SUBOBJ.search(parts[i]):
        i += 1
    return parts[i] if i < len(parts) else ""


def map_worktype(name):
    """Сырое имя папки → каноническое название вида работ (worktype_map.json)."""
    global _WT_MAP
    if _WT_MAP is None:
        _WT_MAP = {}
        try:
            p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "worktype_map.json")
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            for wt in d.get("worktypes", []):
                for a in wt.get("aliases", []):
                    _WT_MAP[a.strip().lower()] = wt["canonical"]
                _WT_MAP[wt["canonical"].strip().lower()] = wt["canonical"]
            for nw in d.get("not_worktypes", []):   # подобъекты/служебные папки → пусто
                _WT_MAP[str(nw).strip().lower()] = ""
        except Exception:
            pass
    if not name:
        return name
    return _WT_MAP.get(str(name).strip().lower(), name)


def map_object(name):
    """Папка/сырое название объекта → коммерческое название ЖК (object_map.json, из trest_db)."""
    global _OBJ_MAP
    if _OBJ_MAP is None:
        _OBJ_MAP = {}
        try:
            p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "object_map.json")
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            for k, v in d.items():
                if isinstance(v, str) and not k.startswith("_"):
                    _OBJ_MAP[k.strip().lower()] = v
            for k, v in (d.get("_из_trest_db_raw") or {}).items():
                _OBJ_MAP[k.strip().lower()] = v
        except Exception:
            pass
    if not name:
        return name
    return _OBJ_MAP.get(str(name).strip().lower(), name)

# ---------------------------------------------------------------- поиск шапки

RX_NAME = re.compile(r"наименован|назван", re.I)
RX_UNIT = re.compile(r"ед\.?\s*(ца\s*)?\s*изм|единиц", re.I)
RX_QTY = re.compile(r"кол[\s\-.]*во|количество", re.I)
RX_PRICE = re.compile(  # «Стоимость изделия за 1 шт.», «Стоимость … за ед.» — это цена, не итог
    r"цена|стоимост[^,;]{0,30}за\s*(\d+([.,]\d+)?\s*)?(ед|шт|м\b|м2|м3|м²|м³|компл|кг|тн?\b|л\b|п\.?\s?м|точк|1)", re.I)
RX_TOTAL = re.compile(r"стоимост|сумма", re.I)
RX_MARK = re.compile(r"тип|марка|артикул|характерист", re.I)
RX_VENDOR = re.compile(r"производит|поставщик", re.I)
RX_STOP = re.compile(r"^(итого|всего|в т\.?ч|транспортн|ндс|стоимость на|основные условия)", re.I)
RX_DATE = re.compile(r"дата\s+(подачи|запроса)", re.I)
RX_SUPPLIER_CELL = re.compile(r"коммерческое\s+предложение\s+(.{3,80})", re.I)
RX_ORG = re.compile(r'((?:ооо|ао|зао|ип|пао)\s*["«][^"»]{2,60}["»]?|(?:ооо|ао|зао|ип|пао)\s+[\w\-]{2,40})', re.I)

MAX_HEADER_SCAN = 45
MAX_COLS = 40

def find_header(rows):
    """rows: список списков значений. Возвращает (row_idx, colmap) или None."""
    for i, row in enumerate(rows[:MAX_HEADER_SCAN]):
        cells = [norm_text(c) for c in row]
        name_c = unit_c = None
        for j, c in enumerate(cells):
            if c and RX_NAME.search(c) and name_c is None:
                name_c = j
            if c and RX_UNIT.search(c) and unit_c is None:
                unit_c = j
        if name_c is None or unit_c is None:
            continue
        # колонки цен/сумм ищем в этой строке и 1-2 следующих (двухъярусные шапки)
        colmap = {"name": name_c, "unit": unit_c, "qty": None, "mark": None,
                  "vendor": None, "price": [], "total": []}
        for j, c in enumerate(cells):
            if not c:
                continue
            if RX_QTY.search(c) and colmap["qty"] is None:
                colmap["qty"] = j
            if RX_MARK.search(c) and j != name_c and colmap["mark"] is None:
                colmap["mark"] = j
            if RX_VENDOR.search(c) and colmap["vendor"] is None:
                colmap["vendor"] = j
        for extra in range(0, 3):
            if i + extra >= len(rows):
                break
            for j, c in enumerate([norm_text(x) for x in rows[i + extra]]):
                if not c or j >= MAX_COLS:
                    continue
                if RX_PRICE.search(c) and j not in colmap["price"]:
                    colmap["price"].append(j)
                elif RX_TOTAL.search(c) and not RX_PRICE.search(c) and j not in colmap["total"]:
                    colmap["total"].append(j)
                # «Кол-во» часто стоит во втором ярусе шапки (под «Выполнено работ»)
                elif colmap["qty"] is None and RX_QTY.search(c):
                    colmap["qty"] = j
        # подпись каждой колонки цены: «материалы» или «работа» (ищем в шапке рядом/выше)
        def price_label(j):
            for rr in range(max(0, i - 2), min(i + 3, len(rows))):
                for cc in (j, j - 1, j - 2):
                    if cc < 0 or cc >= len(rows[rr]):
                        continue
                    t = norm_text(rows[rr][cc]).lower()
                    if "матер" in t or "оборуд" in t or "издели" in t:
                        return "материалы"
                    if t.startswith("работ") or "монтаж" in t:
                        return "работа"
            return None
        colmap["price_labels"] = [price_label(j) for j in colmap["price"]]

        if colmap["price"] or colmap["total"]:
            # пропускаем ярусы шапки: данные начинаются после последней строки, где
            # в колонке name пусто ИЛИ текст всё ещё похож на заголовок
            data_start = i + 1
            while data_start < min(i + 4, len(rows)):
                nm = norm_text(rows[data_start][name_c]) if name_c < len(rows[data_start]) else ""
                if nm and not RX_PRICE.search(nm) and not RX_UNIT.search(nm) and nm not in ("1", "2", "3", "4"):
                    break
                data_start += 1
            return i, data_start, colmap
    return None

# ---------------------------------------------------------------- метаданные

def extract_meta(rows, fname):
    meta = {"date": None, "supplier": None, "obj_hint": None}
    for row in rows[:15]:
        for j, c in enumerate(row):
            t = norm_text(c)
            if not t:
                continue
            if meta["date"] is None and RX_DATE.search(t):
                m = re.search(r"(\d{2}[./]\d{2}[./]\d{4})", t)
                if m:
                    meta["date"] = m.group(1).replace("/", ".")
                else:  # дата в соседней ячейке
                    for k in range(j + 1, min(j + 4, len(row))):
                        v = row[k]
                        if isinstance(v, dt.datetime):
                            meta["date"] = v.strftime("%d.%m.%Y")
                            break
                        m2 = re.search(r"(\d{2}[./]\d{2}[./]\d{4})", norm_text(v))
                        if m2:
                            meta["date"] = m2.group(1).replace("/", ".")
                            break
            if isinstance(c, dt.datetime) and meta["date"] is None:
                meta["date"] = c.strftime("%d.%m.%Y")
            if meta["supplier"] is None:
                m = RX_SUPPLIER_CELL.search(t)
                if m:
                    mo = RX_ORG.search(t)
                    meta["supplier"] = norm_text(mo.group(1)) if mo else norm_text(m.group(1))[:60]
            if meta["obj_hint"] is None and t.lower().startswith("объект"):
                nxt = t.split(":", 1)
                meta["obj_hint"] = norm_text(nxt[1])[:120] if len(nxt) > 1 and nxt[1].strip() else None
    if meta["supplier"] is None:
        mo = RX_ORG.search(fname)
        if mo:
            meta["supplier"] = mo.group(1)
    return meta

# ---------------------------------------------------------------- разбор листа

def parse_sheet(ws, fname, require_price=True):
    rows = []
    for row in ws.iter_rows(max_col=MAX_COLS, values_only=True):
        rows.append(list(row))
        if len(rows) > 3000:
            break
    hdr = find_header(rows)
    if hdr is None:
        return None, [], None
    hdr_i, data_start, cm = hdr
    cm["header_row"] = hdr_i + 1  # 1-based строка шапки (для вставки колонки примечаний)
    meta = extract_meta(rows, fname)
    items = []
    empty_streak = 0
    for r in range(data_start, len(rows)):
        row = rows[r]
        def cell(j):
            return row[j] if j is not None and j < len(row) else None
        name = norm_text(cell(cm["name"]))
        if not name:
            empty_streak += 1
            if empty_streak > 15:
                break
            continue
        empty_streak = 0
        if RX_STOP.search(name):
            continue
        unit = norm_unit(cell(cm["unit"]))
        parts = [to_num(cell(j)) for j in cm["price"]]  # по колонкам цен (материалы/работа/...)
        prices = [p for p in parts if p is not None and p > 0]
        totals = [to_num(cell(j)) for j in cm["total"]]
        totals = [t for t in totals if t is not None and t > 0]
        qty = to_num(cell(cm["qty"]))
        # раздел (нет ед.изм. и нет кол-ва) пропускаем
        if not unit and qty is None:
            continue
        if not prices:
            if require_price:
                continue
            # без цены строка считается позицией только при осмысленной ед.изм. или числовом кол-ве
            if unit not in KNOWN_UNITS and qty is None:
                continue
            unit_price = None
        else:
            unit_price = sum(prices)  # материалы + работа, если раздельно
            if unit_price <= 0 or unit_price > 1e9:
                continue
        items.append({
            "name": name[:300],
            "mark": norm_text(cell(cm["mark"]))[:120] or None,
            "vendor": norm_text(cell(cm["vendor"]))[:120] or None,
            "unit": unit or None,
            "qty": qty,
            "unit_price": round(unit_price, 2) if unit_price is not None else None,
            "parts": parts if len(parts) > 1 else None,  # компоненты цены по колонкам
            "total": round(totals[0], 2) if totals else None,
            "row": r + 1,
        })
    return meta, items, cm

# ---------------------------------------------------------------- обход файлов

SKIP_NAME = re.compile(r"^~\$|график отпуск|шаблон пуст", re.I)
PRIO = re.compile(r"согласовано|тендерная таблица|тендер", re.I)

def crawl(root, db_path, limit=None):
    con = sqlite3.connect(db_path)
    con.executescript("""
    DROP TABLE IF EXISTS items;
    DROP TABLE IF EXISTS files;
    CREATE TABLE files(
        id INTEGER PRIMARY KEY, path TEXT UNIQUE, mtime REAL, status TEXT,
        n_items INTEGER DEFAULT 0, object TEXT, worktype TEXT, err TEXT);
    CREATE TABLE items(
        id INTEGER PRIMARY KEY, file_id INTEGER REFERENCES files(id),
        sheet TEXT, row INTEGER, name TEXT, name_key TEXT, mark TEXT, vendor TEXT,
        unit TEXT, qty REAL, unit_price REAL, parts TEXT, total REAL,
        supplier TEXT, kp_date TEXT, object TEXT, worktype TEXT, approved INTEGER);
    CREATE INDEX idx_items_key ON items(name_key);
    """)
    try:
        con.execute("DROP TABLE IF EXISTS items_fts")
        con.execute("CREATE VIRTUAL TABLE items_fts USING fts5(name, mark, content='items', content_rowid='id')")
        has_fts = True
    except sqlite3.OperationalError:
        has_fts = False
    stats = {"files": 0, "parsed": 0, "no_table": 0, "error": 0, "skipped_ext": 0, "items": 0}
    count = 0
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not d.startswith("~")]
        rel = os.path.relpath(dirpath, root)
        parts = rel.split(os.sep) if rel != "." else []
        obj = parts[0] if parts else ""
        if obj in ("СПРАВОЧНИКИ", "ШАБЛОНЫ", "Реклама объектов"):
            continue
        worktype = map_worktype(pick_worktype(parts))
        for fn in filenames:
            ext = os.path.splitext(fn)[1].lower()
            if SKIP_NAME.search(fn):
                continue
            if ext not in (".xlsx", ".xlsm"):
                if ext in (".xls", ".ods"):
                    stats["skipped_ext"] += 1
                continue
            path = os.path.join(dirpath, fn)
            stats["files"] += 1
            count += 1
            if limit and count > limit:
                break
            # «соглас…» ищем в пути ОТНОСИТЕЛЬНО корня (корень «ТЕНДЕРНЫЙ ОТДЕЛ» ловил бы «тендер»)
            approved = 1 if re.search(r"соглас", os.path.join(rel, fn), re.I) else 0
            try:
                wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            except Exception as e:
                stats["error"] += 1
                con.execute("INSERT OR IGNORE INTO files(path,mtime,status,err,object,worktype) VALUES(?,?,?,?,?,?)",
                            (path, os.path.getmtime(path), "error", str(e)[:200], obj, worktype))
                continue
            file_items = 0
            cur = con.execute(
                "INSERT OR IGNORE INTO files(path,mtime,status,object,worktype) VALUES(?,?,?,?,?)",
                (path, os.path.getmtime(path), "pending", obj, worktype))
            file_id = cur.lastrowid
            try:
                mtime_date = dt.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d.%m.%Y")
                for sn in wb.sheetnames[:6]:
                    ws = wb[sn]
                    meta, items, _cm = parse_sheet(ws, fn)
                    if items and not meta.get("date"):
                        meta["date"] = mtime_date  # нет даты в шапке — берём дату файла
                    for it in items:
                        con.execute("""INSERT INTO items(file_id,sheet,row,name,name_key,mark,vendor,unit,qty,
                                       unit_price,parts,total,supplier,kp_date,object,worktype,approved)
                                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                    (file_id, sn, it["row"], it["name"], norm_key(it["name"]),
                                     it["mark"], it["vendor"], it["unit"], it["qty"],
                                     it["unit_price"], json.dumps(it["parts"]) if it.get("parts") else None,
                                     it["total"],
                                     meta.get("supplier"), meta.get("date"), obj, worktype, approved))
                    file_items += len(items)
                status = "ok" if file_items else "no_table"
                stats["parsed" if file_items else "no_table"] += 1
                stats["items"] += file_items
                con.execute("UPDATE files SET status=?, n_items=? WHERE id=?", (status, file_items, file_id))
            except Exception as e:
                stats["error"] += 1
                con.execute("UPDATE files SET status='error', err=? WHERE id=?",
                            (traceback.format_exc()[-200:], file_id))
            finally:
                wb.close()
            if stats["files"] % 250 == 0:
                con.commit()
                print(f"  ... {stats['files']} файлов, {stats['items']} позиций", flush=True)
        if limit and count > limit:
            break
    if has_fts:
        con.execute("INSERT INTO items_fts(rowid, name, mark) SELECT id, name, COALESCE(mark,'') FROM items")
    con.commit()
    con.close()
    return stats

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=r"C:\Users\Белов ВЕ\Desktop\ТЕНДЕРНЫЙ ОТДЕЛ")
    ap.add_argument("--db", default="tender.db")
    ap.add_argument("--limit", type=int, default=None)
    a = ap.parse_args()
    st = crawl(a.root, a.db, a.limit)
    print(json.dumps(st, ensure_ascii=False, indent=1))
