# -*- coding: utf-8 -*-
"""
Сборка серверной базы v2 (data/tender2.db) из master.db:
только ДЕЙСТВУЮЩИЕ СОГЛАСОВАННЫЕ КП (status='approved') с датой ≥ 2023-01-01, без листов-калькуляций.
Раздел позиции: классификация по позиции (names_class), иначе — по папке (razdel_map.json).
"""
import datetime as dt
import json
import os
import re
import sqlite3
import time

import etl2

HERE = os.path.dirname(os.path.abspath(__file__))
CLASS_PATH = os.path.join(etl2.DATA, "names_class.json")     # результат classify_names.py
VIDY_PATH = os.path.join(HERE, "vidy.json")                  # справочник v2 (разделы → виды)

SCHEMA = """
CREATE TABLE files(
    id INTEGER PRIMARY KEY, path TEXT, fname TEXT, object TEXT, obj_folder TEXT, razdel_folder TEXT,
    razdel TEXT, subpath TEXT, kp_date TEXT, year INTEGER, supplier TEXT, status_src TEXT,
    n_items INTEGER, lineage TEXT, stem TEXT, archived INTEGER);
CREATE TABLE items(
    id INTEGER PRIMARY KEY, file_id INTEGER, sheet TEXT, row INTEGER, section TEXT,
    name TEXT, name_key TEXT, mark TEXT, vendor TEXT, unit TEXT, qty REAL,
    price REAL, price_mat REAL, price_work REAL, total REAL,
    kp_date TEXT, year INTEGER, object TEXT, razdel TEXT, vid TEXT, tip TEXT, supplier TEXT);
CREATE TABLE name_class(name_key TEXT, razdel_hint TEXT, razdel TEXT, vid TEXT, tip TEXT, conf INTEGER,
    PRIMARY KEY(name_key, razdel_hint));
CREATE TABLE meta(k TEXT PRIMARY KEY, v TEXT);
"""
INDEXES = """
CREATE INDEX idx_items_key ON items(name_key);
CREATE INDEX idx_items_cat ON items(razdel, vid);
CREATE INDEX idx_items_obj ON items(object, year);
CREATE INDEX idx_items_date ON items(kp_date);
CREATE INDEX idx_items_file ON items(file_id);
"""


def razdel_lookup():
    d = json.load(open(os.path.join(HERE, "razdel_map.json"), encoding="utf-8"))
    m = {}
    for r in d["razdely"]:
        m[r["name"].lower()] = r["name"]
        for a in r["aliases"]:
            m[a.lower()] = r["name"]
    combined = set(d.get("combined", []))
    return m, combined


def folder_razdel(raw, lookup, combined):
    k = (raw or "").strip().lower()
    if not k or k in combined:
        return None
    return lookup.get(k)


# Разделы-близнецы с одним набором видов: кровля здания / стилобата, витражи из алюминиевого / стального профиля.
# По наименованию их не различить («Устройство пароизоляции»), поэтому — по КП: подпапка, имя файла, лист,
# раздел внутри КП, наименование. Применяется и к подсказке для ИИ, и к его ответу.
RX_STYLOBATE = re.compile(r"стилобат|силобат|автостоянк", re.I)
RX_STEEL_PROFILE = re.compile(r"стальн\w*\s+(?:профил|витраж)|витраж\w*\s+(?:из\s+)?стал|профил\w*\s+из\s+стали|"
                              r"(?<![а-яёa-z])(?:jansen|янсен|forster|форстер)(?![а-яёa-z])", re.I)
TWINS = [("Кровля здания", "Кровля стилобата", RX_STYLOBATE),
         ("Витражи из алюминиевого профиля", "Витражи из стального профиля", RX_STEEL_PROFILE)]
# КП на бетонные полы паркинга (лежат в «Отделке»): все его позиции — один вид работ
RX_PARK_FLOOR = re.compile(r"бетонн\w*\s+пол|пол\w*\s+(?:в\s+)?(?:паркинг|автостоянк)", re.I)
PARK_FLOOR = ("Отделка", "Бетонные полы паркинга")


def twin_razdel(razdel, ctx):
    for base, twin, rx in TWINS:
        if razdel in (base, twin):
            return twin if rx.search(ctx) else base
    return razdel


def item_context(*parts):
    return " ".join(p for p in parts if p)


def class_hint(frazdel, rfold, ctx):
    """Подсказка раздела для классификатора (часть ключа names_class): раздел папки с учётом близнецов."""
    return twin_razdel(frazdel, ctx) if frazdel else (rfold or "")


def sheet_names(sheets_json):
    try:
        return " ".join(s["name"] for s in json.loads(sheets_json or "[]"))
    except Exception:
        return ""


def load_class():
    try:
        return json.load(open(CLASS_PATH, encoding="utf-8"))
    except Exception:
        return {}


def build(out_path=None):
    t0 = time.time()
    out_path = out_path or etl2.SERVER_DB
    tmp = out_path + ".tmp"
    if os.path.exists(tmp):
        os.remove(tmp)
    lookup, combined = razdel_lookup()
    cls = load_class()   # {"name_key|razdel_hint": [razdel, vid, tip, conf]}
    src = sqlite3.connect(etl2.MASTER)
    dst = sqlite3.connect(tmp)
    dst.executescript(SCHEMA)
    files = src.execute(f"""SELECT id, path, fname, object, obj_folder, razdel_folder, subpath, kp_date, supplier,
                                   status_src, lineage, stem, archived, sheets
                            FROM files WHERE status='approved' AND kp_date >= '{etl2.MIN_DATE}'""").fetchall()
    n_items = 0
    unk = {}
    for (fid, path, fname, obj, obj_folder, rfold, sub, kp_date, supp, ssrc, lin, stem, arch, sheets) in files:
        frazdel = folder_razdel(rfold, lookup, combined)
        if frazdel is None and rfold:
            unk[rfold] = unk.get(rfold, 0) + 1
        year = int(kp_date[:4])
        rows = src.execute("""SELECT sheet, row, section, name, name_key, mark, vendor, unit, qty, price, price_mat,
                                     price_work, total FROM items WHERE file_id=? AND calc=0""", (fid,)).fetchall()
        if not rows:
            continue
        file_razdel = twin_razdel(frazdel, item_context(sub, fname, sheet_names(sheets))) if frazdel else None
        park_floor = bool(RX_PARK_FLOOR.search(item_context(sub, fname)))
        batch = []
        for (sheet, row, section, name, key, mark, vendor, unit, qty, price, pm, pw, total) in rows:
            ctx = item_context(sub, fname, sheet, section, name)
            c = cls.get(f"{key}|{class_hint(frazdel, rfold, ctx)}")
            if c:
                razdel, vid, tip = twin_razdel(c[0], ctx), c[1], c[2]
            else:
                razdel, vid, tip = (twin_razdel(frazdel, ctx) if frazdel else None), None, None
            if park_floor and razdel == PARK_FLOOR[0]:
                vid = PARK_FLOOR[1]
            batch.append((fid, sheet, row, section, name, key, mark, vendor, unit, qty, price, pm, pw, total,
                          kp_date, year, obj, razdel, vid, tip, supp))
        dst.execute("""INSERT INTO files(id, path, fname, object, obj_folder, razdel_folder, razdel, subpath, kp_date,
                       year, supplier, status_src, n_items, lineage, stem, archived)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (fid, path, fname, obj, obj_folder, rfold, file_razdel, sub, kp_date, year, supp, ssrc, len(batch),
                     lin, stem, arch))
        dst.executemany("""INSERT INTO items(file_id, sheet, row, section, name, name_key, mark, vendor, unit, qty,
                           price, price_mat, price_work, total, kp_date, year, object, razdel, vid, tip, supplier)
                           VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", batch)
        n_items += len(batch)
    for k, v in cls.items():
        key, hint = k.split("|", 1)
        dst.execute("INSERT OR REPLACE INTO name_class VALUES(?,?,?,?,?,?)", (key, hint, v[0], v[1], v[2], v[3]))
    dst.executescript(INDEXES)
    dst.execute("CREATE VIRTUAL TABLE items_fts USING fts5(name, mark, content='items', content_rowid='id')")
    dst.execute("INSERT INTO items_fts(rowid, name, mark) SELECT id, name, COALESCE(mark,'') FROM items")
    # уникальные наименования — по ним ищутся кандидаты (в 10+ раз меньше строк, чем items)
    dst.executescript("""
    CREATE TABLE names(id INTEGER PRIMARY KEY, name_key TEXT, unit TEXT, name TEXT, n INTEGER, d0 TEXT, d1 TEXT,
                       razdel TEXT, vid TEXT);
    INSERT INTO names
        SELECT MIN(id), name_key, unit, MIN(name), COUNT(*), MIN(kp_date), MAX(kp_date), MAX(razdel), MAX(vid)
        FROM items GROUP BY name_key, unit;
    CREATE INDEX idx_names_key ON names(name_key);
    CREATE VIRTUAL TABLE names_fts USING fts5(name, content='names', content_rowid='id');
    INSERT INTO names_fts(rowid, name) SELECT id, name FROM names;
    -- каталог: свёртка по разделу/виду/типу/объекту/году (дерево и списки строятся по ней мгновенно)
    CREATE TABLE cat AS
        SELECT IFNULL(razdel,'') AS razdel, IFNULL(vid,'') AS vid, IFNULL(tip,'') AS tip, IFNULL(object,'') AS object,
               year, name_key, IFNULL(unit,'') AS unit, COUNT(*) AS n, MIN(price) AS pmin, MAX(kp_date) AS dlast
        FROM items GROUP BY 1, 2, 3, 4, 5, 6, 7;
    CREATE INDEX idx_cat_rv ON cat(razdel, vid);
    CREATE INDEX idx_cat_oy ON cat(object, year);
    CREATE INDEX idx_cat_key ON cat(name_key, unit);
    """)
    src_max = src.execute("SELECT MAX(mtime) FROM files").fetchone()[0]
    meta = {"built": dt.datetime.now().isoformat(timespec="seconds"),
            "source_updated": dt.datetime.fromtimestamp(src_max).isoformat(timespec="seconds") if src_max else None,
            "min_date": etl2.MIN_DATE, "files": len(files), "items": n_items}
    for k, v in meta.items():
        dst.execute("INSERT INTO meta VALUES(?,?)", (k, json.dumps(v, ensure_ascii=False)))
    if os.path.exists(VIDY_PATH):
        dst.execute("INSERT INTO meta VALUES('vidy', ?)", (open(VIDY_PATH, encoding="utf-8").read(),))
    dst.commit()
    dst.execute("VACUUM")
    dst.close()
    src.close()
    os.replace(tmp, out_path)
    print(f"tender2.db: {len(files)} файлов, {n_items} позиций, {os.path.getsize(out_path) / 1e6:.0f} МБ, "
          f"{time.time() - t0:.0f} с")
    if unk:
        print("папки без раздела (топ):", sorted(unk.items(), key=lambda x: -x[1])[:40])


if __name__ == "__main__":
    build()
