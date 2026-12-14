# -*- coding: utf-8 -*-
"""
Режим «сравнение с загруженными КП»: пользователь вместе с проверяемым КП загружает одно или
несколько ранее согласованных КП. Из них собирается временная база той же схемы, что tender2.db,
и проверка идёт по ней штатным строгим режимом: цены берутся ТОЛЬКО из загруженных КП.

Каждый загруженный файл — отдельный «объект-источник» (его имя), дата — из шапки КП,
из имени файла или дата загрузки.
"""
import datetime as dt
import json
import os
import re
import sqlite3

import build2
import etl
import etl2

MAX_COMPARE_FILES = 20


class CompareError(ValueError):
    pass


def display_name(path):
    """Имя файла без служебного префикса загрузки «<fid>_»."""
    return re.sub(r"^[0-9a-f]{10}_", "", os.path.basename(path))


def parse(path):
    """etl2.parse_file без исключений (битый или запароленный файл → err и пустой список)."""
    try:
        return etl2.parse_file(path)
    except Exception as e:
        return {"err": f"{type(e).__name__}: {e}", "items": [], "meta": {}}


def problem_text(res):
    """Почему из файла не взять цены — человеческим языком."""
    if res.get("err") and not res.get("items"):
        return "файл не читается (повреждён или защищён паролем)"
    return "позиции с ценами не найдены"


def priced_items(res):
    """Позиции основных листов (не калькуляций), у которых есть хоть одна цена."""
    return [it for it in res.get("items") or [] if not it.get("calc")
            and any(isinstance(it.get(k), (int, float)) and it.get(k) for k in ("price", "price_mat", "price_work"))]


def _classifier(main_db):
    """Раздел/вид позиции по основной базе (names) — только для подписи в отчёте."""
    if not main_db or not os.path.exists(main_db):
        return lambda key, unit: (None, None), None
    con = sqlite3.connect(f"file:{main_db}?mode=ro", uri=True)

    def lookup(key, unit):
        try:
            r = con.execute("SELECT razdel, vid FROM names WHERE name_key=? AND IFNULL(unit,'')=? LIMIT 1",
                            (key, unit or "")).fetchone()
            return (r[0], r[1]) if r else (None, None)
        except sqlite3.Error:
            return None, None
    return lookup, con


def build(paths, out_db, main_db=None):
    """Собрать базу сравнения из файлов paths в out_db.
    → {"files": [{"name", "object", "kp_date", "n"}], "objects": [...], "date_from", "date_to"}.
    CompareError — если ни в одном файле не нашлось позиций с ценами."""
    if not paths:
        raise CompareError("Не загружено ни одного КП для сравнения.")
    if len(paths) > MAX_COMPARE_FILES:
        raise CompareError(f"КП для сравнения — не больше {MAX_COMPARE_FILES} файлов.")
    if os.path.exists(out_db):
        os.remove(out_db)
    classify, ccon = _classifier(main_db)
    con = sqlite3.connect(out_db)
    con.executescript(build2.SCHEMA)
    today = dt.date.today().isoformat()
    report, problems, used_objects = [], [], set()
    try:
        for i, path in enumerate(paths, 1):
            name = display_name(path)
            res = parse(path)
            items = priced_items(res)
            if not items:
                problems.append(f"{name} ({problem_text(res)})")
                continue
            meta = res.get("meta") or {}
            kp_date, _src = etl2.iso_date(meta.get("date"), None, name)
            date_found = bool(kp_date)
            kp_date = kp_date or today
            obj = name
            if obj in used_objects:            # два файла с одинаковым именем
                obj = f"{name} ({i})"
            used_objects.add(obj)
            year = int(kp_date[:4])
            supplier = meta.get("supplier")
            cur = con.execute(
                """INSERT INTO files(path, fname, object, obj_folder, razdel_folder, razdel, subpath, kp_date, year,
                   supplier, status_src, n_items, lineage, stem, archived) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,0)""",
                (path, name, obj, None, None, None, None, kp_date, year, supplier, "uploaded", len(items),
                 None, etl2.stem_name(name)))
            fid = cur.lastrowid
            batch = []
            for it in items:
                key = etl.norm_key(it["name"])
                razdel, vid = classify(key, it.get("unit"))
                batch.append((fid, it.get("sheet"), it.get("row"), it.get("section"), it["name"], key, it.get("mark"),
                              it.get("vendor"), it.get("unit"), it.get("qty"), it.get("price"), it.get("price_mat"),
                              it.get("price_work"), it.get("total"), kp_date, year, obj, razdel, vid, None, supplier))
            con.executemany(
                """INSERT INTO items(file_id, sheet, row, section, name, name_key, mark, vendor, unit, qty, price,
                   price_mat, price_work, total, kp_date, year, object, razdel, vid, tip, supplier)
                   VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", batch)
            report.append({"name": name, "object": obj, "kp_date": kp_date, "date_found": date_found, "n": len(batch)})
        if not report:
            raise CompareError("В КП для сравнения не найдено позиций с ценами: " + "; ".join(problems))
        con.executescript(build2.INDEXES)
        con.executescript("""
        CREATE VIRTUAL TABLE items_fts USING fts5(name, mark, content='items', content_rowid='id');
        INSERT INTO items_fts(rowid, name, mark) SELECT id, name, COALESCE(mark,'') FROM items;
        CREATE TABLE names(id INTEGER PRIMARY KEY, name_key TEXT, unit TEXT, name TEXT, n INTEGER, d0 TEXT, d1 TEXT,
                           razdel TEXT, vid TEXT);
        INSERT INTO names
            SELECT MIN(id), name_key, unit, MIN(name), COUNT(*), MIN(kp_date), MAX(kp_date), MAX(razdel), MAX(vid)
            FROM items GROUP BY name_key, unit;
        CREATE INDEX idx_names_key ON names(name_key);
        CREATE VIRTUAL TABLE names_fts USING fts5(name, content='names', content_rowid='id');
        INSERT INTO names_fts(rowid, name) SELECT id, name FROM names;
        CREATE TABLE cat AS
            SELECT IFNULL(razdel,'') AS razdel, IFNULL(vid,'') AS vid, IFNULL(tip,'') AS tip,
                   IFNULL(object,'') AS object, year, name_key, IFNULL(unit,'') AS unit, COUNT(*) AS n,
                   MIN(price) AS pmin, MAX(kp_date) AS dlast
            FROM items GROUP BY 1, 2, 3, 4, 5, 6, 7;
        """)
        meta = {"built": dt.datetime.now().isoformat(timespec="seconds"), "mode": "compare",
                "files": len(report), "items": sum(r["n"] for r in report)}
        for k, v in meta.items():
            con.execute("INSERT INTO meta VALUES(?,?)", (k, json.dumps(v, ensure_ascii=False)))
        if ccon is not None:
            r = ccon.execute("SELECT v FROM meta WHERE k='vidy'").fetchone()
            if r:
                con.execute("INSERT INTO meta VALUES('vidy', ?)", (r[0],))
        con.commit()
    finally:
        con.close()
        if ccon is not None:
            ccon.close()
    dates = [r["kp_date"] for r in report]
    return {"files": report, "skipped": problems, "objects": [r["object"] for r in report],
            "date_from": min(dates), "date_to": max(dates)}
