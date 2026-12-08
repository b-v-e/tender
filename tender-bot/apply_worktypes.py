# -*- coding: utf-8 -*-
"""Применяет справочник видов работ (worktype_map.json) к готовой базе:
пересчитывает files.worktype и items.worktype без полной пересборки.

Запуск:  python -X utf8 apply_worktypes.py [--db tender_v3.db] [--root PATH]
"""
import argparse
import os
import sqlite3
from collections import Counter

from etl import pick_worktype, map_worktype

DEFAULT_ROOT = r"C:\Users\Белов ВЕ\Desktop\ТЕНДЕРНЫЙ ОТДЕЛ"


def apply(db_path, root):
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row
    rows = con.execute("SELECT id, path FROM files").fetchall()

    before = Counter(r[0] for r in con.execute(
        "SELECT worktype FROM items WHERE worktype IS NOT NULL AND worktype != ''"))
    # ВАЖНО: пути в базе виндовые («…\ТЕНДЕРНЫЙ ОТДЕЛ\…»), а скрипт может исполняться на Linux,
    # поэтому разделители нормализуем сами, а не через os.sep
    root_n = root.replace("\\", "/").rstrip("/")
    updates = []
    for r in rows:
        path_n = r["path"].replace("\\", "/")
        if root_n not in path_n:                     # добавлено через бота — пути в архиве нет
            continue
        rel = path_n.split(root_n, 1)[1].lstrip("/")
        parts = rel.split("/")[:-1]                  # без имени файла
        wt = map_worktype(pick_worktype(parts))
        updates.append((wt, r["id"]))

    con.execute("CREATE INDEX IF NOT EXISTS idx_items_file ON items(file_id)")
    con.executemany("UPDATE files SET worktype=? WHERE id=?", updates)
    con.execute("""UPDATE items SET worktype =
                   (SELECT f.worktype FROM files f WHERE f.id = items.file_id)
                   WHERE file_id IN (SELECT id FROM files WHERE worktype IS NOT NULL)""")
    con.commit()

    after = Counter(r[0] for r in con.execute(
        "SELECT worktype FROM items WHERE worktype IS NOT NULL AND worktype != ''"))
    con.close()
    print(f"файлов обновлено: {len(updates)}")
    print(f"уникальных видов работ: {len(before)} → {len(after)}")
    print("\nтоп-25 после нормализации:")
    for w, n in after.most_common(25):
        print(f"  {n:>8}  {w}")
    return len(before), len(after)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", default="tender_v3.db")
    ap.add_argument("--root", default=DEFAULT_ROOT)
    a = ap.parse_args()
    apply(a.db, a.root)
