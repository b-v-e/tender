# -*- coding: utf-8 -*-
"""Задания на классификацию: уникальные пары (name_key, раздел по папке) из действующих согласованных КП.
python -X utf8 make_class_tasks.py → data/class_tasks.jsonl"""
import collections
import json
import os
import sqlite3

import build2
import etl2


def main():
    lookup, combined = build2.razdel_lookup()
    con = sqlite3.connect(etl2.MASTER)
    rows = con.execute(f"""SELECT f.razdel_folder, f.subpath, f.fname, i.sheet, i.name_key, i.name, i.unit, i.section
                           FROM items i JOIN files f ON f.id = i.file_id
                           WHERE f.status='approved' AND f.kp_date >= '{etl2.MIN_DATE}' AND i.calc=0""")
    groups = collections.defaultdict(lambda: {"names": collections.Counter(), "units": collections.Counter(),
                                              "sections": collections.Counter(), "n": 0})
    for rfold, sub, fname, sheet, key, name, unit, section in rows:
        ctx = build2.item_context(sub, fname, sheet, section, name)
        hint = build2.class_hint(build2.folder_razdel(rfold, lookup, combined), rfold, ctx)
        g = groups[(key, hint)]
        g["names"][name] += 1
        if unit:
            g["units"][unit] += 1
        if section:
            g["sections"][section] += 1
        g["n"] += 1
    out = os.path.join(etl2.DATA, "class_tasks.jsonl")
    with open(out, "w", encoding="utf-8") as f:
        for (key, hint), g in groups.items():
            f.write(json.dumps({"k": key, "h": hint, "n": g["names"].most_common(1)[0][0],
                                "u": g["units"].most_common(1)[0][0] if g["units"] else "",
                                "s": g["sections"].most_common(1)[0][0] if g["sections"] else "",
                                "c": g["n"]}, ensure_ascii=False) + "\n")
    hints = collections.Counter(h for (_, h) in groups)
    print(f"пар (name_key, раздел): {len(groups)}; уникальных name_key: {len({k for k, _ in groups})}")
    print("подсказки вне справочника (топ):",
          [(h, n) for h, n in hints.most_common() if h not in {r for r in lookup.values()}][:25])


if __name__ == "__main__":
    main()
