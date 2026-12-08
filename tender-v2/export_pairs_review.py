# -*- coding: utf-8 -*-
"""
«Ловушки» на ручную проверку: 200 пар похожих по написанию наименований из базы — что решили правила бота
и ИИ-судья, колонка «Ваш ответ». python -X utf8 export_pairs_review.py pairs_labeled.json [out.xlsx]
"""
import json
import os
import random
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from matcher2 import features, guards, soft_flags


def main(src, out, n=200, seed=3):
    pairs = [p for p in json.load(open(src, encoding="utf-8")) if p.get("label") is not None]
    rnd = random.Random(seed)
    same = [p for p in pairs if p["label"]]
    diff = [p for p in pairs if not p["label"]]
    rnd.shuffle(same)
    rnd.shuffle(diff)
    pick = diff[:n // 2] + same[:n - min(len(diff), n // 2)]
    rnd.shuffle(pick)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Пары на проверку"
    ws.append(["Похожие по написанию позиции из согласованных КП. Вопрос: это ОДНА И ТА ЖЕ позиция для расценки "
               "(цену одной можно применить к другой)? Ответьте «да»/«нет» в жёлтой колонке."])
    ws["A1"].font = Font(bold=True)
    cols = ["№", "Позиция A", "Ед. A", "Позиция B", "Ед. B", "Правила бота", "ИИ-судья", "Ваш ответ", "Комментарий"]
    ws.append(cols)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF5")
        c.alignment = Alignment(wrap_text=True)
    for col, w in zip("ABCDEFGHI", [5, 60, 7, 60, 7, 30, 12, 10, 30]):
        ws.column_dimensions[col].width = w
    dv = DataValidation(type="list", formula1='"да,нет"', allow_blank=True)
    ws.add_data_validation(dv)
    yellow = PatternFill("solid", fgColor="FFF8E1")
    for k, p in enumerate(pick, 1):
        fa, fb = features(p["a"], p["ua"]), features(p["b"], p["ub"])
        g, s = guards(fa, fb), soft_flags(fa, fb)
        rule = ("разные: " + "; ".join(g)) if g else (("на усмотрение ИИ: " + "; ".join(s)) if s else "можно считать одной")
        ws.append([k, p["a"], p["ua"], p["b"], p["ub"], rule, "одна" if p["label"] else "разные", None, None])
        r = ws.max_row
        ws.cell(r, 8).fill = yellow
        ws.cell(r, 9).fill = yellow
        dv.add(ws.cell(r, 8))
        for c in ws[r]:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "B3"
    wb.save(out)
    return len(pick)


if __name__ == "__main__":
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                                             "Похожие позиции — проверка 200 пар.xlsx")
    print(main(sys.argv[1], out), "пар →", out)
