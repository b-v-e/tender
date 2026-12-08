# -*- coding: utf-8 -*-
"""Черновик видов работ (уровень 2 справочника v2) по выборкам позиций каждого раздела.
Запускается на сервере (там ключ DeepSeek): python draft_vidy.py razdel_samples.json vidy_draft.json"""
import concurrent.futures as cf
import json
import sys

import llm2

SYSTEM = ("Ты — ведущий сметчик и тендерный специалист генподрядчика (жилые комплексы, школы, детсады; "
          "Санкт-Петербург). Составляешь справочник видов работ для каталога согласованных расценок.")

PROMPT = """Раздел: «{name}» ({full}).
Ниже наименования позиций из согласованных коммерческих предложений этого раздела: частые (×N — в скольких КП
встречалась) и случайные. Позиции бывают работами, материалами и оборудованием.

Составь ВИДЫ РАБОТ второго уровня для этого раздела — так, как их понимает тендерный специалист:
по технологии / конструктиву / подсистеме (НЕ по бренду, НЕ по корпусу/этапу, НЕ по типу «работа или материал»:
воздуховоды как материал и монтаж воздуховодов — один вид «Воздуховоды»).
Требования:
- 4–14 видов, взаимоисключающих; каждая позиция раздела должна однозначно попадать ровно в один вид;
- не дробить мелко (вид должен покрывать заметную долю позиций) и не укрупнять до раздела;
- обязательно последний вид «Прочее ({name})» для редких позиций; транспорт, накладные, ПНР, исполнительная
  документация — отдельными видами, только если они реально встречаются в выборке;
- name — 1–5 слов по-русски, общепринятые сокращения можно (ГКЛ, ПВХ, ПНР, НВФ, КНС);
- includes — до 6 коротких ключевых слов (1–3 слова каждое); excludes — одна фраза до 80 символов: с чем легко спутать и куда это относится;
- share — оценка доли позиций выборки в процентах.
Ответ — ТОЛЬКО компактный JSON без пояснений: {{"vidy":[{{"name":"...","includes":["..."],"excludes":"...","share":10}}],"notes":"..."}}

ЧАСТЫЕ:
{top}

СЛУЧАЙНЫЕ:
{rnd}"""


MODEL = "deepseek-reasoner"


def draft(name, d):
    msg = [{"role": "system", "content": SYSTEM},
           {"role": "user", "content": PROMPT.format(name=name, full=d["full"],
                                                     top="\n".join(d["top"]) or "(нет данных)",
                                                     rnd="\n".join(d["random"]) or "(нет данных)")}]
    if MODEL == "deepseek-reasoner":
        res, raw = llm2.chat(msg, model=MODEL, json_mode=False, max_tokens=16000, timeout=600)
    else:
        res, raw = llm2.chat(msg, model=MODEL, json_mode=True, temperature=0.2, max_tokens=8000, timeout=300)
    return name, res, raw if res is None else None


def main(src, dst):
    data = json.load(open(src, encoding="utf-8"))
    out = {}
    try:   # повторный запуск: удачные черновики не переспрашиваем
        out = {k: v for k, v in json.load(open(dst, encoding="utf-8")).items() if "vidy" in v}
    except Exception:
        pass
    todo = {k: v for k, v in data.items() if k not in out}
    with cf.ThreadPoolExecutor(max_workers=8) as ex:
        for name, res, err in ex.map(lambda kv: draft(*kv), todo.items()):
            out[name] = res or {"error": err}
            print(name, "ok" if res else "FAIL", flush=True)
    json.dump(out, open(dst, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("usage", llm2.USAGE)


if __name__ == "__main__":
    if len(sys.argv) > 3:
        MODEL = sys.argv[3]
    main(sys.argv[1], sys.argv[2])
