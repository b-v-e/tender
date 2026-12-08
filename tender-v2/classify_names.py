# -*- coding: utf-8 -*-
"""
Классификация позиций по справочнику v2 (раздел → вид работ + тип) силами DeepSeek.
Запускается на сервере (там ключ):  python classify_names.py tasks.jsonl vidy.json out.json [--limit N]

tasks.jsonl — по строке на пару (name_key, подсказка раздела):
  {"k": name_key, "h": раздел по папке (или имя совмещённой папки), "n": наименование, "u": ед.изм, "s": раздел внутри КП}
out.json — {"name_key|h": [раздел, вид, тип, conf]}; повторный запуск дописывает только недостающее.
"""
import argparse
import concurrent.futures as cf
import json
import os
import threading
import time

from rapidfuzz import fuzz, process

import llm2

BATCH = 50
WORKERS = 8

SYSTEM_TMPL = """Ты — тендерный специалист генподрядчика (жилые комплексы, школы, детсады в Санкт-Петербурге).
Раскладываешь позиции коммерческих предложений по справочнику: РАЗДЕЛ → ВИД РАБОТ, и указываешь ТИП позиции.

СПРАВОЧНИК (раздел: виды работ через «;», в квадратных скобках — ключевые слова вида, в ответ их не пиши):
{taxonomy}

ТИПЫ ПОЗИЦИИ:
{tipy}

ПРАВИЛА:
1. Раздел почти всегда совпадает с подсказкой «папка» (так тендерный отдел разложил КП). Меняй раздел, только если
   позиция явно относится к другому разделу (например, в совмещённом КП «ВК и ОВ» радиатор → Отопление,
   а унитаз → ВК; в КП АОВ трубы, фитинги, воздуховоды и радиаторы → Отопление / Вентиляция; в КП слаботочных
   сетей извещатели, оповещатели и приборы пожарной сигнализации / СОУЭ → АППЗ; снос деревьев в КП
   благоустройства → Расчистка территории). Если папка не из справочника — выбери раздел по смыслу позиции.
2. Вид работ — СТРОГО из списка выбранного раздела, дословно. Если ничего не подходит — «Прочее (…)» этого раздела.
3. Вид определяется предметом позиции, а не тем, работа это или материал: «Воздуховод 500х300» и
   «Монтаж воздуховодов» — оба вид «Воздуховоды». Исключение — кровля: вид «Работы по примыканиям (м.п.)» только
   для РАБОТ по устройству примыканий к парапетам, стенам, шахтам, стоякам с ед. изм. м.п. (любой слой: праймер,
   пароизоляция, утепление, ЦСП, гидроизоляция, фартук, галтель, бортик). Материалы для примыканий (рулоны,
   праймер, утеплитель, листы, уголок) и работы в м2, м3, шт — по слою или материалу: «Гидроизоляционный ковёр»,
   «Праймирование основания», «Теплоизоляция кровли», «Обшивки и подконструкции», «Слои усиления, жгуты и герметики».
4. Тип: «работа» — если наименование начинается с действия или описывает выполнение работ (монтаж, устройство,
   прокладка, укладка, окраска, демонтаж, испытания, ПНР, «комплекс работ», «с материалом»); «материал» — товар без
   действия; «оборудование» — приборы, аппараты, установки, щиты, светильники, насосы, вентиляторы; «прочее» —
   транспорт, доставка, механизмы и аренда техники, проектирование, документация, согласования, накладные расходы.
5. Поле e — первые 3 слова наименования ДОСЛОВНО (для сверки), id не меняй и не пропускай.
Ответ — только JSON: {{"r":[{{"i":<id>,"e":"<первые 3 слова>","rz":"<раздел>","v":"<вид>","t":"<тип>"}}]}}"""


def load_tax(path):
    d = json.load(open(path, encoding="utf-8"))
    tax = {r["name"]: [v["name"] for v in r["vidy"]] for r in d["razdely"]}
    lines = [f"- {r['name']}: " + "; ".join(v["name"] + (f" [{v['hint']}]" if v.get("hint") else "")
                                            for v in r["vidy"]) for r in d["razdely"]]
    tipy = "\n".join(f"- {k}: {v}" for k, v in d["tipy"].items())
    return tax, SYSTEM_TMPL.format(taxonomy="\n".join(lines), tipy=tipy)


def first_words(s, n=3):
    return " ".join(s.split()[:n]).lower()


class Classifier:
    def __init__(self, tax, system):
        self.tax = tax
        self.system = system
        self.razdely = list(tax)
        self.lock = threading.Lock()
        self.bad = 0

    def fix_razdel(self, rz):
        if rz in self.tax:
            return rz
        m = process.extractOne(rz or "", self.razdely, scorer=fuzz.ratio)
        return m[0] if m and m[1] >= 80 else None

    def fix_vid(self, rz, v):
        vids = self.tax[rz]
        v = (v or "").split(" [")[0].strip()      # модель иногда повторяет ключевые слова вида
        if v in vids:
            return v
        m = process.extractOne(v or "", vids, scorer=fuzz.token_set_ratio)
        return m[0] if m and m[1] >= 85 else next(x for x in vids if x.startswith("Прочее"))

    def run_batch(self, batch):
        lines = []
        for i, t in enumerate(batch):
            sec = f" | раздел в КП: {t['s'][:60]}" if t.get("s") else ""
            lines.append(f"{i} | папка: {t['h'] or '—'}{sec} | {t['n'][:220]} [{t.get('u') or ''}]")
        msg = [{"role": "system", "content": self.system},
               {"role": "user", "content": "Позиции:\n" + "\n".join(lines)}]
        res, raw = llm2.chat(msg, model="deepseek-chat", json_mode=True, temperature=0, max_tokens=6000)
        out = {}
        if not res or not isinstance(res.get("r"), list):
            return out, len(batch)
        bad = 0
        for r in res["r"]:
            try:
                i = int(r.get("i"))
                t = batch[i]
            except Exception:
                bad += 1
                continue
            # сдвиг строк — ответ не про эту позицию; при обрывке вместо наименования («1,0м», «Поз. 5»)
            # модель честно повторяет начало раздела КП — это тоже совпадение
            e = first_words(str(r.get("e", "")))
            if max(fuzz.partial_ratio(e, first_words(t["n"], 6)),
                   fuzz.partial_ratio(e, first_words(t.get("s") or "", 6)) if t.get("s") else 0) < 60:
                bad += 1
                continue
            rz = self.fix_razdel(str(r.get("rz", "")))
            if rz is None:
                bad += 1
                continue
            v = self.fix_vid(rz, str(r.get("v", "")))
            tp = str(r.get("t", "")).strip().lower()
            if tp not in ("работа", "материал", "оборудование", "прочее"):
                tp = "работа" if tp.startswith("раб") else "материал" if tp.startswith("мат") else "прочее"
            out[f"{t['k']}|{t['h']}"] = [rz, v, tp, 90]
        return out, bad + (len(batch) - len(res["r"]))

    def classify(self, batch, depth=0):
        out, bad = self.run_batch(batch)
        if bad > max(2, len(batch) // 6) and len(batch) > 6 and depth < 3:
            # много промахов — делим пополам и переспрашиваем недостающее
            rest = [t for t in batch if f"{t['k']}|{t['h']}" not in out]
            h = len(rest) // 2
            for part in (rest[:h], rest[h:]):
                if part:
                    out.update(self.classify(part, depth + 1))
        return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("tasks")
    ap.add_argument("vidy")
    ap.add_argument("out")
    ap.add_argument("--limit", type=int, default=0)
    a = ap.parse_args()
    tax, system = load_tax(a.vidy)
    done = {}
    if os.path.exists(a.out):
        done = json.load(open(a.out, encoding="utf-8"))
    tasks = [json.loads(line) for line in open(a.tasks, encoding="utf-8")]
    tasks = [t for t in tasks if f"{t['k']}|{t['h']}" not in done]
    if a.limit:
        tasks = tasks[:a.limit]
    # группируем по подсказке раздела — промпт однороднее, модель точнее
    tasks.sort(key=lambda t: (t["h"] or "", t["k"]))
    batches = [tasks[i:i + BATCH] for i in range(0, len(tasks), BATCH)]
    print(f"к классификации: {len(tasks)} позиций, {len(batches)} батчей", flush=True)
    clf = Classifier(tax, system)
    t0 = time.time()
    n = 0
    with cf.ThreadPoolExecutor(max_workers=WORKERS) as ex:
        futs = [ex.submit(clf.classify, b) for b in batches]
        for k, fu in enumerate(cf.as_completed(futs), 1):
            try:
                done.update(fu.result())
            except Exception as e:
                print("batch error", e, flush=True)
            n += 1
            if n % 20 == 0 or n == len(batches):
                json.dump(done, open(a.out, "w", encoding="utf-8"), ensure_ascii=False)
                print(f"  {n}/{len(batches)} батчей, классифицировано {len(done)}, {time.time() - t0:.0f} с, "
                      f"usage {llm2.USAGE}", flush=True)
    json.dump(done, open(a.out, "w", encoding="utf-8"), ensure_ascii=False)
    print("готово:", len(done), llm2.USAGE, flush=True)


if __name__ == "__main__":
    main()
