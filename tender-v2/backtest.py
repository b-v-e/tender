# -*- coding: utf-8 -*-
"""
Бэктесты сопоставления: новая логика (v2: запреты + ИИ-арбитр) против старой (v1: token_set_ratio ≥97 →
«аналог», ≥78 → «близкий», остальное — ИИ-арбитр старого промпта) на ОДНОЙ и той же согласованной базе.

  A. «Слепой прогон»: позиции свежих согласованных КП ищутся в базе на дату раньше КП, без КП той же линии
     (версии/корректировки) — проверяется именно перенос расценок между КП. Истина: цена в самом КП
     + судья-ИИ «та же ли это позиция» по выборке.
  B. «Поданное → согласованное» (tests_b.json): позиции поданных КП, у которых есть более поздняя согласованная
     версия; сравниваем, что предложил бы бот, с тем, что отдел реально согласовал.
  C. «Ловушки» (pairs_labeled.json): пары похожих наименований с разметкой «одно и то же / разное».

Запуск на сервере:  python backtest.py A --db tender2.db --files 40 --per 40
                    python backtest.py C --db tender2.db
"""
import argparse
import datetime as dt
import json
import math
import random
import sqlite3
import statistics
import sys
import time

from rapidfuzz import fuzz

import llm2
from etl import norm_key, norm_unit
from matcher2 import Matcher2, features, guards, similarity

JUDGE_PROMPT = """Ты — главный сметчик. Для каждой пары реши: это ОДНА И ТА ЖЕ позиция для целей расценки
(взаимозаменяемы, цена одной применима к другой) или нет. Разные: действие (монтаж/демонтаж), типоразмер
(диаметр, сечение, размеры, толщина), класс/марка, материал, состав работ, единица измерения. Одинаковые: синонимы,
перестановка слов, сокращения, опечатки, лишние уточнения, не влияющие на цену; МЕСТО выполнения (этажи, секции,
корпуса, балконы/террасы, оси) и толщина слоя у материала в м3 на цену за единицу не влияют.
Ответ — только JSON: {"r":[{"i":<номер>,"same":true|false,"why":"до 10 слов"}]}"""


# ------------------------------------------------------------------ v1 (как работал бот до 10.2026)

def v1_match(m, items, asof, exclude, use_llm=True):
    """Эмуляция старой логики на новой базе: кандидаты те же, решение — token_set_ratio + старый ИИ-промпт."""
    import matcher as old
    res = []
    pend = []
    for n, it in enumerate(items):
        f, cands = m.candidates(it["name"], it.get("unit"), asof=asof, exclude_files=exclude, k=60)
        key = norm_key(it["name"])
        sc = []
        for c in cands:
            s = fuzz.token_set_ratio(key, c["name_key"])
            if it.get("unit") and c["unit"]:
                s += 4 if norm_unit(it["unit"]) == c["unit"] else -12
            if c["name_key"] == key:
                s = max(s, 100)
            sc.append((s, c))
        sc.sort(key=lambda x: -x[0])
        cands = [c for s, c in sc][:30]
        top = sc[0][0] if sc else 0
        r = {"status": "none", "chosen": None, "cands": cands}
        if top >= 97:
            r.update(status="exact", chosen=cands[0])
        elif top >= 78:
            r.update(status="close", chosen=cands[0])
            pend.append(n)
        elif cands:
            pend.append(n)
        res.append(r)
    if use_llm and pend:
        cfg = old.llm_config()
        bs = cfg.get("batch_size", 15)
        for s in range(0, len(pend), bs):
            part = pend[s:s + bs]
            tasks = [{"id": qi, "позиция": f"{items[n]['name']} [{items[n].get('unit') or ''}]",
                      "кандидаты": [f"{ci}: {c['name']} [{c['unit'] or ''}]" for ci, c in enumerate(res[n]["cands"][:8])]}
                     for qi, n in enumerate(part)]
            out = old.Matcher._llm_call(cfg, tasks) or {}
            for qi, n in enumerate(part):
                v = out.get(qi)
                if not v:
                    continue
                best, close = v[0], v[1]
                cands = res[n]["cands"][:8]
                if best is not None and 0 <= best < len(cands):
                    res[n].update(status="close" if close else "exact", chosen=cands[best])
                elif best == -1 and res[n]["status"] == "close":
                    res[n].update(status="none", chosen=None)
    for n, r in enumerate(res):
        if r["chosen"]:
            rows = m.history([(r["chosen"]["name_key"], r["chosen"]["unit"])], asof=asof, exclude_files=exclude)
            r["agg"] = m.aggregate(rows, today=dt.date.fromisoformat(asof) if asof else None) if rows else None
            if r.get("agg"):          # старая логика ставила ПОСЛЕДНЮЮ согласованную
                r["agg"]["ref"] = r["agg"]["last"]
        else:
            r["agg"] = None
    return res


# ------------------------------------------------------------------ судья

def judge_pairs(pairs, model="deepseek-chat", bs=20):
    """pairs: [(a_name, a_unit, b_name, b_unit)] → [True/False/None]"""
    out = [None] * len(pairs)
    for s in range(0, len(pairs), bs):
        part = pairs[s:s + bs]
        lines = [f"{i}. A: {a} [{ua or ''}]  ||  B: {b} [{ub or ''}]" for i, (a, ua, b, ub) in enumerate(part)]
        msg = [{"role": "system", "content": JUDGE_PROMPT}, {"role": "user", "content": "\n".join(lines)}]
        if model == "deepseek-reasoner":
            res, raw = llm2.chat(msg, model=model, json_mode=False, max_tokens=12000, timeout=500)
        else:
            res, raw = llm2.chat(msg, model=model, json_mode=True, temperature=0, max_tokens=4000)
        for r in (res or {}).get("r", []):
            try:
                out[s + int(r["i"])] = bool(r["same"])
            except Exception:
                pass
    return out


# ------------------------------------------------------------------ A: слепой прогон

def pick_files(con, since, n_files, seed):
    rows = con.execute("""SELECT id, fname, razdel, kp_date, lineage, object, n_items FROM files
                          WHERE kp_date >= ? AND n_items >= 5""", (since,)).fetchall()
    random.Random(seed).shuffle(rows)
    picked, per_razdel = [], {}
    for r in rows:   # не больше 3 КП на раздел — чтобы не мерить только вентиляцию
        k = r[2] or "?"
        if per_razdel.get(k, 0) >= 3:
            continue
        per_razdel[k] = per_razdel.get(k, 0) + 1
        picked.append(r)
        if len(picked) == n_files:
            break
    return picked


def lineage_ids(con, lineage, obj):
    return [i for (i,) in con.execute("SELECT id FROM files WHERE lineage = ? AND object IS ?", (lineage, obj))]


def summarize(name, recs):
    n = len(recs)
    ex = [r for r in recs if r["status"] == "exact"]
    cl = [r for r in recs if r["status"] == "close"]
    priced = [r for r in ex if r.get("ref_price")]
    ratios = [r["ref_price"] / r["actual"] for r in priced if r["actual"]]
    within20 = sum(1 for x in ratios if 0.8 <= x <= 1.25)
    far = sum(1 for x in ratios if x < 0.5 or x > 2)
    jud = [r for r in ex if r.get("judge") is not None]
    wrong = sum(1 for r in jud if r["judge"] is False)
    out = {
        "variant": name, "positions": n,
        "exact": len(ex), "close": len(cl), "none": n - len(ex) - len(cl),
        "exact_share": round(len(ex) / n, 3) if n else 0,
        "price_within_20pct": round(within20 / len(ratios), 3) if ratios else None,
        "price_off_x2": round(far / len(ratios), 3) if ratios else None,
        "median_abs_log_ratio": round(statistics.median(abs(math.log(x)) for x in ratios), 3) if ratios else None,
        "judged": len(jud), "judged_wrong": wrong,
        "wrong_share": round(wrong / len(jud), 3) if jud else None,
    }
    return out


def cmd_a(a):
    m = Matcher2(a.db)
    con = m.con
    files = pick_files(con, a.since, a.files, a.seed)
    print(f"A: {len(files)} КП с {a.since}", flush=True)
    recs = {"v1": [], "v2": []}
    t0 = time.time()
    for fi, (fid, fname, razdel, kp_date, lineage, obj, n_items) in enumerate(files):
        items = [dict(r) for r in con.execute("SELECT name, unit, price FROM items WHERE file_id=? ORDER BY row",
                                              (fid,))]
        seen, uniq = set(), []
        for it in items:
            k = (norm_key(it["name"]), it["unit"])
            if k not in seen:
                seen.add(k)
                uniq.append(it)
        random.Random(a.seed + fid).shuffle(uniq)
        uniq = uniq[:a.per]
        excl = lineage_ids(con, lineage, obj)
        today = dt.date.fromisoformat(kp_date)
        r2 = m.match_many(uniq, use_llm=True, asof=kp_date, exclude_files=excl, today=today)
        r1 = v1_match(m, uniq, asof=kp_date, exclude=excl, use_llm=True)
        for name, res in (("v2", r2), ("v1", r1)):
            for it, r in zip(uniq, res):
                agg = r.get("agg")
                recs[name].append({
                    "file": fname, "razdel": razdel, "name": it["name"], "unit": it["unit"], "actual": it["price"],
                    "status": r["status"], "match": r["chosen"]["name"] if r.get("chosen") else None,
                    "match_unit": r["chosen"]["unit"] if r.get("chosen") else None,
                    "ref_price": agg["ref"]["price"] if agg else None,
                    "last_price": agg["last"]["price"] if agg else None,
                    "veto": r["chosen"]["veto"] if r.get("chosen") else None})
        print(f"  [{fi + 1}/{len(files)}] {fname[:70]} — {len(uniq)} поз., {time.time() - t0:.0f} с, "
              f"LLM {llm2.USAGE['calls']} вызовов", flush=True)
    # судья: все «аналоги» обеих версий (уникальные пары)
    pairs = {}
    for name in recs:
        for r in recs[name]:
            if r["status"] == "exact" and r["match"] and norm_key(r["name"]) != norm_key(r["match"]):
                pairs[(r["name"], r["unit"], r["match"], r["match_unit"])] = None
    keys = list(pairs)
    random.Random(a.seed).shuffle(keys)
    keys = keys[:a.judge_max]
    verdicts = judge_pairs(keys, model=a.judge_model)
    pairs.update(dict(zip(keys, verdicts)))
    for name in recs:
        for r in recs[name]:
            if r["status"] == "exact":
                if r["match"] and norm_key(r["name"]) == norm_key(r["match"]):
                    r["judge"] = True     # дословное совпадение
                else:
                    r["judge"] = pairs.get((r["name"], r["unit"], r["match"], r["match_unit"]))
    summary = [summarize(k, v) for k, v in recs.items()]
    json.dump({"summary": summary, "recs": recs, "files": [f[1] for f in files]},
              open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    for s in summary:
        print(json.dumps(s, ensure_ascii=False))
    print("usage", llm2.USAGE)


# ------------------------------------------------------------------ B: поданное → согласованное

def cmd_b(a):
    m = Matcher2(a.db)
    tests = json.load(open(a.tests, encoding="utf-8"))
    random.Random(a.seed).shuffle(tests)
    tests = tests[:a.files]
    out = {"v1": [], "v2": []}
    t0 = time.time()
    for ti, t in enumerate(tests):
        items = t["items"][:a.per]
        excl = lineage_ids(m.con, t["lineage"], t["object"])
        q = [{"name": x["name"], "unit": x["unit"]} for x in items]
        today = dt.date.fromisoformat(t["submitted_date"])
        r2 = m.match_many(q, use_llm=True, asof=t["submitted_date"], exclude_files=excl, today=today)
        r1 = v1_match(m, q, asof=t["submitted_date"], exclude=excl, use_llm=True)
        for name, res in (("v2", r2), ("v1", r1)):
            for x, r in zip(items, res):
                agg = r.get("agg")
                ok = agg and r["status"] == "exact" and (name == "v1" or agg["status"] == "ok")
                ref = agg["ref"]["price"] if ok else None
                out[name].append({"kp": t["fname"], "name": x["name"], "submitted": x["submitted"],
                                  "approved": x["approved"], "status": r["status"], "bot_ref": ref,
                                  "match": r["chosen"]["name"] if r.get("chosen") else None})
        print(f"  [{ti + 1}/{len(tests)}] {t['fname'][:70]} {time.time() - t0:.0f} с", flush=True)
    summary = []
    for name, rr in out.items():
        cut = [o for o in rr if o["approved"] < o["submitted"] * 0.98]          # отдел снизил цену
        priced = [o for o in rr if o["bot_ref"]]
        flagged = [o for o in cut if o["bot_ref"] and o["bot_ref"] < o["submitted"] * 0.98]
        # бот срезал бы ниже итоговой согласованной более чем на 20% — риск неверного аналога/занижения
        too_low = [o for o in priced if o["bot_ref"] < o["approved"] * 0.8]
        # бот срезал бы, а отдел оставил цену подрядчика
        false_cut = [o for o in priced if o["bot_ref"] < o["submitted"] * 0.98 and o["approved"] >= o["submitted"] * 0.98]
        near = [o for o in priced if abs(o["bot_ref"] / o["approved"] - 1) <= 0.1]
        summary.append({"variant": name, "positions": len(rr), "dept_cut": len(cut), "bot_priced": len(priced),
                        "bot_flagged_of_dept_cut": len(flagged),
                        "share_flagged": round(len(flagged) / len(cut), 3) if cut else None,
                        "bot_within_10pct_of_final": round(len(near) / len(priced), 3) if priced else None,
                        "bot_cut_where_dept_kept": len(false_cut),
                        "bot_below_final_by_20pct": len(too_low)})
    json.dump({"summary": summary, "recs": out}, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    for s_ in summary:
        print(json.dumps(s_, ensure_ascii=False))
    print("usage", llm2.USAGE)


# ------------------------------------------------------------------ C: ловушки

def cmd_mine(a):
    """Набор пар «похожих по написанию» наименований из базы для разметки."""
    m = Matcher2(a.db)
    names = [dict(r) for r in m.con.execute(
        "SELECT name, unit, name_key FROM items GROUP BY name_key, unit ORDER BY random() LIMIT ?", (a.sample,))]
    pairs, seen = [], set()
    for ni, it in enumerate(names):
        if ni % 250 == 0:
            print(f"  {ni}/{len(names)} наименований, пар {len(pairs)}", flush=True)
        f, cands = m.candidates(it["name"], it["unit"], k=15)
        for c in cands:
            if c["name_key"] == it["name_key"]:
                continue
            key = tuple(sorted((it["name_key"], c["name_key"])))
            if key in seen:
                continue
            g = features(c["name"], c["unit"])
            sim = similarity(f, g)
            tsr = fuzz.token_set_ratio(it["name_key"], c["name_key"])
            if tsr >= 85 or sim >= 75:     # «похожие по написанию»
                seen.add(key)
                pairs.append({"a": it["name"], "ua": it["unit"], "b": c["name"], "ub": c["unit"],
                              "sim": sim, "tsr": tsr, "veto": guards(f, g)})
                break
    print("пар:", len(pairs))
    # разметка: chat + reasoner для расхождений
    keys = [(p["a"], p["ua"], p["b"], p["ub"]) for p in pairs]
    v_chat = judge_pairs(keys, model="deepseek-chat")
    for p, v in zip(pairs, v_chat):
        p["label_chat"] = v
    hard = [i for i, p in enumerate(pairs) if p["label_chat"] is None or (p["label_chat"] and p["veto"])
            or (p["label_chat"] is False and not p["veto"] and p["tsr"] >= 97)]
    if not a.reasoner:
        hard = [i for i in hard if pairs[i]["label_chat"] is None]   # экономим: рассуждающая — только где chat промолчал
    v_r = judge_pairs([keys[i] for i in hard], model="deepseek-reasoner", bs=10) if hard else []
    for i, v in zip(hard, v_r):
        pairs[i]["label_reasoner"] = v
    for p in pairs:
        p["label"] = p.get("label_reasoner") if p.get("label_reasoner") is not None else p["label_chat"]
    json.dump(pairs, open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("размечено:", sum(1 for p in pairs if p["label"] is not None), "usage", llm2.USAGE)


def cmd_c(a):
    """Оценка правил на ловушках: v1 (token_set_ratio ≥97 → аналог) и v2 (запреты + авто-порог)."""
    pairs = [p for p in json.load(open(a.tests, encoding="utf-8")) if p.get("label") is not None]
    m = Matcher2(a.db)
    stats = {"v1": {"tp": 0, "fp": 0, "fn": 0, "tn": 0}, "v2_rules": {"tp": 0, "fp": 0, "fn": 0, "tn": 0}}
    errors = []
    for p in pairs:
        fa, fb = features(p["a"], p["ua"]), features(p["b"], p["ub"])
        v1 = (fuzz.token_set_ratio(norm_key(p["a"]), norm_key(p["b"])) +
              (4 if (p["ua"] and p["ub"] and norm_unit(p["ua"]) == p["ub"]) else (-12 if p["ua"] and p["ub"] else 0))) >= 97
        v2_veto = bool(guards(fa, fb))
        for k, pred in (("v1", v1), ("v2_rules", not v2_veto)):
            # для v2 «не запрещено» ≠ «аналог»: важна доля ложных разрешений на разных парах
            s = stats[k]
            if p["label"] and pred:
                s["tp"] += 1
            elif p["label"] and not pred:
                s["fn"] += 1
            elif not p["label"] and pred:
                s["fp"] += 1
            else:
                s["tn"] += 1
        if p["label"] and v2_veto:
            errors.append({"type": "запрет на одинаковых", **p, "veto2": guards(fa, fb)})
    for k, s in stats.items():
        diff = s["fp"] + s["tn"]
        same = s["tp"] + s["fn"]
        s["false_accept_on_different"] = round(s["fp"] / diff, 3) if diff else None
        s["accept_on_same"] = round(s["tp"] / same, 3) if same else None
    print(json.dumps(stats, ensure_ascii=False, indent=1))
    json.dump({"stats": stats, "veto_on_same": errors}, open(a.out, "w", encoding="utf-8"), ensure_ascii=False,
              indent=1)


def cmd_c2(a):
    """Ловушки целиком: запреты → авто-порог → ИИ-арбитр (как в боте). «Одна позиция» = итоговый статус exact."""
    pairs = [p for p in json.load(open(a.tests, encoding="utf-8")) if p.get("label") is not None]
    m = Matcher2(a.db)
    cfg = m.cfg
    dec = [None] * len(pairs)
    ask = []
    for i, p in enumerate(pairs):
        fa, fb = features(p["a"], p["ua"]), features(p["b"], p["ub"])
        same_key = norm_key(p["a"]) == norm_key(p["b"])
        veto = guards(fa, fb)
        from matcher2 import soft_flags
        soft = soft_flags(fa, fb) if not same_key else []
        sim = 100.0 if same_key else similarity(fa, fb)
        if veto:
            dec[i] = False
        elif soft:
            dec[i] = False                      # «общее vs конкретное» — максимум «близкий»
        elif sim >= cfg["auto_exact_sim"]:
            dec[i] = True
        else:
            ask.append(i)
    tasks = [(pairs[i]["a"], pairs[i]["ua"], [{"name": pairs[i]["b"], "unit": pairs[i]["ub"], "veto": [],
                                              "soft": [], "name_key": norm_key(pairs[i]["b"]), "sim": 0}])
             for i in ask]
    verdicts = m.llm_arbiter(tasks) if tasks else []
    for i, v in zip(ask, verdicts):
        ok = bool(v) and str(v.get("verdict", "")).lower() == "exact" and str(v.get("best", -1)) in ("0", 0)
        diff = str((v or {}).get("diff") or "").strip(" .-—").lower()
        if ok and diff and diff not in ("нет", "отличий нет", "без отличий", "none", "-"):
            ok = False
        dec[i] = ok
    st = {"tp": 0, "fp": 0, "fn": 0, "tn": 0}
    v1 = {"tp": 0, "fp": 0, "fn": 0, "tn": 0}
    for p, d in zip(pairs, dec):
        k = ("tp" if d else "fn") if p["label"] else ("fp" if d else "tn")
        st[k] += 1
        u_ok = p["ua"] and p["ub"] and norm_unit(p["ua"]) == p["ub"]
        d1 = (fuzz.token_set_ratio(norm_key(p["a"]), norm_key(p["b"])) +
              (4 if u_ok else (-12 if p["ua"] and p["ub"] else 0))) >= 97
        k1 = ("tp" if d1 else "fn") if p["label"] else ("fp" if d1 else "tn")
        v1[k1] += 1
    out = {}
    for name, x in (("v1_порог97", v1), ("v2_полный", st)):
        diff_n, same_n = x["fp"] + x["tn"], x["tp"] + x["fn"]
        out[name] = {**x, "ложно_одна_среди_разных": round(x["fp"] / diff_n, 3) if diff_n else None,
                     "узнал_одинаковые": round(x["tp"] / same_n, 3) if same_n else None}
    print(json.dumps(out, ensure_ascii=False, indent=1))
    json.dump({"stats": out, "decisions": [{**p, "v2": d} for p, d in zip(pairs, dec)]},
              open(a.out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("usage", llm2.USAGE)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=["A", "B", "mine", "C", "C2"])
    ap.add_argument("--db", default="tender2.db")
    ap.add_argument("--since", default="2026-04-01")
    ap.add_argument("--files", type=int, default=40)
    ap.add_argument("--per", type=int, default=40)
    ap.add_argument("--seed", type=int, default=11)
    ap.add_argument("--judge-model", default="deepseek-chat")
    ap.add_argument("--judge-max", type=int, default=900)
    ap.add_argument("--sample", type=int, default=2500)
    ap.add_argument("--tests", default="tests_b.json")
    ap.add_argument("--out", default="bt_out.json")
    ap.add_argument("--reasoner", action="store_true", help="перепроверять спорные пары рассуждающей моделью")
    a = ap.parse_args()
    {"A": cmd_a, "B": cmd_b, "mine": cmd_mine, "C": cmd_c, "C2": cmd_c2}[a.cmd](a)
