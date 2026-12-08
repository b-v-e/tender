# -*- coding: utf-8 -*-
"""Поиск аналогов позиции в исторической базе tender.db."""
import json
import os
import re
import sqlite3
import statistics
import urllib.request

from rapidfuzz import fuzz

from etl import norm_key, norm_unit

DEEPSEEK_KEY = os.environ.get("DEEPSEEK_API_KEY", "")
DEEPSEEK_URL = os.environ.get("DEEPSEEK_URL", "https://api.deepseek.com/chat/completions")

LLM_CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "llm_config.json")

def llm_config():
    """Конфиг арбитра; перечитывается при каждом обращении (можно править на лету)."""
    try:
        with open(LLM_CONFIG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"model": "deepseek-chat", "temperature": 0.1, "max_tokens": 4000,
                "batch_size": 15, "timeout_sec": 120,
                "system_prompt": "Ты сметчик. Сопоставь позиции. JSON: {\"results\":[{\"id\":N,\"best\":M,\"close\":bool,\"conf\":N}]}",
                "user_template": "{tasks}"}

STOPWORDS = {"и", "в", "на", "с", "по", "для", "из", "под", "до", "от", "при", "или"}


def fts_query(name):
    toks = [t for t in norm_key(name).split() if len(t) > 2 and t not in STOPWORDS]
    toks = toks[:8]
    if not toks:
        return None
    return " OR ".join(f'"{t}"' for t in toks)


class Matcher:
    def __init__(self, db_path):
        self.con = sqlite3.connect(db_path, check_same_thread=False)
        self.con.row_factory = sqlite3.Row

    # ---------------------------------------------------------- кандидаты
    def candidates(self, name, unit=None, k=30):
        key = norm_key(name)
        rows = []
        # 1) точное совпадение нормализованного наименования
        q = "SELECT * FROM items WHERE name_key=?"
        rows += [dict(r) | {"how": "exact"} for r in self.con.execute(q, (key,))]
        # 2) полнотекстовый поиск
        fq = fts_query(name)
        if fq:
            try:
                q = """SELECT i.*, bm25(items_fts) AS rank FROM items_fts
                       JOIN items i ON i.id = items_fts.rowid
                       WHERE items_fts MATCH ? ORDER BY rank LIMIT 200"""
                rows += [dict(r) | {"how": "fts"} for r in self.con.execute(q, (fq,))]
            except sqlite3.OperationalError:
                pass
        # скоринг rapidfuzz по наименованию
        seen, out = set(), []
        for r in rows:
            if r["id"] in seen:
                continue
            seen.add(r["id"])
            score = fuzz.token_set_ratio(key, r["name_key"])
            # бонус за совпадение ед.изм., штраф за несовпадение
            if unit and r["unit"]:
                score += 4 if norm_unit(unit) == r["unit"] else -12
            if r["how"] == "exact":
                score = max(score, 100)
            r["score"] = score
            out.append(r)
        out.sort(key=lambda r: -r["score"])
        return out[:k]

    # ---------------------------------------------------------- агрегация цены
    @staticmethod
    def aggregate(cands):
        """Группирует кандидатов с одинаковым name_key+unit; «последняя цена» берётся
        в первую очередь из согласованных файлов (approved), затем по дате."""
        best_key = (cands[0]["name_key"], cands[0]["unit"])
        grp = [c for c in cands if (c["name_key"], c["unit"]) == best_key]
        prices = [c["unit_price"] for c in grp]
        pool = [c for c in grp if c.get("approved")] or grp
        dated = [c for c in pool if c["kp_date"]]
        dated.sort(key=lambda c: c["kp_date"].split(".")[::-1])
        latest = dated[-1] if dated else pool[0]
        return {
            "price_median": round(statistics.median(prices), 2),
            "price_latest": latest["unit_price"],
            "price_min": min(prices),
            "price_max": max(prices),
            "n_sources": len(grp),
            "approved": bool(latest.get("approved")),
            "src": latest,
        }

    # ---------------------------------------------------------- LLM-арбитр
    @staticmethod
    def _llm_call(cfg, tasks, model=None, temperature=None, max_tokens=None):
        """Один запрос к DeepSeek. Возвращает {id: (best, close, conf)} или None."""
        prompt = cfg.get("user_template", "{tasks}").replace(
            "{tasks}", json.dumps(tasks, ensure_ascii=False))
        body = {
            "model": model or cfg.get("model", "deepseek-chat"),
            "messages": [
                {"role": "system", "content": cfg.get("system_prompt", "")},
                {"role": "user", "content": prompt},
            ],
            "temperature": cfg.get("temperature", 0.1) if temperature is None else temperature,
            "max_tokens": max_tokens or cfg.get("max_tokens", 4000),
            "response_format": {"type": "json_object"},
        }
        if cfg.get("top_p") is not None:
            body["top_p"] = cfg["top_p"]
        req = urllib.request.Request(
            DEEPSEEK_URL, data=json.dumps(body).encode(),
            headers={"Content-Type": "application/json",
                     "Authorization": f"Bearer {DEEPSEEK_KEY}"})
        try:
            with urllib.request.urlopen(req, timeout=cfg.get("timeout_sec", 120)) as resp:
                data = json.loads(resp.read())
            res = json.loads(data["choices"][0]["message"]["content"])["results"]
            return {r["id"]: (r.get("best", -1), bool(r.get("close", False)),
                              int(r.get("conf", 50)), (r.get("note") or "")[:120]) for r in res}
        except Exception:
            return None

    def llm_judge(self, queries_with_cands):
        """[(query_name, unit, [кандидаты])] → [(best_idx|-1, close, conf)] или None.
        Двухступенчато: deepseek-chat, затем reasoner для спорных (если включено в llm_config.json)."""
        if not DEEPSEEK_KEY or not queries_with_cands:
            return None
        cfg = llm_config()
        tasks = []
        for qi, (qname, unit, cands) in enumerate(queries_with_cands):
            tasks.append({
                "id": qi,
                "позиция": f"{qname} [{unit or ''}]",
                "кандидаты": [f"{ci}: {c['name']} [{c['unit'] or ''}]"
                              for ci, c in enumerate(cands[:8])],
            })
        out = self._llm_call(cfg, tasks)
        if out is None:
            return None
        # спорные (нет ответа, best=-1 или низкая уверенность) → рассуждающая модель
        if cfg.get("reasoner_for_hard_cases"):
            hard = [t for t in tasks
                    if t["id"] not in out or out[t["id"]][0] == -1 or out[t["id"]][2] < 60]
            if hard:
                out2 = self._llm_call(
                    cfg, hard,
                    model=cfg.get("reasoner_model", "deepseek-reasoner"),
                    temperature=cfg.get("reasoner_temperature", 0.0),
                    max_tokens=cfg.get("reasoner_max_tokens", 8000))
                if out2:
                    out.update(out2)
        return [out.get(i, (-1, False, 0, "")) for i in range(len(queries_with_cands))]

    # ---------------------------------------------------------- основной метод
    def match(self, name, unit=None):
        """Возвращает dict: status(exact|close|none), agg, alternatives[]"""
        cands = self.candidates(name, unit)
        if not cands:
            return {"status": "none", "agg": None, "alternatives": [], "cands": []}
        top = cands[0]
        if top["score"] >= 97:
            return {"status": "exact", "agg": self.aggregate(cands), "alternatives": cands[1:4], "cands": cands}
        if top["score"] >= 78:
            return {"status": "close", "agg": self.aggregate(cands), "alternatives": cands[1:4], "cands": cands}
        return {"status": "none", "agg": None, "alternatives": cands[:3], "cands": cands}

    # ---------------------------------------------------------- доступность ИИ
    _llm_cache = {"ts": 0, "ok": None, "reason": ""}

    @staticmethod
    def llm_status(ttl=600):
        """Доступен ли ИИ (баланс/ключ). Результат кешируется на ttl секунд."""
        import time as _t
        c = Matcher._llm_cache
        if not DEEPSEEK_KEY:
            return {"ok": False, "reason": "не задан ключ DEEPSEEK_API_KEY"}
        if c["ok"] is not None and _t.time() - c["ts"] < ttl:
            return {"ok": c["ok"], "reason": c["reason"]}
        ok, reason = True, ""
        try:
            req = urllib.request.Request(
                "https://api.deepseek.com/user/balance",
                headers={"Authorization": f"Bearer {DEEPSEEK_KEY}"})
            with urllib.request.urlopen(req, timeout=15) as resp:
                d = json.loads(resp.read())
            if not d.get("is_available"):
                ok = False
                infos = d.get("balance_infos") or [{}]
                # показываем валюту с ненулевым (обычно отрицательным) остатком
                bal = next((b for b in infos if str(b.get("total_balance", "0")).strip("0.-") ), infos[0])
                reason = f"исчерпан баланс DeepSeek ({bal.get('total_balance')} {bal.get('currency')})"
        except Exception as e:
            ok, reason = False, f"ИИ недоступен: {str(e)[:60]}"
        c.update(ts=_t.time(), ok=ok, reason=reason)
        return {"ok": ok, "reason": reason}

    # ---------------------------------------------------------- разбор поискового запроса
    @staticmethod
    def search_intent(messages):
        """messages — реплики пользователя (последняя — текущая). → dict с query и фильтрами."""
        fallback = {"query": messages[-1], "object": None, "worktype": None, "price_max": None,
                    "price_min": None, "date_from": None, "approved_only": False, "explain": None}
        if not DEEPSEEK_KEY or len(messages) == 0:
            return fallback
        cfg = llm_config().get("search_intent", {})
        body = {
            "model": cfg.get("model", "deepseek-chat"),
            "messages": [
                {"role": "system", "content": cfg.get("system_prompt", "")},
                {"role": "user", "content": json.dumps(messages[-6:], ensure_ascii=False)},
            ],
            "temperature": cfg.get("temperature", 0),
            "max_tokens": cfg.get("max_tokens", 500),
            "response_format": {"type": "json_object"},
        }
        req = urllib.request.Request(
            DEEPSEEK_URL, data=json.dumps(body).encode(),
            headers={"Content-Type": "application/json",
                     "Authorization": f"Bearer {DEEPSEEK_KEY}"})
        try:
            with urllib.request.urlopen(req, timeout=cfg.get("timeout_sec", 30)) as resp:
                data = json.loads(resp.read())
            out = json.loads(data["choices"][0]["message"]["content"])
            return {**fallback, **{k: out.get(k) for k in fallback}}
        except Exception:
            return fallback

    # ---------------------------------------------------------- аналитическая записка
    @staticmethod
    def analyze(payload):
        """Полный анализ файла сильной моделью. payload — dict со всеми позициями.
        Возвращает {"summary": str, "hints": [str]} или None."""
        if not DEEPSEEK_KEY:
            return None
        cfg = llm_config().get("analysis", {})
        if not cfg.get("enabled", True):
            return None
        body = {
            "model": cfg.get("model", "deepseek-reasoner"),
            "messages": [
                {"role": "system", "content": cfg.get("system_prompt", "")},
                {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
            ],
            "temperature": cfg.get("temperature", 0.2),
            "max_tokens": cfg.get("max_tokens", 8000),
        }
        req = urllib.request.Request(
            DEEPSEEK_URL, data=json.dumps(body).encode(),
            headers={"Content-Type": "application/json",
                     "Authorization": f"Bearer {DEEPSEEK_KEY}"})
        try:
            with urllib.request.urlopen(req, timeout=cfg.get("timeout_sec", 300)) as resp:
                data = json.loads(resp.read())
            content = data["choices"][0]["message"]["content"]
            m = re.search(r"\{.*\}", content, re.S)  # reasoner может обернуть JSON в текст
            if not m:
                return None
            out = json.loads(m.group(0))
            return {"summary": str(out.get("summary", ""))[:2500],
                    "hints": [str(h)[:400] for h in (out.get("hints") or [])][:10]}
        except Exception:
            return None

    def stats(self):
        r = self.con.execute("SELECT COUNT(*) n, COUNT(DISTINCT file_id) f FROM items").fetchone()
        return {"items": r["n"], "files": r["f"]}
