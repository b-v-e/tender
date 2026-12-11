# -*- coding: utf-8 -*-
"""Минимальный клиент DeepSeek для пакетных задач v2 (классификация, разметка пар, бэктесты)."""
import json
import os
import re
import time
import urllib.request


def _load_env():
    for p in (os.environ.get("TENDER_ENV_FILE", ""), "/etc/tender/tender-v2.env",
              os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")):
        if not p:
            continue
        if os.path.exists(p):
            for line in open(p, encoding="utf-8"):
                line = line.strip()
                if line and not line.startswith("#") and "=" in line:
                    k, v = line.split("=", 1)
                    os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


_load_env()
KEY = os.environ.get("DEEPSEEK_API_KEY", "")
URL = os.environ.get("DEEPSEEK_URL", "https://api.deepseek.com/chat/completions")
USAGE = {"calls": 0, "prompt": 0, "cached": 0, "completion": 0, "errors": 0}


def chat(messages, model="deepseek-chat", json_mode=True, temperature=0.0, max_tokens=4000,
         timeout=180, retries=3):
    """Возвращает (dict|None, raw_text). Для reasoner json_mode не поддерживается — JSON
    вытаскивается регуляркой из ответа."""
    body = {"model": model, "messages": messages, "max_tokens": max_tokens}
    if model != "deepseek-reasoner":
        body["temperature"] = temperature
        if json_mode:
            body["response_format"] = {"type": "json_object"}
    last = ""
    for attempt in range(retries):
        try:
            req = urllib.request.Request(
                URL, data=json.dumps(body).encode(),
                headers={"Content-Type": "application/json", "Authorization": f"Bearer {KEY}"})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                resp = json.loads(r.read().decode())
            u = resp.get("usage") or {}
            USAGE["calls"] += 1
            USAGE["prompt"] += u.get("prompt_tokens", 0)
            USAGE["cached"] += u.get("prompt_cache_hit_tokens", 0)
            USAGE["completion"] += u.get("completion_tokens", 0)
            last = resp["choices"][0]["message"].get("content") or ""
            m = re.search(r"\{.*\}", last, re.S)
            if m:
                try:
                    return json.loads(m.group(0)), last
                except json.JSONDecodeError:
                    pass
            if not json_mode:
                return None, last
        except Exception as e:
            last = f"{type(e).__name__}: {e}"
            USAGE["errors"] += 1
            time.sleep(2 + attempt * 4)
    return None, last


def balance():
    req = urllib.request.Request("https://api.deepseek.com/user/balance",
                                 headers={"Authorization": f"Bearer {KEY}"})
    with urllib.request.urlopen(req, timeout=20) as r:
        d = json.loads(r.read().decode())
    return {b["currency"]: float(b["total_balance"]) for b in d.get("balance_infos", [])}
