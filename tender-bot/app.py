# -*- coding: utf-8 -*-
"""Тендер-бот: одностраничный веб-чат для расценки входящих КП.
Запуск:  uvicorn app:app --host 0.0.0.0 --port 8300
"""
import os
import re
import sqlite3
import time
import uuid

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse

import openpyxl
from etl import parse_sheet, norm_key, map_object, map_worktype
from matcher import Matcher
from process import process_kp, parse_incoming, annotate_kp, list_sheets

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.environ.get("TENDER_DB", os.path.join(BASE, "tender.db"))
UPLOADS = os.path.join(BASE, "uploads")
RESULTS = os.path.join(BASE, "results")
os.makedirs(UPLOADS, exist_ok=True)
os.makedirs(RESULTS, exist_ok=True)

app = FastAPI(title="Тендер-бот")

# --- простая защита: HTTP Basic, пароль из .env (TENDER_PASS); без пароля — доступ открыт
import base64
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.responses import Response

TENDER_PASS = os.environ.get("TENDER_PASS", "")
STATS_PASS = os.environ.get("STATS_PASS", "")

class BasicAuth(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        is_stats = request.url.path.startswith("/stats") or request.url.path.startswith("/api/usage")
        need = (STATS_PASS or TENDER_PASS) if is_stats else TENDER_PASS
        realm = "tender-stats" if is_stats else "tender"
        if need:
            hdr = request.headers.get("authorization", "")
            ok = False
            if hdr.startswith("Basic "):
                try:
                    user_pwd = base64.b64decode(hdr[6:]).decode()
                    ok = user_pwd.split(":", 1)[1] == need
                except Exception:
                    ok = False
            if not ok:
                return Response(status_code=401, headers={"WWW-Authenticate": f'Basic realm="{realm}"'})
        return await call_next(request)

app.add_middleware(BasicAuth)

PROGRESS = {}  # fid → процент выполнения текущей обработки

USAGE_DB = os.path.join(BASE, "usage.db")


def client_ip(request):
    xf = request.headers.get("x-forwarded-for")
    return (xf.split(",")[0].strip() if xf else request.client.host)


def log_event(kind, request, **detail):
    """Журнал использования: время, IP клиента, тип события, детали (JSON)."""
    try:
        import json as _json
        con = sqlite3.connect(USAGE_DB)
        con.execute("""CREATE TABLE IF NOT EXISTS log(
            ts TEXT DEFAULT (datetime('now','localtime')), ip TEXT, kind TEXT, detail TEXT)""")
        con.execute("INSERT INTO log(ip, kind, detail) VALUES(?,?,?)",
                    (client_ip(request), kind, _json.dumps(detail, ensure_ascii=False)))
        con.commit()
        con.close()
    except Exception:
        pass


@app.get("/worktypes", response_class=HTMLResponse)
def worktypes_page():
    """Справочник видов работ с живой статистикой по базе (пароль бота)."""
    import html as _html
    import json as _json
    try:
        with open(os.path.join(BASE, "worktype_map.json"), encoding="utf-8") as f:
            ref = _json.load(f)
    except Exception as e:
        return f"<pre>справочник не найден: {_html.escape(str(e))}</pre>"

    # живые счётчики по канону
    counts, files_cnt = {}, {}
    try:
        con = sqlite3.connect(DB)
        for wt, n, fn in con.execute(
                "SELECT worktype, COUNT(*), COUNT(DISTINCT file_id) FROM items GROUP BY worktype"):
            c = map_worktype(wt) if wt else None
            if not c:
                continue
            counts[c] = counts.get(c, 0) + n
            files_cnt[c] = files_cnt.get(c, 0) + fn
        con.close()
    except Exception:
        pass

    blocks = []
    for cat in ref.get("categories", []):
        rows = []
        for wt in cat.get("worktypes", []):
            n = counts.get(wt["canonical"], 0)
            f = files_cnt.get(wt["canonical"], 0)
            abbr = f'<div class=abbr>{_html.escape(wt["abbr"])}</div>' if wt.get("abbr") else ""
            aliases = ", ".join(a for a in wt.get("aliases", []) if a != wt["canonical"])
            n_fmt = f"{n:,}".replace(",", " ")
            rows.append(
                f'<tr><td><b>{_html.escape(wt["canonical"])}</b>{abbr}</td>'
                f'<td>{_html.escape(wt.get("description", ""))}'
                + (f'<div class=dim>папки: {_html.escape(aliases)}</div>' if aliases else "")
                + f'</td><td class=num>{n_fmt}</td><td class=num>{f}</td></tr>')
        blocks.append(f'<h2>{_html.escape(cat["name"])}</h2><table>'
                      f'<tr><th>Вид работ</th><th>Что входит</th><th>Позиций</th><th>КП</th></tr>'
                      + "".join(rows) + "</table>")
    notes = "".join(f"<li>{_html.escape(n)}</li>" for n in ref.get("notes", []))
    return f"""<!DOCTYPE html><html lang=ru><head><meta charset=utf-8>
<title>Справочник видов работ</title>
<style>
 body{{font:14px/1.55 -apple-system,'Segoe UI',sans-serif;background:#e7ebf0;color:#000;margin:0;padding:24px;max-width:1200px}}
 h1{{font-size:20px}} h2{{font-size:15px;margin:28px 0 8px}}
 table{{background:#fff;border-collapse:collapse;border-radius:10px;overflow:hidden;
        box-shadow:0 1px 2px rgba(0,0,0,.08);width:100%}}
 th,td{{padding:8px 12px;text-align:left;border-bottom:1px solid #eef1f5;font-size:13.5px;vertical-align:top}}
 th{{background:#f5f7fa;font-weight:600}} .num{{text-align:right;white-space:nowrap}}
 .abbr{{color:#3390ec;font-size:12.5px;margin-top:2px}}
 .dim{{color:#707579;font-size:12px;margin-top:3px}}
 ul{{background:#fff;border-radius:10px;padding:12px 12px 12px 32px;box-shadow:0 1px 2px rgba(0,0,0,.08)}}
</style></head><body>
<h1>🏗️ Справочник видов работ</h1>
{"".join(blocks)}
{f"<h2>Замечания</h2><ul>{notes}</ul>" if notes else ""}
</body></html>"""


@app.get("/stats", response_class=HTMLResponse)
def stats_page(days: int = 14, limit: int = 200):
    """Человекочитаемая статистика использования (пароль STATS_PASS)."""
    import html as _html
    import json as _json
    try:
        con = sqlite3.connect(USAGE_DB)
        con.row_factory = sqlite3.Row
        daily = con.execute(
            """SELECT date(ts) d, COUNT(DISTINCT ip) uniq, COUNT(*) ev,
                      SUM(kind='estimate') est, SUM(kind='search') srch, SUM(kind='add_to_base') adds
               FROM log WHERE ts >= datetime('now', ?) GROUP BY d ORDER BY d DESC""",
            (f"-{days} days",)).fetchall()
        last = con.execute(
            "SELECT ts, ip, kind, detail FROM log ORDER BY rowid DESC LIMIT ?", (limit,)).fetchall()
        con.close()
    except Exception as e:
        return f"<pre>нет данных: {_html.escape(str(e))}</pre>"

    KIND_RU = {"search": "🔎 поиск", "upload": "📄 загрузка", "estimate": "✅ оценка", "add_to_base": "➕ в базу"}

    def detail_ru(kind, detail):
        try:
            d = _json.loads(detail)
        except Exception:
            return _html.escape(detail or "")
        if kind == "search":
            return _html.escape(d.get("q", ""))
        if kind == "upload":
            return _html.escape(d.get("file", ""))
        if kind == "estimate":
            return (_html.escape(str(d.get("file", ""))) +
                    f" <span class=dim>· лист «{_html.escape(str(d.get('sheet') or ''))}» · {d.get('n')} поз. · "
                    f"срезано {d.get('fixed')} · проставлено {d.get('filled')} · ниже {d.get('low')} · {d.get('seconds')}s</span>")
        if kind == "add_to_base":
            return _html.escape(f"{d.get('file','')} ({d.get('object','')})")
        return _html.escape(detail or "")

    rows_daily = "".join(
        f"<tr><td>{r['d']}</td><td>{r['uniq']}</td><td>{r['ev']}</td><td>{r['est'] or 0}</td>"
        f"<td>{r['srch'] or 0}</td><td>{r['adds'] or 0}</td></tr>" for r in daily)
    rows_last = "".join(
        f"<tr><td class=dim>{r['ts']}</td><td>{r['ip']}</td><td>{KIND_RU.get(r['kind'], r['kind'])}</td>"
        f"<td>{detail_ru(r['kind'], r['detail'])}</td></tr>" for r in last)
    return f"""<!DOCTYPE html><html lang=ru><head><meta charset=utf-8>
<title>Тендер-бот · статистика</title>
<style>
 body{{font:14px/1.5 -apple-system,'Segoe UI',sans-serif;background:#e7ebf0;color:#000;margin:0;padding:24px}}
 h1{{font-size:18px}} h2{{font-size:15px;margin-top:28px}}
 table{{background:#fff;border-collapse:collapse;border-radius:10px;overflow:hidden;
        box-shadow:0 1px 2px rgba(0,0,0,.08);width:100%;max-width:1100px}}
 th,td{{padding:7px 12px;text-align:left;border-bottom:1px solid #eef1f5;font-size:13.5px}}
 th{{background:#f5f7fa;font-weight:600}}
 .dim{{color:#707579}}
</style></head><body>
<h1>📊 Тендер-бот — статистика использования</h1>
<h2>По дням (уникальные подключения)</h2>
<table><tr><th>Дата</th><th>Уник. IP</th><th>Событий</th><th>Оценок КП</th><th>Поисков</th><th>Пополнений</th></tr>{rows_daily}</table>
<h2>Последние события ({limit})</h2>
<table><tr><th>Время</th><th>IP</th><th>Тип</th><th>Детали</th></tr>{rows_last}</table>
</body></html>"""


@app.get("/api/usage")
def usage(days: int = 7, limit: int = 100):
    """Статистика использования: уникальные IP по дням + последние события."""
    try:
        con = sqlite3.connect(USAGE_DB)
        con.row_factory = sqlite3.Row
        daily = [dict(r) for r in con.execute(
            """SELECT date(ts) d, COUNT(DISTINCT ip) uniq_ips, COUNT(*) events
               FROM log WHERE ts >= datetime('now', ?) GROUP BY d ORDER BY d DESC""",
            (f"-{days} days",))]
        last = [dict(r) for r in con.execute(
            "SELECT ts, ip, kind, detail FROM log ORDER BY rowid DESC LIMIT ?", (limit,))]
        con.close()
        return {"daily": daily, "last": last}
    except Exception as e:
        return {"error": str(e)}


@app.get("/api/progress")
def progress(fid: str):
    return {"p": PROGRESS.get(fid, 0)}


@app.get("/", response_class=HTMLResponse)
def index():
    with open(os.path.join(BASE, "index.html"), encoding="utf-8") as f:
        return f.read()


@app.get("/api/stats")
def stats():
    try:
        s = Matcher(DB).stats()
        import datetime as dt
        import sqlite3 as _sq
        con = _sq.connect(DB)
        # дата данных = самый свежий исходный файл КП (или добавление через бота)
        mt = con.execute("SELECT MAX(mtime) FROM files").fetchone()[0]
        con.close()
        if mt:
            s["updated"] = dt.datetime.fromtimestamp(mt).strftime("%d.%m.%Y")
        s["llm"] = Matcher.llm_status()
        return s
    except Exception as e:
        return {"error": str(e)}


@app.post("/api/sheets")
async def sheets(request: Request, file: UploadFile = File(...)):
    """Шаг 1: загрузка файла → список листов-кандидатов для выбора в чате."""
    log_event("upload", request, file=file.filename)
    fid = uuid.uuid4().hex[:10]
    src = os.path.join(UPLOADS, f"{fid}_{file.filename}")
    with open(src, "wb") as f:
        f.write(await file.read())
    try:
        cands, best = list_sheets(src)
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Не удалось разобрать файл: {e}"}, status_code=422)
    if not cands:
        return JSONResponse({"ok": False, "error": "Табличная часть КП не найдена ни на одном листе."}, status_code=422)
    return {"ok": True, "fid": fid, "filename": file.filename, "sheets": cands, "default": best}


@app.post("/api/estimate")
async def estimate(request: Request, file: UploadFile = File(None),
                   fid: str = Form(""), sheet: str = Form("")):
    if fid:  # файл уже загружен через /api/sheets
        matches = [fn for fn in os.listdir(UPLOADS) if fn.startswith(fid + "_")]
        if not matches:
            return JSONResponse({"ok": False, "error": "Файл не найден, загрузите заново."}, status_code=404)
        src = os.path.join(UPLOADS, matches[0])
        fname = matches[0][len(fid) + 1:]
    else:
        if file is None:
            return JSONResponse({"ok": False, "error": "Нет файла."}, status_code=422)
        fid = uuid.uuid4().hex[:10]
        fname = file.filename
        src = os.path.join(UPLOADS, f"{fid}_{fname}")
        with open(src, "wb") as f:
            f.write(await file.read())
    out_name = re.sub(r"\.(xlsx|xlsm)$", "", fname, flags=re.I) + " - проверено ботом.xlsx"
    out = os.path.join(RESULTS, f"{fid}_{out_name}")
    t0 = time.time()
    PROGRESS[fid] = 1
    try:
        import asyncio
        # в отдельном потоке — иначе блокируется event loop и /api/progress не отвечает
        res = await asyncio.to_thread(
            annotate_kp, src, DB, out,
            use_llm=bool(os.environ.get("DEEPSEEK_API_KEY")),
            sheet=sheet or None,
            progress=lambda p: PROGRESS.__setitem__(fid, p))
    except Exception as e:
        PROGRESS.pop(fid, None)
        return JSONResponse({"ok": False, "error": f"Ошибка обработки: {e}"}, status_code=500)
    finally:
        PROGRESS.pop(fid, None)
    if not res.get("ok"):
        return JSONResponse(res, status_code=422)
    res["seconds"] = round(time.time() - t0, 1)
    res["download"] = f"api/download/{fid}_{out_name}"  # относительный путь — работает и под /tender/
    res["filename"] = out_name
    log_event("estimate", request, file=fname, sheet=res.get("sheet"), n=res.get("n"),
              fixed=res.get("fixed"), filled=res.get("filled"), low=res.get("low"),
              seconds=res["seconds"])
    return res


@app.get("/api/download/{name}")
def download(name: str):
    path = os.path.join(RESULTS, os.path.basename(name))
    if not os.path.isfile(path):
        return JSONResponse({"error": "файл не найден"}, status_code=404)
    return FileResponse(path, filename=re.sub(r"^[0-9a-f]{10}_", "", name))


@app.post("/api/add")
async def add_to_base(request: Request, file: UploadFile = File(...),
                      object_name: str = Form(""),
                      worktype: str = Form("")):
    """Добавление согласованного КП в историческую базу."""
    log_event("add_to_base", request, file=file.filename, object=object_name, worktype=worktype)
    fid = uuid.uuid4().hex[:10]
    src = os.path.join(UPLOADS, f"approved_{fid}_{file.filename}")
    with open(src, "wb") as f:
        f.write(await file.read())
    try:
        wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
        best_sheet, best_meta, best_items = None, None, []
        for sn in wb.sheetnames[:8]:
            meta, items, _cm = parse_sheet(wb[sn], file.filename, require_price=True)
            if len(items) > len(best_items):
                best_sheet, best_meta, best_items = sn, meta, items
        wb.close()
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Не удалось разобрать файл: {e}"}, status_code=422)
    if not best_items:
        return JSONResponse({"ok": False, "error": "Позиции с ценами не найдены."}, status_code=422)
    con = sqlite3.connect(DB)
    cur = con.execute(
        "INSERT INTO files(path,mtime,status,n_items,object,worktype) VALUES(?,?,?,?,?,?)",
        (f"[добавлено через бота] {file.filename}", time.time(), "ok",
         len(best_items), object_name or (best_meta.get("obj_hint") or ""), worktype))
    file_id = cur.lastrowid
    import json as _json
    for it in best_items:
        cur2 = con.execute(
            """INSERT INTO items(file_id,sheet,row,name,name_key,mark,vendor,unit,qty,
               unit_price,parts,total,supplier,kp_date,object,worktype,approved)
               VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,1)""",
            (file_id, best_sheet, it["row"], it["name"], norm_key(it["name"]),
             it["mark"], it["vendor"], it["unit"], it["qty"], it["unit_price"],
             _json.dumps(it["parts"]) if it.get("parts") else None, it["total"],
             best_meta.get("supplier"), best_meta.get("date"),
             object_name or (best_meta.get("obj_hint") or ""), worktype))
        try:
            con.execute("INSERT INTO items_fts(rowid,name,mark) VALUES(?,?,?)",
                        (cur2.lastrowid, it["name"], it["mark"] or ""))
        except sqlite3.OperationalError:
            pass
    con.commit()
    con.close()
    return {"ok": True, "n": len(best_items), "sheet": best_sheet,
            "supplier": best_meta.get("supplier"), "date": best_meta.get("date")}


from pydantic import BaseModel

class SearchReq(BaseModel):
    q: str
    history: list = []


def _date_key(c):
    return "" if not c["kp_date"] else "/".join(reversed(c["kp_date"].split(".")))


def _row(c):
    import json as _json
    try:
        parts = _json.loads(c.get("parts") or "null")
    except Exception:
        parts = None
    return {"name": c["name"], "unit": c["unit"], "price": c["unit_price"],
            "date": c["kp_date"], "object": map_object(c["object"]), "score": round(c["score"]),
            "approved": bool(c.get("approved")),
            "mark": c.get("mark"), "vendor": c.get("vendor"),
            "worktype": map_worktype(c["worktype"]) if c["worktype"] else None,
            "mat": parts[0] if parts and len(parts) == 2 else None,
            "rab": parts[1] if parts and len(parts) == 2 else None}


@app.post("/api/search")
def search(req: SearchReq, request: Request):
    """Диалоговый поиск: LLM разбирает уточнения, выдаём не менее 10 строк разной похожести."""
    log_event("search", request, q=req.q)
    m = Matcher(DB)
    intent = m.search_intent((req.history or [])[-5:] + [req.q]) if req.history else m.search_intent([req.q])
    q = intent.get("query") or req.q

    cands = m.candidates(q, k=300)

    def keep(c):
        if intent.get("object"):
            hay = set(norm_key(f"{map_object(c['object']) or ''} {c['object'] or ''}").split())
            want = [t for t in norm_key(intent["object"]).split() if len(t) > 1]
            if want and not all(t in hay for t in want):
                return False
        if intent.get("worktype"):
            hay = set(norm_key(map_worktype(c["worktype"]) or "").split())
            want = [t for t in norm_key(intent["worktype"]).split() if len(t) > 2]
            if want and not any(t in hay for t in want):
                return False
        p = c["unit_price"] or 0
        if intent.get("price_max") and p > float(intent["price_max"]):
            return False
        if intent.get("price_min") and p < float(intent["price_min"]):
            return False
        if intent.get("approved_only") and not c.get("approved"):
            return False
        if intent.get("date_from") and c["kp_date"]:
            if "-".join(reversed(c["kp_date"].split("."))) < str(intent["date_from"]):
                return False
        return True

    cands = [c for c in cands if keep(c)]
    good = [c for c in cands if c["score"] >= 75] or cands[:15]

    # ярус 1: самая свежая расценка в каждом объекте (согласованные приоритетнее)
    good.sort(key=_date_key, reverse=True)
    good.sort(key=lambda c: 0 if c.get("approved") else 1)
    per_object, picked_ids = {}, set()
    for c in good:
        obj = c["object"] or "—"
        if obj not in per_object:
            per_object[obj] = c
    picked = sorted(per_object.values(), key=_date_key, reverse=True)[:7]
    picked_ids = {c["id"] for c in picked}

    # ярус 2: добираем до 10-12 строк разной похожести (по убыванию score)
    seen_keys = {(c["name_key"], c["object"], c["kp_date"], c["unit_price"]) for c in picked}
    for c in sorted(cands, key=lambda c: -c["score"]):
        if len(picked) >= 12:
            break
        key = (c["name_key"], c["object"], c["kp_date"], c["unit_price"])
        if c["id"] in picked_ids or key in seen_keys:
            continue
        picked.append(c)
        picked_ids.add(c["id"])
        seen_keys.add(key)

    out = [_row(c) for c in picked]
    return {"status": "ok" if out else "none", "results": out,
            "explain": intent.get("explain"), "query": q}
