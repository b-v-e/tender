# -*- coding: utf-8 -*-
"""Гарантийный бот: веб-чат простановки расценок по утверждённому прайсу.
Запуск:  uvicorn warranty_app:app --host 0.0.0.0 --port 8301
"""
import os
import re
import sqlite3
import time
import uuid

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.responses import Response

from webutil import UploadError, basic_ok, save_upload
from warranty import apply_price, find_price, list_sheets, price_list, suggest

BASE = os.path.dirname(os.path.abspath(__file__))
UPLOADS = os.path.join(BASE, "uploads")
RESULTS = os.path.join(BASE, "results")
USAGE_DB = os.path.join(BASE, "usage.db")
os.makedirs(UPLOADS, exist_ok=True)
os.makedirs(RESULTS, exist_ok=True)

app = FastAPI(title="Гарантийный бот")
PASS = os.environ.get("WARRANTY_PASS", "")


class BasicAuth(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        if PASS:
            if not basic_ok(request.headers.get("authorization", ""), PASS):
                return Response(status_code=401, headers={"WWW-Authenticate": 'Basic realm="warranty"'})
        return await call_next(request)


app.add_middleware(BasicAuth)
PROGRESS = {}


def log_event(kind, request, **detail):
    try:
        import json as _json
        con = sqlite3.connect(USAGE_DB)
        con.execute("""CREATE TABLE IF NOT EXISTS log(
            ts TEXT DEFAULT (datetime('now','localtime')), ip TEXT, kind TEXT, detail TEXT)""")
        xf = request.headers.get("x-forwarded-for")
        ip = xf.split(",")[0].strip() if xf else request.client.host
        con.execute("INSERT INTO log(ip, kind, detail) VALUES(?,?,?)",
                    (ip, kind, _json.dumps(detail, ensure_ascii=False)))
        con.commit()
        con.close()
    except Exception:
        pass


@app.get("/", response_class=HTMLResponse)
def index():
    with open(os.path.join(BASE, "warranty.html"), encoding="utf-8") as f:
        return f.read()


@app.get("/api/stats")
def stats():
    items, meta = price_list()
    return {"positions": len(items), "title": meta["title"], "approved": meta["approved"],
            "sections": len(meta["sections"])}


@app.get("/api/progress")
def progress(fid: str):
    return {"p": PROGRESS.get(fid, 0)}


@app.post("/api/sheets")
async def sheets(request: Request, file: UploadFile = File(...)):
    log_event("upload", request, file=file.filename)
    fid = uuid.uuid4().hex[:10]
    try:
        src, _ = await save_upload(file, UPLOADS, fid)
    except UploadError as e:
        return JSONResponse({"ok": False, "error": str(e)}, status_code=422)
    try:
        cands, best = list_sheets(src)
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Не удалось разобрать файл: {e}"}, status_code=422)
    if not cands:
        return JSONResponse({"ok": False, "error": "Табличная часть КП не найдена ни на одном листе."},
                            status_code=422)
    return {"ok": True, "fid": fid, "filename": file.filename, "sheets": cands, "default": best}


@app.post("/api/estimate")
async def estimate(request: Request, file: UploadFile = File(None),
                   fid: str = Form(""), sheet: str = Form("")):
    if fid:
        if not re.fullmatch(r"[0-9a-f]{10}", fid):
            return JSONResponse({"ok": False, "error": "Некорректный идентификатор файла."}, status_code=422)
        matches = [fn for fn in os.listdir(UPLOADS) if fn.startswith(fid + "_")]
        if not matches:
            return JSONResponse({"ok": False, "error": "Файл не найден, загрузите заново."}, status_code=404)
        src = os.path.join(UPLOADS, matches[0])
        fname = matches[0][len(fid) + 1:]
    else:
        if file is None:
            return JSONResponse({"ok": False, "error": "Нет файла."}, status_code=422)
        fid = uuid.uuid4().hex[:10]
        try:
            src, fname = await save_upload(file, UPLOADS, fid)
        except UploadError as e:
            return JSONResponse({"ok": False, "error": str(e)}, status_code=422)
    out_name = re.sub(r"\.(xlsx|xlsm)$", "", fname, flags=re.I) + " - расценено по прайсу.xlsx"
    out = os.path.join(RESULTS, f"{fid}_{out_name}")
    t0 = time.time()
    PROGRESS[fid] = 1
    try:
        import asyncio
        res = await asyncio.to_thread(apply_price, src, out, sheet=sheet or None,
                                      progress=lambda p: PROGRESS.__setitem__(fid, p))
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Ошибка обработки: {e}"}, status_code=500)
    finally:
        PROGRESS.pop(fid, None)
    if not res.get("ok"):
        return JSONResponse(res, status_code=422)
    res["seconds"] = round(time.time() - t0, 1)
    res["download"] = f"api/download/{fid}_{out_name}"
    res["filename"] = out_name
    log_event("estimate", request, file=fname, sheet=res.get("sheet"), n=res.get("n"),
              exact=res.get("exact"), none=res.get("none"), seconds=res["seconds"])
    return res


@app.get("/api/download/{name}")
def download(name: str):
    path = os.path.join(RESULTS, os.path.basename(name))
    if not os.path.isfile(path):
        return JSONResponse({"error": "файл не найден"}, status_code=404)
    return FileResponse(path, filename=re.sub(r"^[0-9a-f]{10}_", "", name))


@app.get("/api/search")
def search(q: str, request: Request):
    """Поиск позиции в прайсе (без ИИ — прайс фиксированный)."""
    log_event("search", request, q=q)
    pi, score, status = find_price(q)
    rows = suggest(q, k=8)
    return {"status": status, "best": pi["name"] if pi else None,
            "results": [{"n": r["n"], "section": r["section"], "name": r["name"],
                         "unit": r["unit"], "price": r["price"], "price_2024": r.get("price_2024"),
                         "score": r["score"]} for r in rows]}


@app.get("/prices", response_class=HTMLResponse)
def prices_page():
    """Прайс целиком, человекочитаемо."""
    import html as _html
    import json as _json
    with open(os.path.join(BASE, "price_list.json"), encoding="utf-8") as f:
        d = _json.load(f)
    blocks = []
    for sec in d["sections"]:
        rows = "".join(
            f'<tr><td class=num>{i["n"]}</td><td>{_html.escape(i["name"])}</td>'
            f'<td>{_html.escape(i["unit"])}</td>'
            f'<td class=num>{("%.2f" % i["price_2024"]).replace(".00","") if i.get("price_2024") else "—"}</td>'
            f'<td class=num><b>{("%.2f" % i["price"]).replace(".00","")}</b></td></tr>'
            for i in sec["items"])
        blocks.append(f'<h2>{_html.escape(sec["name"])}</h2><table>'
                      f'<tr><th>№</th><th>Наименование работ</th><th>Ед. изм.</th>'
                      f'<th>2024</th><th>2025, ₽</th></tr>{rows}</table>')
    return f"""<!DOCTYPE html><html lang=ru><head><meta charset=utf-8>
<title>Прайс гарантийного ремонта</title>
<style>
 body{{font:14px/1.55 -apple-system,'Segoe UI',sans-serif;background:#e7ebf0;color:#000;margin:0;padding:24px;max-width:1000px}}
 h1{{font-size:20px}} h2{{font-size:15px;margin:26px 0 8px}}
 .sub{{color:#707579;font-size:13px}}
 table{{background:#fff;border-collapse:collapse;border-radius:10px;overflow:hidden;
        box-shadow:0 1px 2px rgba(0,0,0,.08);width:100%}}
 th,td{{padding:7px 12px;text-align:left;border-bottom:1px solid #eef1f5;font-size:13.5px}}
 th{{background:#f5f7fa;font-weight:600}} .num{{text-align:right;white-space:nowrap}}
</style></head><body>
<h1>🔧 {_html.escape(d["title"])}</h1>
<div class=sub>Утверждено {_html.escape(d.get("approved",""))} · всего позиций:
 {sum(len(s["items"]) for s in d["sections"])}</div>
{"".join(blocks)}
</body></html>"""


@app.get("/api/usage")
def usage(days: int = 14, limit: int = 100):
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
