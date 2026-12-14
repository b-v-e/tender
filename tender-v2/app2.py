# -*- coding: utf-8 -*-
"""
Тендер-бот v2: веб-чат проверки КП + каталог согласованных расценок.
Цены — только из действующих согласованных КП (tender2.db, собирается из папки тендерного отдела).

Запуск:  uvicorn app2:app --host 0.0.0.0 --port 8302
"""
import asyncio
import datetime as dt
import html as H
import inspect
import io
import json
import os
import re
import sqlite3
import time
import uuid

from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel
from starlette.middleware.base import BaseHTTPMiddleware
from starlette.responses import Response

import compare_db
import etl2
import process2
from etl import map_object, norm_key
from matcher2 import Matcher2, features, fts_queries, similarity
from webutil import UploadError, basic_ok, save_upload

BASE = os.path.dirname(os.path.abspath(__file__))
DB = os.environ.get("TENDER_DB") or next(
    (p for p in (os.path.join(BASE, "tender2.db"), os.path.join(BASE, "data", "tender2.db")) if os.path.exists(p)),
    os.path.join(BASE, "tender2.db"))
UPLOADS = os.path.join(BASE, "uploads")
RESULTS = os.path.join(BASE, "results")
USAGE_DB = os.path.join(BASE, "usage.db")
os.makedirs(UPLOADS, exist_ok=True)
os.makedirs(RESULTS, exist_ok=True)

app = FastAPI(title="Тендер-бот v2")
TENDER_PASS = os.environ.get("TENDER_PASS", "")
STATS_PASS = os.environ.get("STATS_PASS", "")


class BasicAuth(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        is_stats = request.url.path.startswith("/stats") or request.url.path.startswith("/api/usage")
        need = (STATS_PASS or TENDER_PASS) if is_stats else TENDER_PASS
        if need:
            if not basic_ok(request.headers.get("authorization", ""), need):
                realm = "tender-stats" if is_stats else "tender"
                return Response(status_code=401, headers={"WWW-Authenticate": f'Basic realm="{realm}"'})
        return await call_next(request)


app.add_middleware(BasicAuth)
PROGRESS = {}


def db():
    con = sqlite3.connect(DB, check_same_thread=False)
    con.row_factory = sqlite3.Row
    return con


def meta(con, k, default=None):
    r = con.execute("SELECT v FROM meta WHERE k=?", (k,)).fetchone()
    try:
        return json.loads(r[0]) if r else default
    except Exception:
        return r[0] if r else default


def client_ip(request):
    xf = request.headers.get("x-forwarded-for")
    return xf.split(",")[0].strip() if xf else request.client.host


def log_event(kind, request, **detail):
    try:
        con = sqlite3.connect(USAGE_DB)
        con.execute("""CREATE TABLE IF NOT EXISTS log(ts TEXT DEFAULT (datetime('now','localtime')), ip TEXT,
                       kind TEXT, detail TEXT)""")
        con.execute("INSERT INTO log(ip, kind, detail) VALUES(?,?,?)",
                    (client_ip(request), kind, json.dumps(detail, ensure_ascii=False)))
        con.commit()
        con.close()
    except Exception:
        pass


def since_iso(months=12):
    return (dt.date.today() - dt.timedelta(days=int(months * 30.44))).isoformat()


def ru_date(iso):
    if not iso:
        return None
    y, m, d = iso.split("-")
    return f"{d}.{m}.{y}"


# ------------------------------------------------------------------ период и объекты (охват проверки)

RX_RU_DATE = re.compile(r"^\d{2}\.\d{2}\.\d{4}$")


def objects_list():
    """Объекты-источники: только неархивные КП (files.archived=1 — исключены).
    Названия — как папки в базе: часть может обозначать группу объектов, а не отдельный подпроект."""
    con = db()
    rows = con.execute("SELECT object, COUNT(*) FROM files WHERE object<>'' AND IFNULL(archived,0)=0 "
                       "GROUP BY object ORDER BY 2 DESC").fetchall()
    con.close()
    return [{"v": o, "name": process2.object_title(o), "n": n} for o, n in rows]


def parse_ru_date(s):
    """ДД.ММ.ГГГГ → date; None, если формат или календарная дата неверны."""
    s = (s or "").strip()
    if not RX_RU_DATE.match(s):
        return None
    try:
        return dt.datetime.strptime(s, "%d.%m.%Y").date()
    except ValueError:
        return None


def parse_objects(raw):
    """JSON-массив объектов-источников (сырые значения files.object) → список без дублей."""
    try:
        val = json.loads(raw or "[]")
    except Exception:
        return None
    if not isinstance(val, list) or any(not isinstance(x, str) for x in val):
        return None
    out = []
    for x in val:
        x = x.strip()
        if x and x not in out:
            out.append(x)
    return out


def validate_scope(date_from, date_to, objects_raw):
    """Абсолютный период (границы включительно) + объекты-источники из objects_list.
    Никакого «скользящего» периода по умолчанию: обе даты и хотя бы один объект обязательны.
    → (scope|None, error|None)."""
    if not (date_from or "").strip() or not (date_to or "").strip():
        return None, "Укажите обе даты периода в формате ДД.ММ.ГГГГ (границы включительно)."
    d1, d2 = parse_ru_date(date_from), parse_ru_date(date_to)
    if d1 is None or d2 is None:
        return None, "Даты должны быть в формате ДД.ММ.ГГГГ."
    if d1 > d2:
        return None, "Дата начала позже даты окончания."
    objs = parse_objects(objects_raw)
    if objs is None:
        return None, "Некорректный список объектов-источников."
    if not objs:
        return None, "Выберите хотя бы один объект-источник."
    known = {o["v"] for o in objects_list()}
    unknown = [o for o in objs if o not in known]
    if unknown:
        return None, "Неизвестные объекты-источники: " + ", ".join(unknown[:6]) + "."
    return {"date_from": d1.isoformat(), "date_to": d2.isoformat(), "objects": objs}, None


def scope_payload(scope):
    """Охват для ответа/интерфейса: ISO + ДД.ММ.ГГГГ + названия объектов."""
    names = {o["v"]: o["name"] for o in objects_list()}
    return {"date_from": scope["date_from"], "date_to": scope["date_to"],
            "date_from_ru": ru_date(scope["date_from"]), "date_to_ru": ru_date(scope["date_to"]),
            "objects": [{"v": v, "name": names.get(v, v)} for v in scope["objects"]]}


def check_ref_scope(ref_file, scope):
    """Строгий КП-эталон не расширяет охват: его дата и объект обязаны попадать в выбранные."""
    ref_file = (ref_file or "").strip()
    if not ref_file:
        return None, None
    if not ref_file.isdigit():
        return None, "Некорректный идентификатор КП-эталона."
    con = db()
    row = con.execute("SELECT id, fname, object, kp_date, IFNULL(archived,0) AS archived FROM files "
                      "WHERE id = ?", (int(ref_file),)).fetchone()
    con.close()
    if not row:
        return None, "КП-эталон не найден."
    if row["archived"]:
        return None, f"КП-эталон «{row['fname']}» в архиве — исключён из проверки."
    d = (row["kp_date"] or "")[:10]
    if not d or d < scope["date_from"] or d > scope["date_to"]:
        when = ru_date(d) if d else "без даты"
        return None, (f"КП-эталон «{row['fname']}» от {when} вне выбранного периода "
                      f"{ru_date(scope['date_from'])}–{ru_date(scope['date_to'])}.")
    if (row["object"] or "") not in scope["objects"]:
        where = map_object(row["object"]) or row["object"] or "—"
        return None, f"КП-эталон «{row['fname']}» относится к объекту вне выбранных источников ({where})."
    return int(ref_file), None


# ------------------------------------------------------------------ страницы

def page(name):
    with open(os.path.join(BASE, name), encoding="utf-8") as f:
        return f.read()


@app.get("/", response_class=HTMLResponse)
def index():
    return page("index2.html")


@app.get("/catalog", response_class=HTMLResponse)
def catalog_page():
    return page("catalog.html")


@app.get("/api/stats")
def stats():
    try:
        con = db()
        n_files = con.execute("SELECT COUNT(*) FROM files").fetchone()[0]
        n_items = con.execute("SELECT COUNT(*) FROM items").fetchone()[0]
        src = meta(con, "source_updated")
        built = meta(con, "built")
        con.close()
        from matcher import Matcher
        return {"files": n_files, "items": n_items, "updated": ru_date((src or "")[:10]),
                "built": ru_date((built or "")[:10]), "llm": Matcher.llm_status()}
    except Exception as e:
        return {"error": str(e)}


@app.get("/api/progress")
def progress(fid: str):
    return {"p": PROGRESS.get(fid, 0)}


# ------------------------------------------------------------------ проверка КП

def saved_upload(fid):
    if not re.fullmatch(r"[0-9a-f]{10}", fid or ""):
        return None, None
    m = [fn for fn in os.listdir(UPLOADS) if fn.startswith(fid + "_")]
    return (os.path.join(UPLOADS, m[0]), m[0][len(fid) + 1:]) if m else (None, None)


@app.post("/api/sheets")
async def sheets(request: Request, file: UploadFile = File(...)):
    log_event("upload", request, file=file.filename)
    fid = uuid.uuid4().hex[:10]
    try:
        src, _ = await save_upload(file, UPLOADS, fid)
    except UploadError as e:
        return JSONResponse({"ok": False, "error": str(e)}, status_code=422)
    try:
        cands, best = await asyncio.to_thread(process2.list_sheets, src)
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Не удалось разобрать файл: {e}"}, status_code=422)
    if not cands:
        return JSONResponse({"ok": False, "error": "Табличная часть КП не найдена ни на одном листе."},
                            status_code=422)
    objects = objects_list()
    guess, where = await asyncio.to_thread(process2.guess_object, src, best, {o["v"] for o in objects})
    return {"ok": True, "fid": fid, "filename": file.filename, "sheets": cands, "default": best,
            "objects": objects, "object_guess": guess, "object_guess_from": where}


@app.post("/api/compare_upload")
async def compare_upload(request: Request, files: list[UploadFile] = File(...)):
    """КП для сравнения (ранее согласованные): одно или несколько. Проверяем, что в каждом есть
    позиции с ценами; сама база сравнения собирается при проверке."""
    out = []
    for file in files[:compare_db.MAX_COMPARE_FILES]:
        cid = uuid.uuid4().hex[:10]
        try:
            src, name = await save_upload(file, UPLOADS, cid)
        except UploadError as e:
            out.append({"ok": False, "name": file.filename, "error": str(e)})
            continue
        res = await asyncio.to_thread(compare_db.parse, src)
        items = compare_db.priced_items(res)
        if not items:
            out.append({"ok": False, "name": name, "error": compare_db.problem_text(res)})
            continue
        kp_date, _ = etl2.iso_date((res.get("meta") or {}).get("date"), None, name)
        out.append({"ok": True, "cid": cid, "name": name, "n": len(items), "date": ru_date(kp_date)})
    log_event("compare_upload", request, files=[f.get("name") for f in out],
              ok=sum(1 for f in out if f["ok"]))
    return {"ok": any(f["ok"] for f in out), "files": out,
            "error": None if any(f["ok"] for f in out) else "Ни в одном КП для сравнения не найдено позиций с ценами."}


def parse_compare(raw):
    """JSON-массив идентификаторов загруженных КП для сравнения → [(путь, имя)] | None (не задано)."""
    if not (raw or "").strip():
        return None, None
    try:
        ids = json.loads(raw)
    except Exception:
        return None, "Некорректный список КП для сравнения."
    if not isinstance(ids, list) or not ids or not all(isinstance(x, str) for x in ids):
        return None, "Некорректный список КП для сравнения."
    out = []
    for cid in dict.fromkeys(ids):
        src, name = saved_upload(cid)
        if not src:
            return None, "КП для сравнения не найдено, загрузите заново."
        out.append(src)
    if len(out) > compare_db.MAX_COMPARE_FILES:
        return None, f"КП для сравнения — не больше {compare_db.MAX_COMPARE_FILES} файлов."
    return out, None


@app.post("/api/object_guess")
async def object_guess(fid: str = Form(...), sheet: str = Form("")):
    """Объект для выбранного листа (если лист выбрали не тот, что предлагался)."""
    src, _ = saved_upload(fid)
    if not src:
        return JSONResponse({"ok": False, "error": "Файл не найден, загрузите заново."}, status_code=404)
    objects = objects_list()
    guess, where = await asyncio.to_thread(process2.guess_object, src, sheet or None, {o["v"] for o in objects})
    return {"ok": True, "object_guess": guess, "object_guess_from": where}


@app.post("/api/refs")
async def refs(fid: str = Form(...), sheet: str = Form(""), object: str = Form(""),
               date_from: str = Form(""), date_to: str = Form(""), objects: str = Form("")):
    """Похожие согласованные КП — только внутри выбранного периода и объектов-источников
    (для сверки корректировки / следующего этапа)."""
    src, _ = saved_upload(fid)
    if not src:
        return JSONResponse({"ok": False, "error": "Файл не найден, загрузите заново."}, status_code=404)
    scope, err = validate_scope(date_from, date_to, objects)
    if err:
        return JSONResponse({"ok": False, "error": err}, status_code=422)

    def work():
        _sn, _meta, items, _cm = process2.parse_incoming(src, sheet or None)
        sc = {"date_from": scope["date_from"], "date_to": scope["date_to"], "objects": list(scope["objects"])}
        if "scope" in inspect.signature(Matcher2).parameters:
            m = Matcher2(DB, scope=sc)      # новый matcher сужает выборку до охвата до top-K
        else:
            m = Matcher2(DB)                # совместимость со старым matcher — фильтруем ниже
        cand = m.suggest_refs([{"name": it["name"]} for it in items], k=100, min_share=0.3,
                              prefer_object=object or None)
        ids = [r["id"] for r in cand]
        arch = {}
        if ids:
            con = db()
            arch = dict(con.execute(f"SELECT id, IFNULL(archived,0) FROM files "
                                    f"WHERE id IN ({','.join('?' * len(ids))})", ids).fetchall())
            con.close()
        keep = []
        for r in cand:
            d = (r.get("kp_date") or "")[:10]
            if (not arch.get(r["id"], 0) and r.get("object") in scope["objects"]
                    and scope["date_from"] <= d <= scope["date_to"]):
                keep.append(r)
        return keep[:3]
    out = await asyncio.to_thread(work)
    for r in out:
        r["date"] = ru_date(r.get("kp_date"))
        r["object"] = map_object(r.get("object"))
    return {"ok": True, "refs": out, "scope": scope_payload(scope)}


@app.get("/api/files")
def files_search(q: str = "", limit: int = 20, date_from: str = "", date_to: str = "", objects: str = ""):
    """Поиск КП-эталона — только в выбранном периоде и объектах-источниках.
    Отдельный поиск в чате (/api/search) этот охват не использует и не меняется."""
    scope, err = validate_scope(date_from, date_to, objects)
    if err:
        return JSONResponse({"ok": False, "files": [], "error": err}, status_code=422)
    con = db()
    words = [w for w in norm_key(q).split() if len(w) > 1][:6]
    conds, args = [], []
    for w in words:
        conds.append("(lower(fname) LIKE ? OR lower(IFNULL(object,'')) LIKE ? OR lower(IFNULL(razdel,'')) LIKE ? "
                     "OR lower(IFNULL(subpath,'')) LIKE ? OR lower(IFNULL(supplier,'')) LIKE ?)")
        args += [f"%{w}%"] * 5
    conds.append("IFNULL(archived,0)=0")
    conds.append(f"object IN ({','.join('?' * len(scope['objects']))})")
    args += scope["objects"]
    conds.append("kp_date >= ? AND kp_date <= ?")
    args += [scope["date_from"], scope["date_to"]]
    sql = ("SELECT id, fname, object, razdel, kp_date, supplier, n_items FROM files WHERE "
           + " AND ".join(conds) + " ORDER BY kp_date DESC LIMIT ?")
    args.append(max(1, min(int(limit or 20), 50)))
    rows = [dict(r) | {"date": ru_date(r["kp_date"]), "object": map_object(r["object"])}
            for r in con.execute(sql, args)]
    con.close()
    return {"ok": True, "files": rows}


@app.post("/api/estimate")
async def estimate(request: Request, fid: str = Form(...), sheet: str = Form(""), ref_file: str = Form(""),
                   only_smr: str = Form(""), date_from: str = Form(""), date_to: str = Form(""),
                   objects: str = Form(""), object: str = Form(""), compare: str = Form("")):
    src, fname = saved_upload(fid)
    if not src:
        return JSONResponse({"ok": False, "error": "Файл не найден, загрузите заново."}, status_code=404)
    compare_paths, err = parse_compare(compare)
    if err:
        return JSONResponse({"ok": False, "error": err}, status_code=422)
    if compare_paths:
        scope, ref_id = None, None      # охват задают сами загруженные КП
    else:
        scope, err = validate_scope(date_from, date_to, objects)
        if err:
            return JSONResponse({"ok": False, "error": err}, status_code=422)
        ref_id, err = check_ref_scope(ref_file, scope)
        if err:
            return JSONResponse({"ok": False, "error": err}, status_code=422)
    # The reviewed template is configured by the administrator, never by an upload.
    # По умолчанию — .xlsx без макросов: «Принять/Отклонить» выпадающим списком прямо в строке КП.
    # Старый .xlsm с VBA-кнопками — только если явно включён TENDER_XLSM_MACROS=1.
    # Старый VBA-шаблон не проверяет предел при нажатии. Не выдаём его даже
    # при устаревших настройках: решения .xlsx сами проверяют предел в Excel.
    interactive = False
    out_name = re.sub(r"\.(xlsx|xlsm)$", "", fname, flags=re.I) + (" - проверено ботом.xlsm" if interactive else " - проверено ботом.xlsx")
    out = os.path.join(RESULTS, f"{fid}_{out_name}")
    t0 = time.time()
    PROGRESS[fid] = 1
    from tempfile import TemporaryDirectory
    from contextlib import ExitStack
    tmp = ExitStack()
    db_path, compare_info = DB, None
    try:
        if compare_paths:
            db_path = os.path.join(tmp.enter_context(TemporaryDirectory()), "compare.db")
            try:
                compare_info = await asyncio.to_thread(compare_db.build, compare_paths, db_path, DB)
            except compare_db.CompareError as e:
                return JSONResponse({"ok": False, "error": str(e)}, status_code=422)
            scope = {"date_from": compare_info["date_from"], "date_to": compare_info["date_to"],
                     "objects": compare_info["objects"]}
        stage = os.path.join(tmp.enter_context(TemporaryDirectory()), 'review.xlsx') if interactive else out
        res = await asyncio.to_thread(
            process2.annotate_kp, src, db_path, stage, decision_mode=interactive, use_llm=bool(os.environ.get("DEEPSEEK_API_KEY")),
            sheet=sheet or None, ref_file=ref_id, only_smr=only_smr in ("1", "true", "on"),
            progress=lambda p: PROGRESS.__setitem__(fid, p),
            scope={"date_from": scope["date_from"], "date_to": scope["date_to"],
                   "objects": list(scope["objects"])},
            object_pref=None)
        if interactive and res.get('ok'):
            import tender_xlsm
            await asyncio.to_thread(tender_xlsm.make, stage, out, os.path.join(BASE, 'review-assets'))
    except Exception as e:
        return JSONResponse({"ok": False, "error": f"Ошибка обработки: {e}"}, status_code=500)
    finally:
        tmp.close()
        PROGRESS.pop(fid, None)
    if not res.get("ok"):
        return JSONResponse(res, status_code=422)
    res.pop("period_months", None)
    if compare_info:
        res["scope"] = {"date_from": scope["date_from"], "date_to": scope["date_to"],
                        "date_from_ru": ru_date(scope["date_from"]), "date_to_ru": ru_date(scope["date_to"]),
                        "objects": [{"v": o, "name": o} for o in scope["objects"]]}
        res["compare"] = [{"name": f["name"], "date": ru_date(f["kp_date"]) if f["date_found"] else None, "n": f["n"]}
                          for f in compare_info["files"]]
        res["compare_skipped"] = compare_info["skipped"]
    else:
        res["scope"] = scope_payload(scope)
    res["incoming_object"] = process2.object_title(object) if object else None
    res["seconds"] = round(time.time() - t0, 1)
    res["download"] = f"api/download/{fid}_{out_name}"
    res["filename"] = out_name
    log_event("estimate", request, file=fname, sheet=res.get("sheet"), n=res.get("n"), fixed=res.get("fixed"),
              filled=res.get("filled"), low=res.get("low"), old=res.get("old"),
              date_from=scope["date_from"], date_to=scope["date_to"], objects=scope["objects"],
              only_smr=res.get("only_smr"), ref=ref_id, object=res.get("incoming_object"),
              compare=[f["name"] for f in compare_info["files"]] if compare_info else None,
              seconds=res["seconds"])
    return res


@app.get("/api/download/{name}")
def download(name: str):
    path = os.path.join(RESULTS, os.path.basename(name))
    if not os.path.isfile(path):
        return JSONResponse({"error": "файл не найден"}, status_code=404)
    return FileResponse(path, filename=re.sub(r"^[0-9a-f]{10}_", "", name))


# ------------------------------------------------------------------ поиск в чате

class SearchReq(BaseModel):
    q: str
    history: list = []


# разделы-близнецы справочника: без уточнения в вопросе ищем в обоих
RAZDEL_TWINS = [("Кровля здания", "Кровля стилобата", re.compile(r"стилобат|здани", re.I)),
                ("Витражи из алюминиевого профиля", "Витражи из стального профиля", re.compile(r"алюмин|стал", re.I))]


def price_summary(con, key, unit, flt_sql="", flt_args=(), months=12):
    """Последняя согласованная строка, минимум за период и число согласований для (name_key, unit)."""
    rows = con.execute(
        f"""SELECT i.price, i.price_mat, i.price_work, i.kp_date, i.object, i.supplier, i.mark, i.vendor,
                   i.razdel, i.vid, i.tip, f.fname, i.row
            FROM items i JOIN files f ON f.id = i.file_id
            WHERE i.name_key = ? AND IFNULL(i.unit,'') = ?{flt_sql} ORDER BY i.kp_date DESC""",
        (key, unit or "", *flt_args)).fetchall()
    if not rows:
        return None
    last = rows[0]
    since = since_iso(months)
    per = [r["price"] for r in rows if (r["kp_date"] or "") >= since]
    years = {}
    for r in reversed(rows):
        if r["kp_date"]:
            years[r["kp_date"][:4]] = r["price"]
    return {"last": dict(last), "min_period": min(per) if per else None, "n": len(rows),
            "objects": len({r["object"] for r in rows}), "years": years}


@app.post("/api/search")
def search(req: SearchReq, request: Request):
    log_event("search", request, q=req.q)
    m = Matcher2(DB)
    intent = m.search_intent(((req.history or [])[-5:]) + [req.q])
    q = intent.get("query") or req.q
    f, cands = m.candidates(q, None, k=200)
    con = m.con
    flt, args = [], []
    if intent.get("object"):
        objs = [o for (o,) in con.execute("SELECT DISTINCT object FROM files") if o]
        want = norm_key(intent["object"])
        hit = [o for o in objs if want and (want in norm_key(o) or want in norm_key(map_object(o) or ""))]
        if hit:
            flt.append(f" AND i.object IN ({','.join('?' * len(hit))})")
            args += hit
    if intent.get("razdel"):
        rz = [intent["razdel"]]
        text = " ".join(str(x) for x in ((req.history or [])[-5:]) + [req.q])
        for a, b, rx in RAZDEL_TWINS:      # «по кровле» без уточнения — и здания, и стилобата
            if rz[0] in (a, b) and not rx.search(text):
                rz = [a, b]
        flt.append(f" AND i.razdel IN ({','.join('?' * len(rz))})")
        args += rz
    if intent.get("vid"):
        flt.append(" AND i.vid = ?")
        args.append(intent["vid"])
    if intent.get("year"):
        flt.append(" AND i.year = ?")
        args.append(int(intent["year"]))
    if intent.get("date_from"):
        flt.append(" AND i.kp_date >= ?")
        args.append(str(intent["date_from"]))
    flt_sql = "".join(flt)
    rows = []
    for c in cands:
        if c["veto"] and c["sim"] < 70:
            continue
        ps = price_summary(con, c["name_key"], c["unit"], flt_sql, args)
        if not ps:
            continue
        p = ps["last"]["price"]
        if intent.get("price_max") and p > float(intent["price_max"]):
            continue
        if intent.get("price_min") and p < float(intent["price_min"]):
            continue
        rows.append((c, ps))
        if len(rows) >= 60:
            break
    # 7 разных объектов (свежие) + добор по похожести до 12
    rows.sort(key=lambda x: -x[0]["sim"])
    picked, objs = [], set()
    good = [x for x in rows if x[0]["sim"] >= 70] or rows[:15]
    for c, ps in sorted(good, key=lambda x: x[1]["last"]["kp_date"] or "", reverse=True):
        o = ps["last"]["object"]
        if o not in objs:
            objs.add(o)
            picked.append((c, ps))
        if len(picked) >= 7:
            break
    for c, ps in rows:
        if len(picked) >= 12:
            break
        if all(c is not pc for pc, _ in picked):
            picked.append((c, ps))
    out = []
    for c, ps in picked:
        L = ps["last"]
        out.append({"name": c["name"], "unit": c["unit"], "price": L["price"], "mat": L["price_mat"],
                    "rab": L["price_work"], "date": ru_date(L["kp_date"]), "object": map_object(L["object"]),
                    "supplier": L["supplier"], "razdel": L["razdel"], "vid": L["vid"], "tip": L["tip"],
                    "mark": L["mark"], "vendor": L["vendor"], "file": L["fname"], "n": ps["n"],
                    "objects": ps["objects"], "min12": ps["min_period"], "years": ps["years"],
                    "score": round(c["sim"])})
    return {"status": "ok" if out else "none", "results": out, "explain": intent.get("explain"), "query": q}


# ------------------------------------------------------------------ каталог

def cat_filters(year=None, obj=None, razdel=None, vid=None, tip=None, q=None, con=None, alias="c"):
    w, a = [], []
    if year:
        w.append(f"{alias}.year = ?")
        a.append(int(year))
    if obj:
        w.append(f"{alias}.object = ?")
        a.append(obj)
    if razdel:
        w.append(f"{alias}.razdel = ?")
        a.append(razdel)
    if vid:
        w.append(f"{alias}.vid = ?")
        a.append(vid)
    if tip:
        w.append(f"{alias}.tip = ?")
        a.append(tip)
    if q and con is not None:
        keys = set()
        for fq in fts_queries(features(q))[:2]:
            try:
                for (k,) in con.execute("""SELECT n.name_key FROM names_fts JOIN names n ON n.id = names_fts.rowid
                                           WHERE names_fts MATCH ? LIMIT 3000""", (fq,)):
                    keys.add(k)
            except sqlite3.OperationalError:
                pass
            if keys:
                break
        key = norm_key(q)
        if not keys:
            keys = {key}
        con.execute("CREATE TEMP TABLE IF NOT EXISTS qkeys(k TEXT PRIMARY KEY)")
        con.execute("DELETE FROM qkeys")
        con.executemany("INSERT OR IGNORE INTO qkeys VALUES(?)", [(k,) for k in keys])
        w.append(f"{alias}.name_key IN (SELECT k FROM qkeys)")
    return (" WHERE " + " AND ".join(w)) if w else "", a


@app.get("/api/catalog/facets")
def cat_facets():
    con = db()
    years = [r[0] for r in con.execute("SELECT DISTINCT year FROM cat WHERE year IS NOT NULL ORDER BY year DESC")]
    objs = [{"v": r[0], "name": map_object(r[0]) or r[0], "n": r[1]}
            for r in con.execute("SELECT object, SUM(n) FROM cat WHERE object<>'' GROUP BY object ORDER BY 2 DESC")]
    vidy = meta(con, "vidy", {}) or {}
    con.close()
    tax = [{"name": r["name"], "group": r["group"], "vidy": [v["name"] for v in r["vidy"]]}
           for r in (vidy.get("razdely") or [])]
    return {"years": years, "objects": objs, "taxonomy": tax, "tipy": list((vidy.get("tipy") or {}).keys())}


@app.get("/api/catalog/tree")
def cat_tree(year: str = "", object: str = "", tip: str = "", q: str = ""):
    con = db()
    where, args = cat_filters(year, object, None, None, tip, q, con)
    rows = con.execute(f"""SELECT razdel, vid, COUNT(DISTINCT name_key || '|' || unit) names, SUM(n) rows
                           FROM cat c{where} GROUP BY razdel, vid""", args).fetchall()
    con.close()
    out = {}
    for r in rows:
        d = out.setdefault(r["razdel"] or "(без раздела)", {"names": 0, "rows": 0, "vidy": {}})
        d["names"] += r["names"]
        d["rows"] += r["rows"]
        d["vidy"][r["vid"] or "(не определён)"] = {"names": r["names"], "rows": r["rows"]}
    return {"tree": out}


def cat_query(con, year, obj, razdel, vid, tip, q, sort, limit, offset):
    where, args = cat_filters(year, obj, razdel, vid, tip, q, con)
    order = {"n": "n DESC", "name": "name_key", "date": "dlast DESC", "price": "pmin"}.get(sort, "n DESC")
    total = con.execute(f"SELECT COUNT(*) FROM (SELECT 1 FROM cat c{where} GROUP BY name_key, unit)", args).fetchone()[0]
    rows = con.execute(f"""SELECT name_key, unit, SUM(n) n, COUNT(DISTINCT object) nobj, MIN(pmin) pmin, MAX(dlast) dlast
                           FROM cat c{where} GROUP BY name_key, unit ORDER BY {order} LIMIT ? OFFSET ?""",
                       args + [limit, offset]).fetchall()
    # те же фильтры — для строк items
    iw, ia = [], []
    for col, v in (("year", int(year) if year else None), ("object", obj), ("razdel", razdel), ("vid", vid),
                   ("tip", tip)):
        if v:
            iw.append(f" AND IFNULL(i.{col}, '') = ?" if col != "year" else " AND i.year = ?")
            ia.append(v)
    flt_sql = "".join(iw)
    out = []
    for r in rows:
        ps = price_summary(con, r["name_key"], r["unit"], flt_sql, ia)
        if not ps:
            continue
        L = ps["last"]
        nm = con.execute("SELECT name FROM names WHERE name_key=? AND IFNULL(unit,'')=?",
                         (r["name_key"], r["unit"])).fetchone()
        out.append({"key": r["name_key"], "unit": r["unit"], "name": nm[0] if nm else r["name_key"],
                    "n": r["n"], "objects": r["nobj"], "price": L["price"], "mat": L["price_mat"],
                    "rab": L["price_work"], "date": ru_date(L["kp_date"]), "object": map_object(L["object"]),
                    "supplier": L["supplier"], "razdel": L["razdel"], "vid": L["vid"], "tip": L["tip"],
                    "min12": ps["min_period"], "years": ps["years"], "file": L["fname"]})
    return total, out


@app.get("/api/catalog/items")
def cat_items(year: str = "", object: str = "", razdel: str = "", vid: str = "", tip: str = "", q: str = "",
              sort: str = "n", page: int = 0, size: int = 50):
    con = db()
    total, rows = cat_query(con, year, object, razdel, vid, tip, q, sort, min(size, 200), page * size)
    con.close()
    return {"total": total, "rows": rows, "since": ru_date(since_iso())}


@app.get("/api/catalog/detail")
def cat_detail(key: str, unit: str = ""):
    con = db()
    rows = [dict(r) | {"date": ru_date(r["kp_date"]), "object": map_object(r["object"])} for r in con.execute(
        """SELECT i.price, i.price_mat, i.price_work, i.qty, i.kp_date, i.object, i.supplier, i.mark, i.vendor,
                  i.name, i.razdel, i.vid, f.fname, i.row, f.subpath
           FROM items i JOIN files f ON f.id = i.file_id
           WHERE i.name_key = ? AND IFNULL(i.unit,'') = ? ORDER BY i.kp_date DESC LIMIT 300""", (key, unit))]
    con.close()
    return {"rows": rows}


@app.get("/api/catalog/export")
def cat_export(request: Request, year: str = "", object: str = "", razdel: str = "", vid: str = "", tip: str = "",
               q: str = "", sort: str = "n"):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    log_event("catalog_export", request, year=year, object=object, razdel=razdel, vid=vid, tip=tip, q=q)
    con = db()
    total, rows = cat_query(con, year, object, razdel, vid, tip, q, sort, 20000, 0)
    con.close()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Каталог расценок"
    years = sorted({y for r in rows for y in r["years"]})
    head = ["Раздел", "Вид работ", "Тип", "Наименование", "Ед.", f"Мин. за 12 мес. (с {ru_date(since_iso())})",
            "Последняя цена", "Материалы", "Работа", "Дата", "Объект", "Подрядчик", "Согласований", "Объектов"] + \
           [f"{y} (последняя)" for y in years] + ["Файл"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF5")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append([r["razdel"], r["vid"], r["tip"], r["name"], r["unit"], r["min12"], r["price"], r["mat"], r["rab"],
                   r["date"], r["object"], r["supplier"], r["n"], r["objects"]] +
                  [r["years"].get(y) for y in years] + [r["file"]])
    widths = [20, 26, 12, 60, 8, 14, 13, 12, 12, 11, 16, 24, 9, 9] + [12] * len(years) + [40]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width = w
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = ws.dimensions
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    name = "Каталог согласованных расценок" + (f" - {razdel}" if razdel else "") + (f" - {vid}" if vid else "") + ".xlsx"
    from urllib.parse import quote
    return StreamingResponse(buf, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"})


# ------------------------------------------------------------------ справочник

@app.get("/spravochnik", response_class=HTMLResponse)
@app.get("/worktypes", response_class=HTMLResponse)
def spravochnik():
    con = db()
    vidy = meta(con, "vidy", {}) or {}
    cnt = {}
    for r in con.execute("SELECT razdel, vid, COUNT(DISTINCT name_key||'|'||unit), SUM(n) FROM cat GROUP BY 1, 2"):
        cnt[(r[0], r[1])] = (r[2], r[3])
    con.close()
    blocks, group = [], None
    for rz in vidy.get("razdely", []):
        if rz["group"] != group:
            group = rz["group"]
            blocks.append(f"<h2>{H.escape(group)}</h2>")
        total = sum(cnt.get((rz["name"], v["name"]), (0, 0))[0] for v in rz["vidy"])
        rows = "".join(
            f"<tr><td>{H.escape(v['name'])}</td><td class=dim>{H.escape(v.get('hint') or '')}</td>"
            f"<td class=num>{cnt.get((rz['name'], v['name']), (0, 0))[0]:,}</td>"
            f"<td class=num>{cnt.get((rz['name'], v['name']), (0, 0))[1]:,}</td></tr>".replace(",", " ")
            for v in rz["vidy"])
        blocks.append(f"<details><summary><b>{H.escape(rz['name'])}</b> <span class=dim>— "
                      f"{H.escape(rz.get('full') or '')} · {total:,} наименований</span></summary>".replace(",", " ")
                      + f"<table><tr><th>Вид работ</th><th>Что входит</th><th>Наименований</th><th>Согласований</th>"
                        f"</tr>{rows}</table></details>")
    tipy = "".join(f"<li><b>{H.escape(k)}</b> — {H.escape(v)}</li>" for k, v in (vidy.get("tipy") or {}).items())
    return f"""<!DOCTYPE html><html lang=ru><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>Справочник видов работ</title><style>
body{{font:14px/1.55 -apple-system,'Segoe UI',sans-serif;background:#e7ebf0;margin:0;padding:24px;max-width:1200px}}
h1{{font-size:20px}} h2{{font-size:15px;margin:26px 0 8px;color:#3390ec}}
details{{background:#fff;border-radius:10px;margin:6px 0;box-shadow:0 1px 2px rgba(0,0,0,.08);padding:10px 14px}}
summary{{cursor:pointer}} table{{border-collapse:collapse;width:100%;margin-top:8px}}
th,td{{padding:6px 10px;text-align:left;border-bottom:1px solid #eef1f5;font-size:13.5px;vertical-align:top}}
th{{background:#f5f7fa}} .num{{text-align:right;white-space:nowrap}} .dim{{color:#707579}}
ul{{background:#fff;border-radius:10px;padding:12px 12px 12px 32px}} a{{color:#3390ec}}
</style></head><body><h1>🏗️ Справочник: разделы → виды работ</h1>
<p class=dim>Каждая позиция согласованных КП отнесена к разделу и виду работ, отдельно — тип позиции.
<a href="catalog">Открыть каталог расценок →</a></p>
<ul>{tipy}</ul>{''.join(blocks)}</body></html>"""


# ------------------------------------------------------------------ статистика

@app.get("/stats", response_class=HTMLResponse)
def stats_page(days: int = 14, limit: int = 200):
    try:
        con = sqlite3.connect(USAGE_DB)
        con.row_factory = sqlite3.Row
        daily = con.execute("""SELECT date(ts) d, COUNT(DISTINCT ip) uniq, COUNT(*) ev, SUM(kind='estimate') est,
                               SUM(kind='search') srch, SUM(kind='catalog_export') exp
                               FROM log WHERE ts >= datetime('now', ?) GROUP BY d ORDER BY d DESC""",
                            (f"-{days} days",)).fetchall()
        last = con.execute("SELECT ts, ip, kind, detail FROM log ORDER BY rowid DESC LIMIT ?", (limit,)).fetchall()
        con.close()
    except Exception as e:
        return f"<pre>нет данных: {H.escape(str(e))}</pre>"
    rd = "".join(f"<tr><td>{r['d']}</td><td>{r['uniq']}</td><td>{r['ev']}</td><td>{r['est'] or 0}</td>"
                 f"<td>{r['srch'] or 0}</td><td>{r['exp'] or 0}</td></tr>" for r in daily)
    rl = "".join(f"<tr><td class=dim>{r['ts']}</td><td>{r['ip']}</td><td>{H.escape(r['kind'])}</td>"
                 f"<td>{H.escape((r['detail'] or '')[:300])}</td></tr>" for r in last)
    return f"""<!DOCTYPE html><html lang=ru><head><meta charset=utf-8><title>Тендер-бот · статистика</title><style>
body{{font:14px/1.5 -apple-system,'Segoe UI',sans-serif;background:#e7ebf0;margin:0;padding:24px}}
table{{background:#fff;border-collapse:collapse;border-radius:10px;width:100%;max-width:1200px}}
th,td{{padding:7px 12px;text-align:left;border-bottom:1px solid #eef1f5;font-size:13.5px}} .dim{{color:#707579}}
</style></head><body><h1>📊 Тендер-бот — использование</h1>
<table><tr><th>Дата</th><th>Уник. IP</th><th>Событий</th><th>Проверок КП</th><th>Поисков</th><th>Выгрузок каталога</th></tr>{rd}</table>
<h2>Последние события</h2><table><tr><th>Время</th><th>IP</th><th>Тип</th><th>Детали</th></tr>{rl}</table></body></html>"""


@app.get("/api/usage")
def usage(days: int = 7, limit: int = 100):
    try:
        con = sqlite3.connect(USAGE_DB)
        con.row_factory = sqlite3.Row
        daily = [dict(r) for r in con.execute("""SELECT date(ts) d, COUNT(DISTINCT ip) uniq_ips, COUNT(*) events
                                                 FROM log WHERE ts >= datetime('now', ?) GROUP BY d ORDER BY d DESC""",
                                              (f"-{days} days",))]
        last = [dict(r) for r in con.execute("SELECT ts, ip, kind, detail FROM log ORDER BY rowid DESC LIMIT ?",
                                             (limit,))]
        con.close()
        return {"daily": daily, "last": last}
    except Exception as e:
        return {"error": str(e)}
