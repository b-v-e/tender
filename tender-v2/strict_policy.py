# -*- coding: utf-8 -*-
"""
Строгая проверка КП (v2) — правила без «скользящего» периода и без правки цен.

Модуль намеренно ничего не пишет в базу и не меняет книгу. Он отвечает на вопросы:
  * какие строки согласованных КП реально попадают в ФИКСИРОВАННЫЙ охват
    (обе границы дат включительно, только выбранные объекты, только неархивные файлы);
  * совпадает ли цена позиции с единственной сопоставимой ценой охвата;
  * что именно написано в «Обосновании стоимости» и находится ли этот источник
    независимо (точное имя файла/листа, без «похожих» подстановок);
  * какие варианты показать человеку, если позиция спорная, близкая или особенная.

Статусы только консервативные:
  «Подтверждена»                   — ровно одна сопоставимая цена, она равна цене КП;
  «Цена отличается»                — ровно одна сопоставимая цена, но она другая;
  «Требует решения»                — несколько цен, близкая позиция, особые условия,
                                     неоднозначный/ненайденный источник, нет цены;
  «Нет аналога в выбранном диапазоне» — в охвате нет строк для позиции.

Минимум по охвату НЕ выбирается и НЕ подставляется: при нескольких ценах
reference_price = None, а все строки показываются как варианты.
"""
from __future__ import annotations

import datetime as dt
import os
import re
import sqlite3
import unicodedata
from collections import defaultdict
from urllib.parse import quote

from etl import norm_key, norm_text, norm_unit

STATE_CONFIRMED = "Подтверждена"
STATE_DIFFERS = "Цена отличается"
STATE_REVIEW = "Требует решения"
STATE_NONE = "Нет аналога в выбранном диапазоне"

PRICE_EPS = 0.009
MAX_OPTIONS = 12
MAX_SIMILAR = 3


class ScopeError(ValueError):
    """Некорректный охват: даты, объекты или пустой список."""


# ------------------------------------------------------------------ базовые форматтеры

def fmt_price(p):
    if p is None:
        return "—"
    try:
        s = f"{float(p):,.2f}".replace(",", " ")
    except (TypeError, ValueError):
        return "—"
    return s[:-3] if s.endswith(".00") else s


def fmt_num(v):
    if v is None:
        return "—"
    try:
        v = float(v)
    except (TypeError, ValueError):
        return "—"
    return fmt_price(v)


def human_date(iso):
    s = str(iso or "")[:10]
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", s)
    if not m:
        return "без даты"
    y, mo, d = m.groups()
    return f"{d}.{mo}.{y}"


def display_object(raw):
    """«4. Орехово» → «Орехово»; сырой ID при этом сохраняется отдельно."""
    s = (raw or "").strip()
    return re.sub(r"^\d+\.\s*", "", s).strip() or (s or "—")


def parse_iso_date(value, field="дата"):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    s = str(value or "").strip()
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?:[T ].*)?", s)
    if not m:
        raise ScopeError(f"{field}: ожидается ISO-дата ГГГГ-ММ-ДД, получено «{s or '—'}».")
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        raise ScopeError(f"{field}: некорректная календарная дата «{s}».")


# ------------------------------------------------------------------ охват

def open_ro(db_path):
    """Только чтение: гарантия, что строгая проверка не пишет в рабочую базу."""
    p = os.path.abspath(db_path)
    con = sqlite3.connect("file:%s?mode=ro" % quote(p, safe="/:"), uri=True)
    con.row_factory = sqlite3.Row
    return con


def normalize_scope(scope, db_path):
    """Проверить и канонизировать охват. Объекты — сырые значения files.object, без маппинга."""
    if not isinstance(scope, dict):
        raise ScopeError("Охват не задан: нужны date_from, date_to и objects.")
    d1 = parse_iso_date(scope.get("date_from"), "date_from")
    d2 = parse_iso_date(scope.get("date_to"), "date_to")
    if d1 > d2:
        raise ScopeError("Начало периода позже окончания.")
    raw_objects = scope.get("objects")
    if not isinstance(raw_objects, (list, tuple)) or not raw_objects:
        raise ScopeError("Выберите хотя бы один объект-источник.")
    objects = []
    for o in raw_objects:
        if not isinstance(o, str) or not o.strip():
            raise ScopeError("Идентификаторы объектов должны быть непустыми строками.")
        o = o.strip()
        if o not in objects:
            objects.append(o)
    con = open_ro(db_path)
    try:
        known = {r[0] for r in con.execute(
            "SELECT DISTINCT object FROM files WHERE object IS NOT NULL AND object<>''")}
    finally:
        con.close()
    unknown = [o for o in objects if o not in known]
    if unknown:
        raise ScopeError("Неизвестные объекты-источники: " + ", ".join(unknown[:6]) + ".")
    return {"date_from": d1.isoformat(), "date_to": d2.isoformat(), "objects": tuple(objects)}


def scope_payload(scope):
    return {
        "date_from": scope["date_from"],
        "date_to": scope["date_to"],
        "date_from_ru": human_date(scope["date_from"]),
        "date_to_ru": human_date(scope["date_to"]),
        "period_ru": f"{human_date(scope['date_from'])}–{human_date(scope['date_to'])}",
        "objects": [{"id": o, "name": display_object(o)} for o in scope["objects"]],
        "objects_names": [display_object(o) for o in scope["objects"]],
    }


def file_in_scope(f, scope):
    if f.get("archived"):
        return False
    d = str(f.get("kp_date") or "")[:10]
    if not d or not (scope["date_from"] <= d <= scope["date_to"]):
        return False
    return (f.get("object") or "") in scope["objects"]


def resolve_ref_file(con, ref_file, scope):
    """Явно выбранный КП-эталон: он обязан существовать, быть неархивным и входить в охват.

    Возвращает dict файла. Любое несоответствие — ScopeError (fail closed): подменять
    эталон общим поиском по охвату запрещено.
    """
    try:
        fid = int(ref_file)
    except (TypeError, ValueError):
        raise ScopeError(f"КП-эталон: ожидается идентификатор файла, получено «{ref_file}».")
    row = con.execute(
        "SELECT id, fname, path, object, kp_date, stem, IFNULL(archived,0) AS archived, "
        "razdel, supplier FROM files WHERE id = ?", (fid,)).fetchone()
    if row is None:
        raise ScopeError(f"КП-эталон (ID: {fid}) не найден в базе.")
    f = dict(row)
    if f.get("archived"):
        raise ScopeError(f"КП-эталон «{f.get('fname')}» архивный — выберите действующий файл.")
    if not file_in_scope(f, scope):
        raise ScopeError(
            f"КП-эталон «{f.get('fname')}» вне охвата "
            f"({human_date(f.get('kp_date'))}, {display_object(f.get('object'))}): "
            "проверка по другим источникам не выполняется.")
    return f


# ------------------------------------------------------------------ индекс документов

def norm_doc(name):
    """Нормализация имени документа для ТОЧНОГО сравнения. Без синонимов и догадок."""
    s = unicodedata.normalize("NFKC", str(name or "")).casefold().replace("ё", "е")
    s = s.replace("\\", "/")
    s = s.rsplit("/", 1)[-1]
    s = re.sub(r"\.(xlsx|xlsm|xls|pdf|docx?|txt|ods)$", "", s.strip(), flags=re.I)
    s = re.sub(r"[«»\"'`]", "", s)
    s = re.sub(r"[^0-9a-zа-я]+", " ", s)
    return " ".join(s.split())


DOC_EXTS = {"xlsx", "xlsm", "xls", "pdf", "doc", "docx", "txt", "ods"}


def doc_ext(name):
    m = re.search(r"\.([a-z0-9]{2,5})\s*$", str(name or "").strip(), re.I)
    return m.group(1).lower() if m and m.group(1).lower() in DOC_EXTS else None


class FileIndex:
    """Все файлы базы; точный поиск по fname/stem. Архив и охват проверяются отдельно."""

    def __init__(self, con):
        self.files = [dict(r) for r in con.execute(
            "SELECT id, fname, path, object, kp_date, stem, IFNULL(archived,0) AS archived, "
            "razdel, supplier FROM files")]
        self.by_name = defaultdict(list)
        for f in self.files:
            seen = set()
            for n in (norm_doc(f.get("fname")), norm_doc(f.get("stem"))):
                if n and n not in seen:
                    seen.add(n)
                    self.by_name[n].append(f)

    def lookup(self, name):
        n = norm_doc(name)
        if not n:
            return []
        out, ids = [], set()
        for f in self.by_name.get(n, []):
            if f["id"] not in ids:
                ids.add(f["id"])
                out.append(f)
        return out


# ------------------------------------------------------------------ строки охвата

def _key_pairs(keys):
    out, seen = [], set()
    for k, u in keys or []:
        if not k:
            continue
        pair = (k, u or "")
        if pair not in seen:
            seen.add(pair)
            out.append(pair)
    return out


def fetch_rows(con, keys, scope, only_file=None):
    """Строки items, строго попадающие в охват. Требуются файл/лист/строка/дата/объект.

    only_file — явно выбранный КП-эталон: ищем ТОЛЬКО в этом файле и никогда не
    откатываемся к остальным файлам охвата.
    """
    pairs = _key_pairs(keys)
    if not pairs:
        return []
    rows = []
    file_id = None
    if only_file is not None:
        try:
            file_id = int(only_file)
        except (TypeError, ValueError):
            return []
    for start in range(0, len(pairs), 200):
        part = pairs[start:start + 200]
        where = " OR ".join("(i.name_key = ? AND IFNULL(i.unit,'') = ?)" for _ in part)
        args = [x for k, u in part for x in (k, u)]
        args += [scope["date_from"], scope["date_to"]]
        args += list(scope["objects"])          # f.object — файл обязан быть в охвате
        file_sql = ""
        if file_id is not None:
            file_sql = " AND f.id = ?"
            args += [file_id]
        sql = f"""
            SELECT i.id, i.file_id, i.sheet, i.row, i.section, i.name, i.name_key, i.unit, i.qty,
                   i.price, i.price_mat, i.price_work, i.total,
                   COALESCE(NULLIF(f.kp_date,''), i.kp_date) AS kp_date,
                   COALESCE(NULLIF(f.object,''), i.object) AS object,
                   i.razdel, i.vid, i.supplier,
                   f.fname, f.path, f.stem, IFNULL(f.archived,0) AS archived
            FROM items i JOIN files f ON f.id = i.file_id
            WHERE ({where})
              AND substr(COALESCE(NULLIF(f.kp_date,''), i.kp_date), 1, 10) >= ?
              AND substr(COALESCE(NULLIF(f.kp_date,''), i.kp_date), 1, 10) <= ?
              AND f.object IN ({','.join('?' * len(scope['objects']))})
              AND IFNULL(f.archived,0) = 0
              AND i.price IS NOT NULL AND i.price > 0
              AND i.sheet IS NOT NULL AND i.sheet <> '' AND i.row > 0{file_sql}
        """
        rows.extend(dict(r) for r in con.execute(sql, args))
    out, seen = [], set()
    for r in rows:
        if r["id"] in seen:
            continue
        seen.add(r["id"])
        if file_in_scope(r, scope):
            out.append(r)
    out.sort(key=lambda r: (str(r.get("kp_date") or ""), r.get("id") or 0), reverse=True)
    return out


def fetch_file_items(con, file_id, scope):
    rows = [dict(r) for r in con.execute("""
        SELECT i.id, i.file_id, i.sheet, i.row, i.section, i.name, i.name_key, i.unit, i.qty,
               i.price, i.price_mat, i.price_work, i.total,
               COALESCE(NULLIF(f.kp_date,''), i.kp_date) AS kp_date,
               COALESCE(NULLIF(f.object,''), i.object) AS object,
               i.razdel, i.vid, i.supplier,
               f.fname, f.path, f.stem, IFNULL(f.archived,0) AS archived
        FROM items i JOIN files f ON f.id = i.file_id
        WHERE i.file_id = ? AND i.price IS NOT NULL AND i.price > 0
          AND i.sheet IS NOT NULL AND i.sheet <> '' AND i.row > 0
    """, (file_id,))]
    return [r for r in rows if file_in_scope(r, scope)]


def _price_signature(row):
    """Подпись цены строки: итог + компоненты. Нужна, чтобы ни один вариант
    с иной ценой/разбивкой не потерялся при ограничении списка."""
    sig = []
    for key in ("price", "price_mat", "price_work"):
        v = row.get(key)
        if v is None:
            sig.append(None)
            continue
        try:
            sig.append(round(float(v), 2))
        except (TypeError, ValueError):
            sig.append(None)
    return tuple(sig)


def select_diverse(rows, limit=MAX_OPTIONS):
    """Взять строки так, чтобы в срез попал хотя бы один представитель КАЖДОЙ
    встреченной цены/разбивки, и только потом добирать остальные.

    Ограничение списка вариантов не должно прятать конфликтующую цену: при
    лимите 12 и двух ценах в срез попадут обе, даже если конфликтная строка
    стоит последней по дате.
    """
    rows = list(rows or [])
    if limit is None or limit <= 0:
        return rows
    out, seen = [], set()
    for r in rows:
        sig = _price_signature(r)
        if sig in seen:
            continue
        seen.add(sig)
        out.append(r)
        if len(out) >= limit:
            return out
    for r in rows:
        if r in out:
            continue
        out.append(r)
        if len(out) >= limit:
            break
    return out


def options_from_rows(rows, role="охват", limit=MAX_OPTIONS):
    out = []
    for r in select_diverse(rows, limit):
        out.append({
            "role": role,
            "file": r.get("fname") or "—",
            "path": r.get("path") or "",
            "sheet": r.get("sheet") or "—",
            "row": r.get("row"),
            "date": str(r.get("kp_date") or "")[:10] or None,
            "date_ru": human_date(r.get("kp_date")),
            "object": r.get("object") or "",
            "object_name": display_object(r.get("object")),
            "name": r.get("name") or "",
            "unit": r.get("unit") or "",
            "qty": r.get("qty"),
            "price": r.get("price"),
            "price_mat": r.get("price_mat"),
            "price_work": r.get("price_work"),
            "supplier": r.get("supplier") or "",
        })
    return out


def option_text(o):
    parts = [f"{fmt_price(o.get('price'))} ₽/{o.get('unit') or 'ед.'}"]
    comp = []
    if o.get("price_mat") is not None:
        comp.append(f"мат. {fmt_price(o.get('price_mat'))}")
    if o.get("price_work") is not None:
        comp.append(f"раб. {fmt_price(o.get('price_work'))}")
    if comp:
        parts.append("(" + ", ".join(comp) + ")")
    where = f"«{o.get('file') or '—'}», лист «{o.get('sheet') or '—'}», строка {o.get('row') or '—'}"
    tail = f"{o.get('date_ru') or 'без даты'}, {o.get('object_name') or '—'}"
    if o.get("role") and o["role"] != "охват":
        tail += f", {o['role']}"
    name = str(o.get("name") or "").strip()
    prefix = f"«{name[:110]}» — " if name else ""
    return prefix + " ".join(parts) + f" — {where}, {tail}"


# ------------------------------------------------------------------ особые условия

SPECIAL_RX = [
    ("НДС", re.compile(r"(?<![а-яa-z])(?:(?:без|с|включая|в\s*т\.?\s*ч\.?)\s*ндс|ндс\s*\d+)", re.I)),
    ("учёт материалов", re.compile(
        r"(?:с\s+(?:учетом\s+)?(?:стоимости\s+)?материал\w*|без\s+(?:учета\s+)?(?:стоимости\s+)?материал\w*|"
        r"с\s+материалами|без\s+материалов)", re.I)),
    ("учёт монтажа", re.compile(r"(?:с\s+монтажом|без\s+монтажа|с\s+установкой|без\s+установки)", re.I)),
    ("доставка", re.compile(r"(?:с\s+доставкой|без\s+доставки|доставка\s+включена|франко)", re.I)),
    ("коэффициент/условия", re.compile(
        r"с\s+учетом\s+(?:коэффициент\w*|стеснен\w*|услови\w*|затрат\w*)|стесненн\w*\s+услови", re.I)),
    ("под ключ", re.compile(r"под\s+ключ", re.I)),
]


def detect_special(name):
    s = str(name or "").lower().replace("ё", "е")
    return [label for label, rx in SPECIAL_RX if rx.search(s)]


def _special_state(item_name, ref_rows):
    """Особые условия в наименовании всегда требуют решения: имя — не структурированный договор,
    даже дословное совпадение не подтверждает НДС/материалы/монтаж/доставку."""
    inp = set(detect_special(item_name))
    if not inp:
        return False, []
    return True, sorted(inp)


# ------------------------------------------------------------------ сравнение цен

def unique_values(rows, field):
    vals = set()
    for r in rows:
        v = r.get(field)
        if v is None:
            return None
        try:
            vals.add(round(float(v), 2))
        except (TypeError, ValueError):
            return None
    return sorted(vals)


def _unit_problem(rows, where="охвате"):
    units = {str(r.get("unit") or "") for r in rows if r.get("unit")}
    if any(not str(r.get("unit") or "").strip() for r in rows):
        return (STATE_REVIEW,
                f"В {where} у части строк не указана единица измерения; цена не подтверждается.",
                None, {"disputed": True})
    if len(units) > 1:
        return (STATE_REVIEW,
                f"В {where} совпадение по наименованию с разными единицами измерения "
                f"({', '.join(sorted(units))}); цена не подтверждается.",
                None, {"disputed": True})
    return None


def _compare_work(inp, rows, where="охвате"):
    """Сравнение ТОЛЬКО стоимости работ (режим «только СМР»). Материалы и итог
    за единицу не используются. Нет разбивки хотя бы с одной стороны — fail closed."""
    problem = _unit_problem(rows, where=where)
    if problem:
        return problem
    works = unique_values(rows, "price_work")
    if works is None:
        return (STATE_REVIEW,
                f"В {where} не выделена стоимость работ (нет разбивки) — "
                "в режиме «только СМР» подтверждение невозможно.",
                None, {"disputed": True, "no_breakdown": True})
    if not works:
        return (STATE_REVIEW, f"В {where} нет корректной стоимости работ.",
                None, {"disputed": True, "no_breakdown": True})
    if len(works) > 1:
        shown = ", ".join(fmt_price(x) for x in works[:6])
        return (STATE_REVIEW,
                f"В {where} {len(works)} разные стоимости работ ({shown}); "
                "минимум не применяется.", None, {"disputed": True})
    ref = works[0]
    if inp.get("work") is None:
        return (STATE_REVIEW,
                "В КП не выделена стоимость работ (нет разбивки) — в режиме «только СМР» "
                f"цена не проверяется; работа в источнике {fmt_price(ref)} не подставляется.",
                ref, {"disputed": True, "no_breakdown": True})
    cur = float(inp["work"])
    if abs(cur - ref) <= PRICE_EPS:
        return (STATE_CONFIRMED,
                f"Стоимость работ {fmt_price(ref)} совпадает с ценой работ КП "
                "(итог за единицу и материалы не используются).", ref, {})
    dev = (cur / ref - 1) * 100 if ref else 0
    return (STATE_DIFFERS,
            f"Стоимость работ: в охвате {fmt_price(ref)} ₽/{rows[0].get('unit') or 'ед.'}, "
            f"в КП {fmt_price(cur)} ({dev:+.1f}%). Цена КП не изменяется.",
            ref, {"disputed": True})


def compare_incoming(inp, rows, only_smr=False):
    """→ (state, basis_text, reference_price, flags). Минимум не выбирается."""
    if not rows:
        return STATE_NONE, "В выбранном охвате строк для позиции нет.", None, {"no_analogue": True}
    problem = _unit_problem(rows)
    if problem:
        return problem
    if only_smr:
        return _compare_work(inp, rows)
    totals = unique_values(rows, "price")
    if not totals:
        return STATE_REVIEW, "В охвате нет корректной цены.", None, {"disputed": True}
    if len(totals) > 1:
        shown = ", ".join(fmt_price(x) for x in totals[:6])
        return (STATE_REVIEW,
                f"В охвате {len(totals)} разные цены ({shown}); минимум не применяется.",
                None, {"disputed": True})
    ref = totals[0]
    if inp.get("price") is None:
        return (STATE_REVIEW,
                f"Цена в КП не указана; единственная цена охвата {fmt_price(ref)} ₽/"
                f"{rows[0].get('unit') or 'ед.'} — не подставляется.",
                ref, {"disputed": True})
    cur = float(inp["price"])
    if abs(cur - ref) <= PRICE_EPS:
        mats = unique_values(rows, "price_mat")
        works = unique_values(rows, "price_work")
        if (mats is not None and len(mats) > 1) or (works is not None and len(works) > 1):
            return (STATE_REVIEW,
                    "Итог в охвате совпадает, но разбивка материалов/работы различается; "
                    "минимум/разбивка не применяются.", None, {"disputed": True})
        # Если КП требует разбивку, а в источнике соответствующего компонента нет,
        # итог сам по себе её НЕ подтверждает (fail closed).
        if inp.get("mat") is not None:
            if mats is None:
                return (STATE_REVIEW,
                        f"Итог совпадает ({fmt_price(ref)}), но в охвате не выделены материалы — "
                        "стоимость материалов не подтверждается.", ref, {"disputed": True})
            if mats and abs(inp["mat"] - mats[0]) > PRICE_EPS:
                return (STATE_DIFFERS,
                        f"Итог совпадает ({fmt_price(ref)}), но материалы: в КП {fmt_price(inp['mat'])}, "
                        f"в охвате {fmt_price(mats[0])}.", ref, {"disputed": True})
        if inp.get("work") is not None:
            if works is None:
                return (STATE_REVIEW,
                        f"Итог совпадает ({fmt_price(ref)}), но в охвате не выделена работа — "
                        "стоимость работ не подтверждается.", ref, {"disputed": True})
            if works and abs(inp["work"] - works[0]) > PRICE_EPS:
                return (STATE_DIFFERS,
                        f"Итог совпадает ({fmt_price(ref)}), но работа: в КП {fmt_price(inp['work'])}, "
                        f"в охвате {fmt_price(works[0])}.", ref, {"disputed": True})
        return STATE_CONFIRMED, f"Единственная цена охвата {fmt_price(ref)} совпадает с ценой КП.", ref, {}
    dev = (cur / ref - 1) * 100 if ref else 0
    return (STATE_DIFFERS,
            f"В охвате {fmt_price(ref)} ₽/{rows[0].get('unit') or 'ед.'}, в КП {fmt_price(cur)} "
            f"({dev:+.1f}%). Цена КП не изменяется.",
            ref, {"disputed": True})


def incoming_from_item(item, labels):
    """Цена КП и её компоненты. Формулы/пустые ячейки не вычисляются и не меняются."""
    price = item.get("price")
    mat = work = None
    parts = item.get("parts") or []
    if parts:
        try:
            import etl2
            p, mat, work = etl2.unit_price(parts, labels)
            if price is None and p is not None:
                price = p
        except Exception:
            mat = work = None
    return {"price": price, "mat": mat, "work": work,
            "has_split": mat is not None or work is not None}


# ------------------------------------------------------------------ «Обоснование стоимости»

RX_BASIS_HDR = re.compile(
    r"обоснован\w*\s*(?:стоимост\w*)?|источник\s+(?:цены|стоимости|данных)|"
    r"ссылка\s+на\s+(?:расч\w*|смет\w*|документ\w*)|документ-основание", re.I)
RX_FILE_EXT = re.compile(r"([^;,\n\r]{2,200}?\.(?:xlsx|xlsm|xls|pdf|docx?|txt))", re.I)
RX_SHEET = re.compile(r"(?:лист|вкладка)(?![а-я])\s*[«\"']?([^»\"',;]{1,80})", re.I)
RX_CELL_REF = re.compile(r"(?:(?:'([^']+)')|([^'!=]+))!\$?([A-Z]{1,3})\$?(\d+)", re.I)
RX_BASIS_EMPTY = re.compile(
    r"^(?:[-—–]|нет|нет\s+данных|б/н|не\s+указан\w*|не\s+требуется|отсутству\w*)$", re.I)
BASIS_PREFIX = re.compile(
    r"^\s*(?:обоснование\s+(?:стоимости|цены)\s*[:：-]?\s*|"
    r"источник\s+(?:цены|стоимости|данных)\s*[:：-]?\s*|источник\s*[:：-]\s*|"
    r"см\.\s*|см\s+|смотри\s*|файл\s*[:：-]?\s*|документ\s*[:：-]?\s*|приложение\s*[:：-]?\s*)", re.I)


def find_basis_column(rows, header_index, cm=None):
    """0-based индекс колонки «Обоснование стоимости» в шапке (или рядом с ней)."""
    if header_index is None:
        return None
    exclude = set()
    if cm:
        for key in ("name", "unit", "qty"):
            if cm.get(key) is not None:
                exclude.add(cm[key])
        exclude.update(cm.get("price") or [])
    best = None
    for rr in range(max(0, header_index - 1), min(len(rows), header_index + 3)):
        for j, v in enumerate(rows[rr]):
            if j in exclude or j >= 60:
                continue
            t = norm_text(v)
            if not t or len(t) > 160 or not RX_BASIS_HDR.search(t):
                continue
            # Строка-пояснение «Обоснование стоимости: <документ>» над таблицей — не колонка.
            if rr < header_index and (len(t) > 80 or re.search(r"[:：]\s*\S", t)):
                continue
            score = 2 if re.search(r"обоснован", t, re.I) else 1
            if best is None or score > best[0]:
                best = (score, j)
        if best and best[0] == 2:
            break
    return best[1] if best else None


def _cell_at(ws, row, col):
    try:
        return ws.cell(row=row, column=col + 1)
    except Exception:
        return None


def _data_value(ws_data, sheet, coord):
    try:
        return ws_data[sheet][coord].value
    except Exception:
        try:
            low = str(sheet).casefold()
            for name in getattr(ws_data, "sheetnames", []) or []:
                if str(name).casefold() == low:
                    return ws_data[name][coord].value
        except Exception:
            pass
        return None


def _internal_ref(value):
    if not isinstance(value, str) or not value.startswith("="):
        return None
    m = RX_CELL_REF.search(value)
    if not m:
        return None
    sheet = m.group(1) or (m.group(2) or "").strip()
    if not sheet or any(ch in sheet for ch in "()*/^&"):
        return None
    return sheet, f"{m.group(3).upper()}{m.group(4)}"


def read_basis_cell(ws, ws_data, row, col):
    """Значение «Обоснования стоимости»: текст, число, внутренняя ссылка, гиперссылка."""
    c = _cell_at(ws, row, col)
    if c is None:
        return None
    raw = c.value
    link = getattr(c, "hyperlink", None)
    text, number, internal = None, None, None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        number = float(raw)
    elif isinstance(raw, str) and raw.strip().startswith("="):
        ref = _internal_ref(raw.strip())
        if ref:
            sh, coord = ref
            val = _data_value(ws_data, sh, coord)
            internal = {"sheet": sh, "coord": coord, "value": val, "formula": raw.strip()}
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                number = float(val)
            elif isinstance(val, str) and val.strip():
                text = val.strip()
            else:
                text = raw.strip()
        else:
            text = raw.strip()
    elif isinstance(raw, str) and raw.strip():
        text = raw.strip()
    if link:
        loc = (getattr(link, "location", None) or "").strip()
        tgt = (getattr(link, "target", None) or "").strip()
        cand = loc or tgt
        if cand.startswith("#"):
            ref = _internal_ref("=" + cand[1:])
            if ref:
                sh, coord = ref
                val = _data_value(ws_data, sh, coord)
                internal = {"sheet": sh, "coord": coord, "value": val, "formula": cand}
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    number = float(val)
                elif isinstance(val, str) and val.strip():
                    text = val.strip()
        elif re.search(r"\.(?:xlsx|xlsm|xls|pdf|docx?|txt)$", cand, re.I):
            name = os.path.basename(cand.replace("\\", "/"))
            text = ((text + " ") if text else "") + name
    if text is None and number is None and not internal:
        return None
    return {"text": text, "number": number, "internal": internal,
            "formula": raw if isinstance(raw, str) and raw.startswith("=") else None}


def read_global_basis(rows, header_index):
    """Строка «Обоснование стоимости: …» над таблицей (если нет колонки)."""
    if not header_index:
        return None
    for rr in range(0, min(header_index, len(rows))):
        for j, v in enumerate(rows[rr]):
            t = norm_text(v)
            if not t or not re.search(r"обоснован\w*\s+стоимост", t, re.I):
                continue
            tail = re.sub(r"^.*?обоснован\w*\s+стоимост\w*\s*[:：-]?\s*", "", t, flags=re.I).strip()
            if not tail:
                for k in range(j + 1, min(j + 4, len(rows[rr]))):
                    t2 = norm_text(rows[rr][k])
                    if t2:
                        tail = t2
                        break
            if tail and not RX_BASIS_EMPTY.match(tail):
                return tail
    return None


def extract_doc_refs(text):
    """Имена документов из текста. Никаких синонимов: сравнение будет точным."""
    s = norm_text(text)
    if not s or RX_BASIS_EMPTY.match(s):
        return []
    sheet_m = RX_SHEET.search(s)
    sheet = sheet_m.group(1).strip(" .:;,-–—()[]") if sheet_m else None
    s2 = RX_SHEET.sub(" ", s)
    s2 = BASIS_PREFIX.sub("", s2).strip(" .,:;-«»\"'")
    if not s2:
        return []
    files = [m.group(1) for m in RX_FILE_EXT.finditer(s2)]
    if files:
        names = files
    else:
        # Убираем пояснения после запятой/точки с запятой, но не режем имя с пробелами.
        names = [re.split(r"\s*[;]\s*", s2)[0]]
    out, seen = [], set()
    for n in names:
        n = BASIS_PREFIX.sub("", n).strip(" .,:;-«»\"'")
        n = re.sub(r"^(?:файл|документ|приложение)\s+", "", n, flags=re.I).strip()
        if not n or RX_BASIS_EMPTY.match(n):
            continue
        key = (norm_doc(n), sheet or "")
        if key not in seen:
            seen.add(key)
            out.append({"name": n, "sheet": sheet})
    return out


def resolve_documents(refs, file_index, scope, only_file=None):
    """→ (resolved_files, status, detail). status: found|not_found|ambiguous|out_of_scope.

    only_file — явно выбранный КП-эталон: обоснование ищется только в нём.
    Имя другого документа НЕ подменяется общим поиском по охвату (fail closed).
    """
    if not refs:
        return [], "not_found", "Источник не указан."
    if len(refs) > 1:
        return [], "ambiguous", "Неоднозначное основание: указано несколько документов: " + \
               ", ".join(f"«{r['name']}»" for r in refs[:4]) + "."
    ref = refs[0]
    hits = file_index.lookup(ref["name"])
    if only_file is not None:
        try:
            fid = int(only_file)
        except (TypeError, ValueError):
            return [], "not_found", f"Некорректный КП-эталон «{only_file}»."
        all_hits = hits
        hits = [f for f in hits if f["id"] == fid]
        if not hits:
            if all_hits:
                return [], "not_found", (
                    f"Документ «{ref['name']}» не совпадает с выбранным КП-эталоном "
                    f"(ID: {fid}); другие источники не просматриваются.")
            return [], "not_found", (
                f"Документ «{ref['name']}» не найден в выбранном КП-эталоне "
                f"(ID: {fid}); другие источники не просматриваются.")
    if not hits:
        return [], "not_found", f"Документ «{ref['name']}» не найден в базе (точное имя)."
    want_ext = doc_ext(ref["name"])
    if want_ext:
        same_ext = [f for f in hits if doc_ext(f.get("fname")) == want_ext]
        if not same_ext:
            return [], "not_found", (
                f"Документ «{ref['name']}» с расширением .{want_ext} не найден "
                f"(есть только другие форматы с тем же именем).")
        hits = same_ext
    in_scope = [f for f in hits if file_in_scope(f, scope)]
    if not in_scope:
        reasons = []
        for f in hits[:3]:
            if f.get("archived"):
                reasons.append("архив")
            elif not (scope["date_from"] <= str(f.get("kp_date") or "")[:10] <= scope["date_to"]):
                reasons.append(f"дата {human_date(f.get('kp_date'))}")
            elif (f.get("object") or "") not in scope["objects"]:
                reasons.append(f"объект {display_object(f.get('object'))}")
        return [], "out_of_scope", (
            f"Документ «{ref['name']}» есть в базе, но вне охвата"
            + (f" ({'; '.join(dict.fromkeys(reasons))})" if reasons else "") + ".")
    if len({f["id"] for f in in_scope}) > 1:
        return [], "ambiguous", (
            f"Неоднозначное основание: документу «{ref['name']}» соответствуют "
            f"{len(in_scope)} файла в охвате: "
            + "; ".join(f"«{f['fname']}» ({human_date(f.get('kp_date'))}, {display_object(f.get('object'))})"
                        for f in in_scope[:4]) + ".")
    return [in_scope[0]], "found", ""


def _wb_item_row(it, f, sheet, basis=None):
    return {
        "id": None, "file_id": f["id"], "sheet": sheet, "row": it.get("row"),
        "section": it.get("section"), "name": it.get("name"), "name_key": norm_key(it.get("name")),
        "unit": it.get("unit"), "qty": it.get("qty"), "price": it.get("price"),
        "price_mat": it.get("price_mat"), "price_work": it.get("price_work"),
        "total": it.get("total"), "kp_date": f.get("kp_date"), "object": f.get("object"),
        "razdel": f.get("razdel"), "vid": None, "supplier": f.get("supplier"),
        "fname": f.get("fname"), "path": f.get("path"), "stem": f.get("stem"),
        "archived": f.get("archived"), "basis": basis,
    }


def read_workbook_items(path, f, sheet_filter=None, limit_sheets=20, cache=None):
    """Прочитать позиции и «Обоснование стоимости» из файла-источника (вкл. листы-калькуляции)."""
    if not path or not os.path.isfile(path):
        return []
    ck = (os.path.abspath(path), sheet_filter or "")
    if cache is not None and ck in cache:
        return cache[ck]
    try:
        import openpyxl
        import etl2
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return []
    out = []
    try:
        if sheet_filter:
            actual = next((s for s in wb.sheetnames if str(s).casefold() == str(sheet_filter).casefold()), None)
            if actual:
                sheet_filter = actual
        sheets = wb.sheetnames if sheet_filter else wb.sheetnames[:limit_sheets]
        for sn in sheets:
            if sheet_filter and sn != sheet_filter:
                continue
            try:
                rows = etl2.read_rows(wb[sn])
                hdr = etl2.find_header2(rows)
                if not hdr:
                    continue
                hdr_i = hdr[0]
                basis_col = find_basis_column(rows, hdr_i, hdr[2])
                _meta, items, _tot = etl2.parse_rows(rows, os.path.basename(path))
                for it in items:
                    b = None
                    if basis_col is not None:
                        rr = it.get("row", 0) - 1
                        if 0 <= rr < len(rows) and basis_col < len(rows[rr]):
                            b = norm_text(rows[rr][basis_col]) or None
                    out.append(_wb_item_row(it, f, sn, b))
            except Exception:
                continue
    finally:
        try:
            wb.close()
        except Exception:
            pass
    if cache is not None:
        cache[ck] = out
    return out


def _unit_ok(a, b):
    if a and b:
        return norm_unit(a) == norm_unit(b)
    return True


def _unit_same(a, b):
    """Для независимого подтверждения единица должна быть указана с обеих сторон."""
    return bool(a) and bool(b) and norm_unit(a) == norm_unit(b)


def _match_rows(item, rows, exact=True):
    import matcher2 as M
    key = norm_key(item.get("name"))
    unit = item.get("unit")
    exact_rows, similar = [], []
    feats = M.features(item.get("name"), unit)
    for r in rows:
        if not r.get("price"):
            continue
        same = (r.get("name_key") == key and _unit_same(unit, r.get("unit")))
        if same:
            exact_rows.append(r)
            continue
        if not _unit_ok(unit, r.get("unit")):
            continue
        g = M.features(r.get("name"), r.get("unit"))
        if M.guards(feats, g):
            continue
        sim = M.similarity(feats, g)
        if sim >= 90 and not M.soft_flags(feats, g):
            similar.append((sim, r))
    similar.sort(key=lambda x: -x[0])
    if exact:
        return exact_rows, [r for _s, r in similar[:MAX_SIMILAR]]
    return exact_rows, [r for _s, r in similar[:MAX_SIMILAR]]


def _basis_compare(inp, src_rows, src_options, only_smr=False):
    """Сравнение с найденной строкой источника (без выбора минимума)."""
    if not src_rows:
        return STATE_REVIEW, "Позиция в источнике не найдена.", None, {"basis_missing": True}
    if only_smr:
        return _compare_work(inp, src_rows, where="источнике")
    problem = _unit_problem(src_rows, where="источнике")
    if problem:
        return problem
    totals = unique_values(src_rows, "price")
    if not totals:
        return STATE_REVIEW, "В источнике нет корректной цены.", None, {"basis_invalid": True}
    if len(totals) > 1:
        return (STATE_REVIEW,
                "В источнике несколько разных цен (%s); минимум не применяется."
                % ", ".join(fmt_price(x) for x in totals[:6]), None, {"disputed": True})
    ref = totals[0]
    if inp.get("price") is None:
        return (STATE_REVIEW,
                f"Цена в КП не указана; в источнике {fmt_price(ref)} — не подставляется.",
                ref, {"disputed": True})
    cur = float(inp["price"])
    if abs(cur - ref) <= PRICE_EPS:
        mats = unique_values(src_rows, "price_mat")
        works = unique_values(src_rows, "price_work")
        if (mats is not None and len(mats) > 1) or (works is not None and len(works) > 1):
            return (STATE_REVIEW,
                    "В источнике совпадает итог, но разбивка материалов/работы различается; "
                    "нужно решение.", None, {"disputed": True})
        if inp.get("mat") is not None:
            if mats is None:
                return (STATE_REVIEW,
                        f"Итог совпадает ({fmt_price(ref)}), но в источнике не выделены материалы — "
                        "стоимость материалов не подтверждается.", ref, {"disputed": True})
            if mats and abs(inp["mat"] - mats[0]) > PRICE_EPS:
                return (STATE_DIFFERS,
                        f"Итог совпадает ({fmt_price(ref)}), но материалы: в КП {fmt_price(inp['mat'])}, "
                        f"в источнике {fmt_price(mats[0])}.", ref, {"disputed": True})
        if inp.get("work") is not None:
            if works is None:
                return (STATE_REVIEW,
                        f"Итог совпадает ({fmt_price(ref)}), но в источнике не выделена работа — "
                        "стоимость работ не подтверждается.", ref, {"disputed": True})
            if works and abs(inp["work"] - works[0]) > PRICE_EPS:
                return (STATE_DIFFERS,
                        f"Итог совпадает ({fmt_price(ref)}), но работа: в КП {fmt_price(inp['work'])}, "
                        f"в источнике {fmt_price(works[0])}.", ref, {"disputed": True})
        return STATE_CONFIRMED, f"Источник подтверждает цену {fmt_price(ref)}.", ref, {}
    dev = (cur / ref - 1) * 100 if ref else 0
    return (STATE_DIFFERS,
            f"Цена отличается: в источнике {fmt_price(ref)}, в КП {fmt_price(cur)} ({dev:+.1f}%).",
            ref, {"disputed": True})


def verify_basis(item, cell, con, scope, file_index, incoming, depth=0, seen=None, wb_cache=None,
                 only_file=None, only_smr=False):
    """Независимая проверка «Обоснования стоимости». Возвращает решение или None.

    only_file — явно выбранный КП-эталон: и документ-основание, и все строки, и
    варианты берутся только из него; общего поиска по охвату нет.
    """
    if not cell or (not cell.get("text") and cell.get("number") is None and not cell.get("internal")):
        return None
    seen = set(seen or ())
    if cell.get("number") is not None:
        note = f"В обосновании указана цена {fmt_price(cell['number'])}"
        if cell.get("internal"):
            note += f" (ссылка {cell['internal']['sheet']}!{cell['internal']['coord']})"
        return {"present": True, "state": STATE_REVIEW, "basis": note +
                "; независимый документ не указан, цена не подтверждается.",
                "reference_price": None, "options": [], "doc_status": "not_found",
                "resolved": [], "special_confirmed": False}
    text = cell.get("text") or ""
    if text and RX_BASIS_EMPTY.match(norm_text(text)):
        return None
    notes = []
    if cell.get("internal"):
        notes.append(f"внутренняя ссылка {cell['internal']['sheet']}!{cell['internal']['coord']}")
    refs = extract_doc_refs(text)
    if not refs:
        return {"present": True, "state": STATE_REVIEW,
                "basis": (text[:240] + "; " if text else "") +
                         ("источник не распознан как документ базы." if not notes else
                          "; ".join(notes) + " — независимый документ не указан."),
                "reference_price": None, "options": [], "doc_status": "not_found",
                "resolved": [], "special_confirmed": False}
    files, status, detail = resolve_documents(refs, file_index, scope, only_file=only_file)
    if status != "found":
        prefix = ("; ".join(notes) + ". ") if notes else ""
        return {"present": True, "state": STATE_REVIEW, "basis": prefix + detail,
                "reference_price": None, "options": [], "doc_status": status,
                "resolved": [], "special_confirmed": False}
    f = files[0]
    if f["id"] in seen:
        return {"present": True, "state": STATE_REVIEW,
                "basis": f"Циклическая ссылка на «{f['fname']}».", "reference_price": None,
                "options": [], "doc_status": "ambiguous", "resolved": [f],
                "special_confirmed": False}
    seen.add(f["id"])
    ref_sheet = refs[0].get("sheet")
    if ref_sheet:
        try:
            import openpyxl
            wb = openpyxl.load_workbook(f.get("path"), read_only=True, data_only=True)
            names = {str(s).casefold(): s for s in wb.sheetnames}
            wb.close()
            if str(ref_sheet).casefold() not in names:
                return {"present": True, "state": STATE_REVIEW,
                        "basis": f"В источнике «{f['fname']}» нет листа «{ref_sheet}».",
                        "reference_price": None, "options": [], "doc_status": "not_found",
                        "resolved": [f], "special_confirmed": False}
            ref_sheet = names[str(ref_sheet).casefold()]
        except Exception:
            pass
    src_rows = fetch_file_items(con, f["id"], scope)
    if ref_sheet:
        src_rows = [r for r in src_rows if r.get("sheet") == ref_sheet]
    exact, similar = _match_rows(item, src_rows)
    source_kind = "items"
    if not exact:
        wb_rows = read_workbook_items(f.get("path"), f, ref_sheet, cache=wb_cache)
        exact2, similar2 = _match_rows(item, wb_rows)
        if exact2:
            exact, source_kind = exact2, "calc"
        if similar2:
            similar = (similar + similar2)[:MAX_SIMILAR]
    if not exact:
        opts = options_from_rows(similar, role="источник: похожая", limit=MAX_SIMILAR)
        prefix = ("; ".join(notes) + ". ") if notes else ""
        state, basis, ref, flags = STATE_REVIEW, (
            f"В источнике «{f['fname']}» позиция не найдена"
            + ("; показаны похожие строки источника справочно." if opts else ".")), None, {"basis_missing": True}
        if not src_rows and not similar:
            basis = f"Источник «{f['fname']}» недоступен или не содержит разобранных строк."
        return {"present": True, "state": state, "basis": prefix + basis, "reference_price": ref,
                "options": opts, "doc_status": "not_found", "resolved": [f],
                "source_kind": source_kind, "special_confirmed": False}
    opts = options_from_rows(exact, role="источник", limit=MAX_OPTIONS)
    # Если у найденной строки есть своя ссылка на связанную калькуляцию — идём на один шаг глубже.
    if depth < 2 and exact[0].get("basis") and norm_text(exact[0]["basis"]) != norm_text(text):
        deeper = verify_basis(exact[0], {"text": exact[0]["basis"]}, con, scope, file_index,
                              {"price": exact[0].get("price"), "mat": exact[0].get("price_mat"),
                               "work": exact[0].get("price_work")}, depth=depth + 1, seen=seen,
                              wb_cache=wb_cache, only_file=only_file, only_smr=only_smr)
        if deeper and deeper.get("state") in (STATE_CONFIRMED, STATE_DIFFERS):
            deeper["basis"] = "Связанная калькуляция: " + deeper["basis"]
            deeper["options"] = _merge_options(opts, deeper.get("options") or [])
            deeper["resolved"] = [f] + (deeper.get("resolved") or [])
            return deeper
    state, basis, ref, flags = _basis_compare(incoming, exact, opts, only_smr=only_smr)
    prefix = ("; ".join(notes) + ". ") if notes else ""
    basis = prefix + f"Источник «{f['fname']}», лист «{exact[0].get('sheet')}», строка {exact[0].get('row')}: " + basis
    for r in exact[:3]:
        basis += f" [{fmt_price(r.get('price'))} — {human_date(r.get('kp_date'))}, {display_object(r.get('object'))}]"
    return {"present": True, "state": state, "basis": basis, "reference_price": ref,
            "options": opts, "doc_status": "found", "resolved": [f],
            "source_kind": source_kind, "special_confirmed": False}


# ------------------------------------------------------------------ итоговая классификация

def keys_from_result(res):
    keys, cand_keys = [], []
    chosen = res.get("chosen")
    group = res.get("same") or ([chosen] if chosen else [])
    for c in group:
        if c and c.get("name_key"):
            keys.append((c["name_key"], c.get("unit") or ""))
    for c in (res.get("cands") or [])[:5]:
        if c and c.get("name_key"):
            cand_keys.append((c["name_key"], c.get("unit") or ""))
    return _key_pairs(keys), _key_pairs(cand_keys)


def _merge_options(primary, secondary, role="справочно"):
    """Слить варианты, сохранив представителя каждой цены/разбивки.

    Простое усечение по MAX_OPTIONS прятало конфликтующую цену, если она шла
    последней; здесь сначала идут уникальные подписи цен, затем остальные.
    """
    out, seen = [], set()
    for o in (primary or []) + (secondary or []):
        sig = (o.get("file"), o.get("sheet"), o.get("row"), o.get("price"),
               o.get("price_mat"), o.get("price_work"), o.get("role"))
        if sig in seen:
            continue
        seen.add(sig)
        if o in (secondary or []) and o.get("role") == "охват":
            o = dict(o, role=role)
        out.append(o)
    return select_diverse(out, MAX_OPTIONS)


def classify(item, inp, res, rows, alt_rows, basis, has_formula=False, cached=None,
             only_smr=False):
    """Свести результат матчера, строки охвата и проверку источника в один консервативный статус."""
    status = str((res or {}).get("status", "none")).lower()
    chosen = (res or {}).get("chosen") or {}
    special, special_labels = _special_state(item.get("name"), rows)
    flags = {"special": special, "disputed": False, "close": False, "no_analogue": False,
             "basis_missing": False, "basis_not_found": False, "basis_ambiguous": False}

    if has_formula:
        note = "Цена задана формулой — формула не изменяется."
        if cached is not None:
            note += f" Кэшированное значение: {fmt_price(cached)}."
        # формула сама по себе не подтверждает цену, но сравнение по кэшу допустимо как справка
    else:
        note = ""

    if basis and basis.get("present"):
        state = basis.get("state") or STATE_REVIEW
        btext = basis.get("basis") or ""
        opts = basis.get("options") or []
        # Общие строки охвата — только как справка; они не подменяют основание.
        general_opts = options_from_rows(rows, role="охват: справочно")
        if state == STATE_CONFIRMED:
            # Конфликт с другими строками охвата — не подтверждаем молча.
            ref = basis.get("reference_price")
            if only_smr:
                others = [o for o in general_opts if o.get("price_work") is not None]
                conflict = ref is not None and (
                    any(abs(float(o["price_work"]) - float(ref)) > PRICE_EPS for o in others)
                    or any(o.get("price_work") is None for o in general_opts))
            else:
                others = [o for o in general_opts if o.get("price") is not None]
                conflict = (others and ref is not None
                            and any(abs(float(o["price"]) - float(ref)) > PRICE_EPS for o in others))
            if conflict:
                state = STATE_REVIEW
                btext += " При этом в охвате есть другие цены — нужно решение."
                flags["disputed"] = True
            if special:
                state = STATE_REVIEW
                btext += " Особые условия: " + ", ".join(special_labels) + " — не подтверждены."
                flags["disputed"] = True
            opts = _merge_options(opts, general_opts)
            ref = basis.get("reference_price")
        else:
            opts = _merge_options(opts, general_opts)
            ref = basis.get("reference_price")
        if state == STATE_NONE:
            state = STATE_REVIEW
        if basis.get("doc_status") == "not_found":
            flags["basis_not_found"] = True
        elif basis.get("doc_status") == "ambiguous":
            flags["basis_ambiguous"] = True
        if special and state != STATE_REVIEW:
            state = STATE_REVIEW
            btext += " Особые условия: " + ", ".join(special_labels) + "."
            flags["disputed"] = True
        if has_formula and state == STATE_CONFIRMED:
            state = STATE_REVIEW
            btext += " Цена задана формулой — значение не пересчитывалось, нужно решение."
            flags["disputed"] = True
        if note:
            btext = (btext + " " + note).strip()
        doc_status = basis.get("doc_status")
        if state == STATE_CONFIRMED:
            flags["basis_result"] = "confirmed"
        elif state == STATE_DIFFERS:
            flags["basis_result"] = "price_differs"
        elif doc_status in ("not_found", "ambiguous", "out_of_scope"):
            flags["basis_result"] = doc_status
        else:
            flags["basis_result"] = "review"
        return _result(state, btext, ref, opts, flags, inp, item, chosen, status)

    # Без основания — обычная (но строгая) сверка с охватом.
    if status == "close":
        flags["close"] = True
        flags["disputed"] = True
        opts = options_from_rows(rows, role="близкая позиция")
        btext = (f"Близкая позиция, не та же: «{chosen.get('name', '')[:160]}»"
                 + (f" — {res.get('why')}" if res.get("why") else "")
                 + ". Цена не применяется.")
        if note:
            btext += " " + note
        return _result(STATE_REVIEW, btext, None, opts, flags, inp, item, chosen, status)
    if status == "none" or not rows:
        flags["no_analogue"] = True
        opts = options_from_rows(alt_rows, role="похожая: справочно")
        btext = "В выбранном охвате аналога нет." + (" " + note if note else "")
        return _result(STATE_NONE, btext, None, opts, flags, inp, item, chosen, status)
    if status != "exact":
        # Неизвестный/новый статус матчера не подтверждаем автоматически.
        flags["disputed"] = True
        btext = f"Матчер вернул статус «{status}» — требуется ручное решение."
        if note:
            btext += " " + note
        return _result(STATE_REVIEW, btext, None, options_from_rows(rows), flags, inp, item, chosen, status)

    state, btext, ref, cflags = compare_incoming(inp, rows, only_smr=only_smr)
    flags.update(cflags)
    if special:
        flags["special"] = True
        if state == STATE_CONFIRMED:
            state = STATE_REVIEW
            btext += " Особые условия в КП: " + ", ".join(special_labels) + " — не подтверждены охватом."
            flags["disputed"] = True
    if has_formula and state == STATE_CONFIRMED:
        state = STATE_REVIEW
        btext += " Цена задана формулой — значение не пересчитывалось, нужно решение."
        flags["disputed"] = True
    if note:
        btext = (btext + " " + note).strip()
    return _result(state, btext, ref, options_from_rows(rows), flags, inp, item, chosen, status)


def _result(state, basis, ref, options, flags, inp, item, chosen, status):
    return {
        "state": state,
        "review": state != STATE_CONFIRMED,
        "basis": basis,
        "reference_price": ref,
        "options": options or [],
        "special": bool(flags.get("special")),
        "disputed": bool(flags.get("disputed")),
        "close": bool(flags.get("close")),
        "no_analogue": bool(flags.get("no_analogue")),
        "basis_not_found": bool(flags.get("basis_not_found")),
        "basis_ambiguous": bool(flags.get("basis_ambiguous")),
        "basis_result": flags.get("basis_result"),
        "incoming": inp,
        "item": {"row": item.get("row"), "name": item.get("name"), "unit": item.get("unit"),
                 "qty": item.get("qty")},
        "chosen": (chosen.get("name") if chosen else None),
        "matcher_status": status,
    }


def note_lines(pos):
    """Текст для двух колонок книги: (статус/основание, варианты)."""
    tags = []
    if pos.get("disputed"):
        tags.append("спорно")
    if pos.get("special"):
        tags.append("особые условия")
    if pos.get("close"):
        tags.append("близкая")
    if pos.get("no_analogue"):
        tags.append("нет аналога")
    head = f"Статус: {pos['state']}" + (f" [{', '.join(tags)}]" if tags else "")
    main = head + "\n" + (pos.get("basis") or "")
    if pos["state"] != STATE_CONFIRMED:
        main += "\nЦена/формула/пустая ячейка КП сохранены без изменений."
    opts = pos.get("options") or []
    if opts:
        alt = "Варианты в охвате (НЕ применены):\n" + "\n".join(
            f"{i}. {option_text(o)}" for i, o in enumerate(opts, 1))
    else:
        alt = "Вариантов в выбранном охвате нет."
    return main, alt
