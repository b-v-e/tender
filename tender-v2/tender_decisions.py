# -*- coding: utf-8 -*-
"""Решения по ценам для строгой проверки КП.

Модуль сознательно не меняет цены и формулы входной книги. Он только:

  * сериализует исходное значение целевой ячейки в безопасный вид
    (``E:`` — пусто, ``N:<decimal>`` — число, ``F:=...`` — формула);
  * определяет, можно ли по конкретной позиции показать ЛИЦУ действие
    («Предложено»), либо её нужно оставить только в примечании;
  * разрешает действие только для цены СТРОГО ниже известной положительной
    числовой исходной цены того же компонента и единицы (формула, пусто,
    ноль и равная цена действием не становятся), а в формуле ЕСЛИ зашивает
    исходную цену неизменяемым числовым литералом — даже поднятая/текстовая/
    пустая редактируемая ячейка предложения не применит цену выше исходной;
  * строит видимый лист «Проверка цен (решение)» с фиксированными колонками
    A..K и книжным (workbook-scoped) именем ``TrestPriceReviewRange``.

Ключевой принцип: действие создаётся только когда одновременно подтверждены
целевой лист/ячейка/компонент, строка входного КП и строка-источник
(точный объект, имя файла КП, лист, строка, единица). Минимум не выбирается:
несколько разных цен показываются несколькими вариантами.
"""
from __future__ import annotations

import math
import numbers
import re
from decimal import Decimal, InvalidOperation

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

try:                              # нормализация единиц — как во всём проекте
    from etl import norm_key, norm_unit
except Exception:                 # pragma: no cover - в поставке etl.py есть
    def norm_key(value):
        return re.sub(r"\s+", " ", str(value or "").strip().lower())

    def norm_unit(value):
        return re.sub(r"\s+", " ", str(value or "").strip().lower().replace(".", ""))


MAGIC = "TREST_PRICE_REVIEW_V1"
REVIEW_SHEET_BASE = "Проверка цен (решение)"
DEFINED_NAME = "TrestPriceReviewRange"
STATE_PROPOSED = "Предложено"
STATE_HINT = "Подсказка (не применяется)"

HEADERS = (
    "Лист-цель",
    "Ячейка",
    "Наименование",
    "Объект",
    "Файл КП",
    "Компонент",
    "Предлагаемая цена",
    "Ед.",
    "Статус",
    "Источник (лист/строка)",
    "Оригинал (исходное значение)",
)

# component keys used by this module
COMP_TOTAL = "total"
COMP_MAT = "mat"
COMP_WORK = "work"

COMPONENT_TITLES = {COMP_TOTAL: "итог за единицу", COMP_MAT: "материалы", COMP_WORK: "работа"}
PRICE_EPS = 0.009
MAX_DECISION_OPTIONS = 12


class DecisionError(ValueError):
    """Некорректные данные для построения листа решений."""


# ------------------------------------------------------------------ безопасные значения

def _decimal_text(value):
    """Инвариантное десятичное представление без локали и без экспоненты."""
    try:
        d = Decimal(repr(value)) if isinstance(value, float) else Decimal(value)
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not d.is_finite():
        return None
    d = d.normalize()
    s = format(d, "f")
    if s in ("", "-0"):
        s = "0"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


def encode_original(value):
    """K: исходное значение целевой ячейки.

    ``E:`` — пустая ячейка; ``N:<decimal>`` — число; ``F:=...`` — формула
    ровно в том виде, в каком её отдал openpyxl. Текст, даты, ошибки и прочие
    типы не кодируются (``None``): такие ячейки не становятся действиями.
    """
    if value is None:
        return "E:"
    if isinstance(value, bool):
        return None
    if isinstance(value, str):
        if value == "":
            return "E:"
        if value.startswith("="):
            return "F:" + value
        return None
    if isinstance(value, numbers.Number):
        if isinstance(value, complex):
            return None
        text = _decimal_text(value)
        return f"N:{text}" if text is not None else None
    return None


# --------------------------------------------------- строгий «потолок» действия
# Действие (реальная замена цены) разрешено только тогда, когда исходная
# цена — известное положительное число, а предлагаемая цена СТРОГО ниже неё.
# Формула, пустая ячейка, ноль и равная цена действием не становятся.

PRICE_EPS_D = Decimal(str(PRICE_EPS))


def _decimal_of(value):
    """Decimal из числа/строки без локали; None для bool/нечисла/не finite."""
    if value is None or isinstance(value, bool):
        return None
    try:
        if isinstance(value, Decimal):
            d = value
        elif isinstance(value, float):
            d = Decimal(repr(value))
        elif isinstance(value, numbers.Number):
            d = Decimal(value)
        elif isinstance(value, str):
            d = Decimal(value.strip())
        else:
            return None
    except (InvalidOperation, TypeError, ValueError):
        return None
    if not isinstance(d, Decimal) or not d.is_finite():
        return None
    return d


def _original_number(original):
    """K-код ``N:<decimal>`` → положительный Decimal, иначе None.

    ``E:`` (пусто), ``F:=...`` (формула), ноль и не числа не считаются
    известной положительной числовой ценой.
    """
    if not isinstance(original, str) or not original.startswith("N:"):
        return None
    d = _decimal_of(original[2:])
    if d is None or d <= 0:
        return None
    return d


def _decimal_literal(d):
    """Десятичная строка без экспоненты — безопасный числовой литерал Excel."""
    s = format(d, "f")
    if s in ("", "-0"):
        return "0"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


def _original_numeric_literal(original):
    """Неизменяемый числовой литерал исходной цены для формулы ЕСЛИ.

    Возвращается только для известной положительной числовой исходной цены;
    для формулы/пустой/нулевой — None (действие по такой ячейке запрещено).
    """
    d = _original_number(original)
    return None if d is None else _decimal_literal(d)


def _choice_guard(original, price):
    """Проверить, допустима ли предлагаемая цена как действие. → (ok, reason).

    Требования: исходная цена — известное положительное число (``N:``), не
    формула (``F:``), не пусто (``E:``) и не ноль; предлагаемая цена — конечное
    положительное число строго ниже исходной и не равное ей в пределах
    ``PRICE_EPS``. Сравнение всегда идёт с исходной ценой того же компонента.
    """
    if isinstance(original, str) and original.startswith("F:"):
        return False, "исходная цена — формула"
    if original in (None, "", "E:"):
        return False, "исходная цена отсутствует"
    if not isinstance(original, str) or not original.startswith("N:"):
        return False, "исходная цена не число"
    orig = _decimal_of(original[2:])
    if orig is None:
        return False, "исходная цена не число"
    if orig <= 0:
        return False, "исходная цена не положительная"
    p = _decimal_of(price)
    if p is None:
        return False, "предлагаемая цена не число"
    if p <= 0:
        return False, "предлагаемая цена не положительная"
    if p >= orig:
        return False, "предлагаемая цена не ниже исходной"
    if (orig - p) <= PRICE_EPS_D:
        return False, "предлагаемая цена равна исходной"
    return True, ""


def _row_actionable(rec):
    """Защита на стороне записи: строка действительно может менять цену."""
    if not isinstance(rec, dict):
        return False
    if rec.get("reference_only") or rec.get("state") not in (None, STATE_PROPOSED):
        return False
    if not str(rec.get("unit") or "").strip():
        return False
    return _choice_guard(rec.get("original"), rec.get("price"))[0]


def safe_text(value):
    """Строка для ячейки без риска формульного исполнения."""
    s = "" if value is None else str(value)
    if s[:1] in ("=", "+", "-", "@"):
        return "'" + s
    return s


def display_object(value):
    s = str(value or "").strip()
    return re.sub(r"^\d+\.\s*", "", s).strip() or s


# ------------------------------------------------------------------ целевые ячейки

def _merged_ranges(ws):
    try:
        return list(ws.merged_cells.ranges)
    except Exception:
        return []


def target_info(ws, row, column):
    """Проверить целевую ячейку и её исходное значение.

    Возвращает dict: ok, reason, coord, value, original, formula, merged.
    Ячейка объединённого диапазона (в т.ч. его якорь), формула и текст
    считаются заблокированными: действие по ним не создаётся.
    """
    try:
        row = int(row)
        column = int(column)
    except (TypeError, ValueError):
        return {"ok": False, "reason": "некорректная целевая ячейка", "coord": None,
                "value": None, "original": None, "formula": False, "merged": False}
    if row <= 0 or column <= 0:
        return {"ok": False, "reason": "некорректная целевая ячейка", "coord": None,
                "value": None, "original": None, "formula": False, "merged": False}
    coord = f"{get_column_letter(column)}{row}"
    try:
        cell = ws.cell(row=row, column=column)
    except Exception as e:
        return {"ok": False, "reason": f"ячейка недоступна: {type(e).__name__}",
                "coord": coord, "value": None, "original": None, "formula": False, "merged": False}
    if isinstance(cell, MergedCell):
        return {"ok": False, "reason": "ячейка входит в объединённый диапазон",
                "coord": coord, "value": None, "original": None, "formula": False, "merged": True}
    for rng in _merged_ranges(ws):
        try:
            if (rng.min_row <= row <= rng.max_row) and (rng.min_col <= column <= rng.max_col):
                return {"ok": False, "reason": "ячейка входит в объединённый диапазон",
                        "coord": coord, "value": None, "original": None,
                        "formula": False, "merged": True}
        except Exception:
            continue
    value = cell.value
    original = encode_original(value)
    if isinstance(value, str) and value.startswith("="):
        return {"ok": False, "reason": "целевая ячейка содержит формулу — не перезаписывается",
                "coord": coord, "value": None, "original": original,
                "formula": True, "merged": False}
    if isinstance(value, str) and value != "":
        return {"ok": False, "reason": "целевая ячейка содержит текст — действие не создаётся",
                "coord": coord, "value": None, "original": None,
                "formula": False, "merged": False}
    if original is None:
        return {"ok": False, "reason": "неподдерживаемый тип значения целевой ячейки",
                "coord": coord, "value": None, "original": None,
                "formula": False, "merged": False}
    num = None
    if isinstance(value, numbers.Number) and not isinstance(value, (bool, complex)):
        try:
            num = float(value)
        except (TypeError, ValueError):
            num = None
        if num is not None and not math.isfinite(num):
            return {"ok": False, "reason": "нечисловое значение целевой ячейки",
                    "coord": coord, "value": None, "original": None,
                    "formula": False, "merged": False}
    return {"ok": True, "reason": "", "coord": coord, "value": num,
            "original": original, "formula": False, "merged": False}


# ------------------------------------------------------------------ источники

def _option_get(option, *names):
    for name in names:
        if name in option and option.get(name) not in (None, ""):
            return option.get(name)
    return None


def _option_file(option):
    return _option_get(option, "file", "fname")


def _option_unit(option):
    return _option_get(option, "unit")


def _option_object(option):
    return _option_get(option, "object")


def _option_sheet(option):
    return _option_get(option, "sheet", "source_sheet")


def _option_row(option):
    return _option_get(option, "row", "source_row")


def _normal_component(value):
    s = str(value or "").strip().lower().replace("ё", "е")
    if not s:
        return None
    if s in ("total", "итог", "итого", "итог_ед", "цена", "price"):
        return COMP_TOTAL
    if s.startswith("матер") or s in ("mat", "material", "материал"):
        return COMP_MAT
    if s.startswith("работ") or s in ("work", "labor", "labour", "смр"):
        return COMP_WORK
    return None


def component_value(option, component):
    comp = _normal_component(component)
    if comp == COMP_MAT:
        value = _option_get(option, "price_mat")
    elif comp == COMP_WORK:
        value = _option_get(option, "price_work")
    else:
        value = _option_get(option, "price", "price_total")
    if isinstance(value, bool) or not isinstance(value, numbers.Number):
        return None
    value = float(value)
    if not math.isfinite(value) or value <= 0:
        return None
    return round(value, 2)


def _bad_role(option):
    """Справочный/похожий/ref-only вариант не может стать действием."""
    if option.get("reference_only") or option.get("ref_only"):
        return True
    role = str(option.get("role") or "").strip().lower().replace("ё", "е")
    return bool(role) and any(
        x in role for x in
        ("справочно", "справ", "похож", "близк", "вариант", "reference", "sample"))


def _source_problem(option, component, item, allowed_keys=None):
    """Проверить один вариант-источник. → (price, reason)."""
    obj = _option_object(option)
    fname = _option_file(option)
    sheet = _option_sheet(option)
    row = _option_row(option)
    unit = _option_unit(option)
    if not str(obj or "").strip():
        return None, "у варианта не указан объект источника"
    if not str(fname or "").strip():
        return None, "у варианта не указано имя файла КП"
    if not str(sheet or "").strip():
        return None, "у варианта не указан лист источника"
    try:
        if int(row) <= 0:
            raise ValueError
    except (TypeError, ValueError):
        return None, "у варианта не указана строка источника"
    if _bad_role(option):
        return None, "вариант справочный/похожий, а не точный источник"
    if not str(unit or "").strip():
        return None, "у варианта не указана единица измерения"
    item_unit = str((item or {}).get("unit") or "").strip()
    if not item_unit:
        return None, "у позиции КП не указана единица измерения"
    if norm_unit(unit) != norm_unit(item_unit):
        return None, f"единица источника «{unit}» не совпадает с единицей КП «{item_unit}»"

    option_key = option.get("name_key")
    expected_key = norm_key((item or {}).get("name"))
    if allowed_keys is not None:
        unit_key = str(option.get("unit") or "")
        pairs = {(str(k), str(u or "")) for k, u in allowed_keys}
        if option_key:
            if (str(option_key), unit_key) not in pairs and \
                    (str(option_key), str(unit or "")) not in pairs:
                return None, "наименование источника не входит в подтверждённый набор"
        elif (expected_key, unit_key) not in pairs:
            return None, "источник не сопоставлен с подтверждённой строкой"
    elif option_key and str(option_key) != str(expected_key):
        return None, "наименование источника не совпадает с позицией КП"

    price = component_value(option, component)
    if price is None:
        title = COMPONENT_TITLES.get(_normal_component(component), "компонент")
        return None, f"в источнике нет однозначной цены компонента «{title}»"
    if _normal_component(component) == COMP_TOTAL:
        mat = _option_get(option, "price_mat")
        work = _option_get(option, "price_work")
        if isinstance(mat, numbers.Number) and isinstance(work, numbers.Number):
            try:
                if abs(float(mat) + float(work) - price) > 0.02:
                    return None, "разбивка материалов/работы не сходится с итогом источника"
            except (TypeError, ValueError):
                pass
    return price, ""


def _verified_lookup(option, lookup):
    if lookup is None:
        return True, ""
    try:
        verified = lookup(option)
    except Exception as e:
        return False, f"источник не проверен: {type(e).__name__}"
    if not verified:
        return False, "строка-источник не найдена в базе однозначно"
    if isinstance(verified, dict):
        option = dict(option)
        option.update({k: v for k, v in verified.items() if v not in (None, "")})
        return True, option
    return True, ""


# ------------------------------------------------------------------ построение действий

def _unsupported(pos, reason, skipped=None, partial=False):
    item = pos.get("item") or {}
    return {
        "row": item.get("row"),
        "name": item.get("name"),
        "state": pos.get("state"),
        "reason": reason,
        "skipped_options": list(skipped or [])[:12],
        "partial": bool(partial),
    }


def _unique_by_price(candidates, limit):
    """Несколько цен — несколько вариантов; минимум не выбираем.

    Одинаковая цена разными строками не размножает действие: для каждой
    встреченной цены остаётся первый (самый свежий по порядку матчера) источник.
    """
    out, seen = [], set()
    for cand in candidates:
        key = (cand["price"], norm_unit(cand["unit"]))
        if key in seen:
            continue
        seen.add(key)
        out.append(cand)
        if len(out) >= max(1, limit):
            break
    return out


def build_decisions(positions, *, sheet_name, ws, targets, only_smr=False,
                    max_options=MAX_DECISION_OPTIONS, source_lookup=None):
    """Собрать строки A..K для листа решений.

    :param positions: список позиций strict_policy.classify().
    :param sheet_name: имя листа входного КП (для колонки A).
    :param ws: рабочий лист входного КП (только чтение целевых ячеек).
    :param targets: [{'column': int, 'component': 'total'|'mat'|'work'}].
    :param source_lookup: optional callable(option) -> dict|None|False.
        Возвращает подтверждённую строку БД (id/name_key/unit/...) или False,
        если строку нельзя подтвердить однозначно.
    :return: (rows, unsupported)
    """
    rows, unsupported = [], []
    seen_rows = set()
    for pos in positions or []:
        item = pos.get("item") or {}
        state = pos.get("state")
        name = str(item.get("name") or "")
        if state in ("Подтверждена", "Нет аналога в выбранном диапазоне"):
            continue
        if pos.get("no_analogue"):
            continue
        manual_close = bool(pos.get("close") and source_lookup and pos.get("_allowed_keys"))
        if pos.get("close") and not manual_close:
            unsupported.append(_unsupported(pos, "не удалось проверить строку близкого аналога"))
            continue
        if pos.get("special"):
            unsupported.append(_unsupported(
                pos, "особые условия в наименовании (НДС/материалы/монтаж/доставка и т.п.) "
                     "не подтверждены — действие не создаётся"))
            continue
        if pos.get("internal_basis"):
            unsupported.append(_unsupported(
                pos, "основание — внутренняя ссылка на ячейку книги; независимый источник "
                     "не подтверждён — действие не создаётся"))
            continue
        if pos.get("has_formula"):
            unsupported.append(_unsupported(
                pos, "цена задана формулой — формула и её ячейки не перезаписываются; "
                     "действие не создаётся"))
            continue

        options = list(pos.get("options") or [])
        if not options:
            unsupported.append(_unsupported(pos, "нет вариантов с подтверждённым источником"))
            continue
        allowed = pos.get("_allowed_keys")
        item_unit = str(item.get("unit") or "").strip()
        made_for_pos = 0
        reasons = []
        option_skips = []

        for target in targets or []:
            comp = _normal_component(target.get("component"))
            if comp is None:
                continue
            if only_smr and comp != COMP_WORK:
                continue
            info = target_info(ws, item.get("row"), target.get("column"))
            if not info["ok"]:
                reasons.append(info["reason"])
                continue
            if info["original"] is None:
                reasons.append("исходное значение целевой ячейки не сериализуется")
                continue
            # Действие возможно только от известной положительной числовой
            # исходной цены. Формула, пусто, ноль и текст — не действие.
            if _original_number(info["original"]) is None:
                reasons.append("исходная цена не является известным положительным числом")
                continue
            candidates = []
            for option in options:
                verified_ok, verified = _verified_lookup(option, source_lookup)
                if not verified_ok:
                    option_skips.append(verified)
                    continue
                if isinstance(verified, dict):
                    option = verified
                if manual_close:
                    if option.get("role") != "близкая позиция":
                        continue
                    option = dict(option, role="выбор специалиста")
                price, why = _source_problem(option, comp, item, allowed_keys=allowed)
                if price is None:
                    option_skips.append(why)
                    continue
                cand_unit = str(_option_unit(option) or "").strip()
                # Сравнение обязано идти в том же компоненте и той же единице,
                # что и целевая ячейка.
                if not item_unit or norm_unit(cand_unit) != norm_unit(item_unit):
                    option_skips.append("единица источника не совпадает с единицей целевой ячейки")
                    continue
                ok, guard_reason = _choice_guard(info["original"], price)
                if not ok:
                    option_skips.append(guard_reason)
                    continue
                candidates.append({
                    "price": price,
                    "unit": cand_unit,
                    "object": str(_option_object(option) or "").strip(),
                    "fname": str(_option_file(option) or "").strip(),
                    "source_sheet": str(_option_sheet(option) or "").strip(),
                    "source_row": int(_option_row(option)),
                    "source_name": str(option.get("name") or ""),
                    "component": comp,
                })
            if not candidates:
                reasons.append("нет проверенного варианта с ценой строго ниже исходной")
                if option_skips:
                    reasons.append("варианты: " + "; ".join(dict.fromkeys(option_skips)))
                continue
            for cand in _unique_by_price(candidates, max_options):
                key = (str(sheet_name), info["coord"], cand["component"], cand["price"],
                       norm_unit(cand["unit"]), cand["fname"], cand["source_sheet"], cand["source_row"])
                if key in seen_rows:
                    continue
                seen_rows.add(key)
                rows.append({
                    "target_sheet": str(sheet_name),
                    "target_cell": info["coord"],
                    "name": safe_text((name + " — близкий аналог: " + cand["source_name"]) if manual_close else name),
                    "object": safe_text(cand["object"]),
                    "fname": safe_text(cand["fname"]),
                    "component": COMPONENT_TITLES.get(cand["component"], cand["component"]),
                    "price": cand["price"],
                    "unit": safe_text(cand["unit"]),
                    "state": STATE_PROPOSED,
                    "source": safe_text(f"{cand['source_sheet']}!{cand['source_row']}"),
                    "original": info["original"],
                })
                made_for_pos += 1

        if not made_for_pos:
            reason = "; ".join(dict.fromkeys(reasons or ["действие не создано"]))
            unsupported.append(_unsupported(pos, reason, option_skips))
        elif option_skips:
            unsupported.append(_unsupported(
                pos, "часть вариантов пропущена: " + "; ".join(dict.fromkeys(option_skips)),
                option_skips, partial=True))
    return rows, unsupported


def build_suggestions(positions, *, only_smr=False, max_options=MAX_DECISION_OPTIONS,
                      component=None, source_lookup=None):
    """Подсказки по близким позициям: НЕ действия, но с реальным объектом,
    точным именем файла КП и ценой/единицей выбранного компонента.

    Несколько цен показываются несколькими вариантами; минимум не выбирается.
    Варианты без объекта/файла/листа/строки/единицы/цены отбрасываются.
    """
    comp = _normal_component(component) or (COMP_WORK if only_smr else COMP_TOTAL)
    out, order = {}, []
    for pos in positions or []:
        if not pos.get("close"):
            continue
        item = pos.get("item") or {}
        key = item.get("row")
        if key not in out:
            out[key] = []
            order.append(key)
        item_unit = str(item.get("unit") or "").strip()
        for option in (pos.get("options") or []):
            verified_ok, verified = _verified_lookup(option, source_lookup)
            if not verified_ok:
                continue
            if isinstance(verified, dict):
                option = verified
            obj = _option_object(option)
            fname = _option_file(option)
            unit = _option_unit(option)
            sheet = _option_sheet(option)
            row = _option_row(option)
            price = component_value(option, comp)
            if not all(str(x or "").strip() for x in (obj, fname, unit, sheet)):
                continue
            if item_unit and norm_unit(unit) != norm_unit(item_unit):
                continue
            try:
                row = int(row)
            except (TypeError, ValueError):
                continue
            if row <= 0 or price is None:
                continue
            out[key].append({
                "price": price, "unit": str(unit).strip(),
                "rec": {
                    "row": key, "name": item.get("name"), "unit": str(unit).strip(),
                    "component": COMPONENT_TITLES.get(comp, comp), "price": price,
                    "object": str(obj).strip(), "fname": str(fname).strip(),
                    "source_sheet": str(sheet).strip(), "source_row": row,
                    "state": STATE_HINT,
                },
            })
    result = []
    for key in order:
        result.extend(_unique_by_price(out[key], max_options))
    return [x["rec"] for x in result]


# ------------------------------------------------------------------ лист решений

def unique_sheet_name(wb, base=REVIEW_SHEET_BASE):
    name = base
    i = 2
    while name in wb.sheetnames:
        name = f"{base} {i}"
        i += 1
    return name


def bind_review_range(wb, sheet_name, last_row):
    """Книжное (workbook-scoped) имя на всю таблицу, включая A1."""
    from openpyxl.workbook.defined_name import DefinedName
    escaped = str(sheet_name).replace("'", "''")
    last_row = max(4, int(last_row))
    ref = f"'{escaped}'!$A$1:$K${last_row}"
    dn = DefinedName(DEFINED_NAME, attr_text=ref)
    names = wb.defined_names
    try:
        names[DEFINED_NAME] = dn              # openpyxl >= 3.1 (dict-like)
    except TypeError:
        try:
            names.append(dn)                  # старые версии (list-like)
        except Exception:
            # последний совместимый путь: удалить одноимённое и добавить
            try:
                del names[DEFINED_NAME]
            except Exception:
                pass
            names.append(dn)
    return ref


DEFAULT_INSTRUCTIONS = (
    "Заполните решение по строкам ниже: выбранную цену можно принять только как предложение; "
    "цены, формулы и пустые ячейки исходного КП не изменяются. "
    "Колонка K хранит исходное значение: E: — пусто, N: — число, F: — формула. "
    "Строка 3 зарезервирована под кнопки; макросы в этот файл не входят."
)


def write_review_sheet(wb, rows, *, sheet_name=None, instructions=None):
    """Создать видимый уникально названный лист решений.

    A1 — магия, A2 — инструкция, A3 — резерв под кнопки, A4 — шапка,
    A5..K — только действительные строки. Возвращает (имя листа, ref имени).

    Здесь же — защита на стороне записи: строки без известной положительной
    числовой исходной цены, с формулой/пустой/нулевой исходной ценой, с
    равной или более высокой предлагаемой ценой, а также справочные строки
    отбрасываются, даже если попали в ``rows`` в обход build_decisions().
    """
    from openpyxl.styles import Alignment, Font, PatternFill

    name = sheet_name or unique_sheet_name(wb)
    if name in wb.sheetnames:
        raise DecisionError(f"Лист «{name}» уже существует")
    ws = wb.create_sheet(name)
    ws.sheet_state = "visible"

    ws["A1"] = MAGIC
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = instructions or DEFAULT_INSTRUCTIONS
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A2"].font = Font(size=10, color="444444")
    # строка 3 намеренно пустая: родительская упаковка размещает здесь кнопки;
    # текст в неё не пишем и «фальшивых» кнопок не создаём.
    ws.row_dimensions[2].height = 46
    ws.row_dimensions[3].height = 24
    try:
        ws.merge_cells("A2:K2")
    except Exception:
        pass

    head_fill = PatternFill("solid", fgColor="D9E1F2")
    for col, title in enumerate(HEADERS, 1):
        c = ws.cell(row=4, column=col, value=title)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")

    safe_rows = [rec for rec in (rows or []) if _row_actionable(rec)]
    for r, rec in enumerate(safe_rows, 5):
        values = (
            rec.get("target_sheet"), rec.get("target_cell"), rec.get("name"),
            rec.get("object"), rec.get("fname"), rec.get("component"),
            rec.get("price"), rec.get("unit"), rec.get("state"),
            rec.get("source"), rec.get("original"),
        )
        for c, value in enumerate(values, 1):
            if c in (1, 2, 3, 4, 5, 6, 8, 9, 10, 11):
                value = safe_text(value)
            cell = ws.cell(row=r, column=c, value=value)
            cell.alignment = Alignment(wrap_text=(c in (3, 4, 5, 10, 11)), vertical="top")
        ws.cell(row=r, column=7).number_format = "#,##0.00"

    widths = {"A": 16, "B": 11, "C": 46, "D": 18, "E": 38, "F": 14,
              "G": 15, "H": 9, "I": 13, "J": 18, "K": 30}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A5"

    last_row = max(4, 4 + len(safe_rows))
    ref = bind_review_range(wb, name, last_row)
    return name, ref


# ------------------------------------------------------------------ короткие примечания

def short_note(pos, *, reference_price=None, options_count=None):
    """Короткая заметка вместо длинного текста; подробности уходят в комментарий."""
    state = str(pos.get("state") or "Требует решения")
    parts = [f"Статус: {state}"]
    if reference_price is not None:
        try:
            parts.append(f"в охвате {float(reference_price):,.2f}".replace(",", " "))
        except (TypeError, ValueError):
            pass
    if options_count:
        parts.append(f"вариантов: {options_count}")
    if state != "Подтверждена":
        parts.append("подробности в примечании")
    s = " · ".join(parts)
    return s[:240]


def detail_text(pos, main_note, alt_note, unsupported_reason=None):
    """Полный текст для комментария (длинные пояснения и варианты)."""
    chunks = [str(main_note or "").strip()]
    if alt_note:
        chunks.append(str(alt_note).strip())
    if _contractor_below_reference(pos):
        chunks.append("Цена подрядчика ниже сопоставимой — изменение не предлагается.")
    if unsupported_reason:
        chunks.append("Решение недоступно: " + str(unsupported_reason).strip())
    text = "\n\n".join(x for x in chunks if x)
    return text[:32000]


def set_comment(cell, text, author="Тендер-бот"):
    """Добавить/дополнить комментарий, не затирая уже существующий."""
    from openpyxl.comments import Comment
    if not text:
        return False
    old = getattr(cell, "comment", None)
    if old is not None and getattr(old, "text", None):
        if text not in old.text:
            text = old.text.rstrip() + "\n\n— — —\n" + text
        text = text[:32000]
    comment = Comment(text, author)
    comment.width = 420
    comment.height = 260
    cell.comment = comment
    return True


# ------------------------------------------------------------------ решения прямо в строке КП (без макросов)
#
# Вместо VBA-кнопок: в строке позиции выпадающий список «Принять/Отклонить»
# (проверка данных Excel) и колонка с предлагаемой ценой. Ячейка цены КП
# получает формулу =ЕСЛИ(решение="Принять"; предлагаемая; исходное значение).
# Пока решение не выбрано или выбрано «Отклонить», в ячейке остаётся прежняя цена.

DECISION_ACCEPT = "Принять"
DECISION_REJECT = "Отклонить"
SHORT_COMPONENT = {COMP_TOTAL: "", COMP_MAT: "мат.", COMP_WORK: "раб."}


def _cut(value, limit):
    s = re.sub(r"\s+", " ", str(value or "")).strip()
    return s if len(s) <= limit else s[:limit - 1].rstrip() + "…"


def _price_ru(value):
    try:
        s = f"{float(value):,.2f}".replace(",", " ").replace(".", ",")
    except (TypeError, ValueError):
        return "—"
    return s[:-3] if s.endswith(",00") else s


def _component_key(title):
    for k, v in COMPONENT_TITLES.items():
        if v == title:
            return k
    return _normal_component(title) or COMP_TOTAL


def pick_inline_offers(decision_rows):
    """Строки build_decisions → {номер строки КП: {"targets": {coord: rec}, "extra": n}}.

    На каждую целевую ячейку берётся ПЕРВЫЙ вариант (порядок матчера — самый
    свежий источник); остальные варианты остаются в примечании и считаются в extra.
    Недействительные строки (исходная цена не положительная/числовая, цена не
    строго ниже, справочная строка) пропускаются и здесь — защита на записи.
    """
    from openpyxl.utils.cell import coordinate_from_string
    out = {}
    for rec in decision_rows or []:
        if not _row_actionable(rec):
            continue
        coord = str(rec.get("target_cell") or "")
        try:
            letters, row = coordinate_from_string(coord)
        except Exception:
            continue
        slot = out.setdefault(row, {"targets": {}, "extra": 0})
        if coord in slot["targets"]:
            slot["extra"] += 1
        else:
            slot["targets"][coord] = rec
    return out


def _contractor_below_reference(pos):
    """Описательно: цена подрядчика строго ниже сопоставимой.

    Направление берётся из текста сравнения (``(-12.3%)``), а не из догадок:
    так одинаково работают итог и режим «только СМР». Это НЕ действие —
    только пояснение, почему повышение не предлагается.
    """
    m = re.search(r"\(\s*([+-]?\d+(?:[.,]\d+)?)\s*%\s*\)", str((pos or {}).get("basis") or ""))
    if not m:
        return False
    try:
        return float(m.group(1).replace(",", ".")) < 0
    except (TypeError, ValueError):
        return False


def compact_note(pos, offer=None, suggestion=None):
    """Короткая строка для столбца M (одна строка, без «подробностей»).

    Для позиции с предложением: «<статус>: <объект> · КП «<файл>» · <цена> ₽/<ед.>».
    Для позиции, где цена подрядчика ниже сопоставимой, — только описание
    «ниже сопоставимой»; повышение никогда не предлагается.
    """
    state = str(pos.get("state") or "Требует решения")
    if state == "Подтверждена":
        return "✓ Подтверждена"
    prefix = "Близкий аналог" if pos.get("close") else (
        "Цена отличается" if state == "Цена отличается" else state)
    recs = list((offer or {}).get("targets", {}).values())
    if not recs and suggestion:
        recs = [suggestion]
    if recs:
        first = recs[0]
        prices = []
        for rec in recs:
            short = SHORT_COMPONENT.get(_component_key(rec.get("component")), "")
            prices.append((short + " " if short else "") + _price_ru(rec.get("price")))
        unit = str(first.get("unit") or "ед.").lstrip("'")
        text = (f"{prefix}: {_cut(display_object(str(first.get('object') or '').lstrip(chr(39))), 32)}"
                f" · КП «{_cut(str(first.get('fname') or '').lstrip(chr(39)), 40)}»"
                f" · {' + '.join(prices)} ₽/{unit}")
        extra = (offer or {}).get("extra", 0)
        if extra:
            text += f" (ещё {extra} в примечании)"
        if not offer:
            text += " — только справочно"
        return text
    if pos.get("no_analogue") or state.startswith("Нет аналога"):
        return "Нет аналога в охвате"
    if pos.get("reference_price") is not None:
        ref_txt = _price_ru(pos.get("reference_price"))
        if _contractor_below_reference(pos):
            return f"{prefix} · ниже сопоставимой ({ref_txt} ₽) · см. примечание"
        return f"{prefix} · в охвате {ref_txt} ₽ · см. примечание"
    return f"{prefix} · см. примечание"


def _inline_price_formula(row, decision_col_letter, offer_col_letter, original_literal):
    """Формула ЕСЛИ с неизменяемым литералом исходной цены и «потолком».

    Принимаемая цена применяется только если она — число, положительна и
    СТРОГО ниже исходной. Если редактируемую ячейку предложения подняли выше
    исходной, затёрли текстом или оставили пустой, формула возвращает
    неизменяемый числовой литерал исходной цены. Ссылки на целевую ячейку нет:
    исходная цена зашита литералом и не может быть подменена.
    """
    dref = f"${decision_col_letter}{row}"
    oref = f"${offer_col_letter}{row}"
    return (f'=IF(AND({dref}="{DECISION_ACCEPT}",ISNUMBER({oref}),'
            f'{oref}>0,{oref}<{original_literal}),{oref},{original_literal})')


def _original_expr(original):
    """Совместимое имя: безопасный литерал исходной цены или None.

    В отличие от прежнего поведения пустая ячейка/формула/ноль больше не
    превращаются в выражение «0»/«(формула)»: такие строки недействительны.
    """
    return _original_numeric_literal(original)


def apply_inline_decisions(ws, offers, *, decision_col, price_cols, first_row, last_row):
    """Записать в лист КП выпадающие списки и формулы цен.

    :param offers: результат pick_inline_offers().
    :param price_cols: {ключ компонента: номер колонки «предлагаемая цена»}.
    :return: число строк с решением.

    Потолок обеспечивается на уровне формулы: исходная цена зашита
    неизменяемым числовым литералом, а принимаемая цена применяется только
    если это число строго ниже исходной. Поднятая/текстовая/пустая ячейка
    предложения не может применить цену выше исходной. Для строк, где нет
    известной положительной числовой исходной цены или цена не строго ниже,
    не создаются ни формула, ни выпадающий список.
    """
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import column_index_from_string, get_column_letter
    from openpyxl.utils.cell import coordinate_from_string
    from openpyxl.worksheet.datavalidation import DataValidation

    dcol = get_column_letter(decision_col)
    dv = DataValidation(type="list", formula1=f'"{DECISION_ACCEPT},{DECISION_REJECT}"',
                        allow_blank=True, showErrorMessage=True,
                        errorTitle="Решение", error="Выберите «Принять» или «Отклонить».",
                        promptTitle="Решение по цене",
                        prompt="Принять — в ячейку цены встанет предлагаемая цена. "
                               "Отклонить или пусто — останется цена КП.",
                        showInputMessage=True)
    ask_fill = PatternFill("solid", fgColor="FFF2CC")
    made = 0
    touched_cols = set()

    def _row_no(value):
        try:
            return int(value)
        except (TypeError, ValueError):
            return 10 ** 9

    for row_key, slot in sorted((offers or {}).items(), key=lambda kv: _row_no(kv[0])):
        try:
            row = int(row_key)
        except (TypeError, ValueError):
            continue
        if row <= 0:
            continue
        written = False
        for coord, rec in (slot or {}).get("targets", {}).items():
            if not _row_actionable(rec):
                continue
            comp = _component_key(rec.get("component"))
            # Только колонка того же компонента: никакого переноса цены
            # «итог» в колонку материалов/работы.
            pcol = price_cols.get(comp)
            if pcol is None:
                continue
            literal = _original_numeric_literal(rec.get("original"))
            if literal is None:
                continue
            try:
                letters, _ = coordinate_from_string(str(coord))
                target = ws[coord]
            except Exception:
                continue
            if isinstance(target, MergedCell):
                continue
            offer_letter = get_column_letter(pcol)
            pc = ws.cell(row=row, column=pcol, value=rec.get("price"))
            pc.number_format = "#,##0.00"
            pc.font = Font(bold=True, color="1F6FEB")
            pc.alignment = Alignment(vertical="top")
            target.value = _inline_price_formula(row, dcol, offer_letter, literal)
            touched_cols.add(column_index_from_string(letters))
            written = True
        if written:
            dc = ws.cell(row=row, column=decision_col)
            dc.fill = ask_fill
            dc.alignment = Alignment(horizontal="center", vertical="top")
            dc.font = Font(bold=True)
            dv.add(dc.coordinate)
            made += 1
    if not made:
        return 0
    ws.add_data_validation(dv)
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="E7E6E6")
    rng = " ".join(f"{get_column_letter(c)}{first_row}:{get_column_letter(c)}{last_row}"
                   for c in sorted(touched_cols | {decision_col} | set(price_cols.values())))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'${dcol}{first_row}="{DECISION_ACCEPT}"'], fill=green, stopIfTrue=True))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'${dcol}{first_row}="{DECISION_REJECT}"'], fill=grey, stopIfTrue=True))
    return made
