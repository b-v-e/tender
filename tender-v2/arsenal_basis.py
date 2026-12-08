# -*- coding: utf-8 -*-
"""
Безопасный разбор «внутренних» обоснований вида «Калькуляция 1» / «Калькуляция 2».

Задача модуля — ответить на один вопрос: *чем документирована цена строки КП,
если в графе «Обоснование стоимости» написано «Калькуляция N»?* Ответ берётся
только из формул самой книги; догадки по названию листа, номеру блока или
похожести заголовка запрещены.

Почему это отдельный модуль
---------------------------
В одной книге могут лежать ДВЕ конфликтующие цепочки:

    лист «кп трест»        →  «кальк трест»
    лист «КП»              →  «кальк Арсенал»

Оба листа-калькуляции содержат блоки 1..10 с одинаковой нумерацией и почти
одинаковыми числами (кальк Арсенал — копия расчёта подрядчика, кальк трест —
та же калькуляция с примечаниями треста). Поэтому поиск «Калькуляция 1» по
номеру блока или по названию листа легко даёт не тот лист. Единственное
надёжное свидетельство связи — формула в ценовой ячейке той же строки:
    'КП'!K19 = 'кальк Арсенал'!H24
Если формулы нет (цена вбита числом), связь НЕ доказана, и модуль так и
пишет — «связь не подтверждена», даже когда в книге есть блок с таким номером.

Ключевое правило: внутренняя калькуляция — это НЕ внешний согласованный КП.
Она никогда не даёт статус «Подтверждена» и никогда не подставляется как
независимая цена. Максимум — «связь задокументирована формулой, источник
внутренний, независимо не подтверждено».

Интерфейс для process2.py
-------------------------
    import arsenal_basis

    res = arsenal_basis.lookup(path, sheet_name, row, basis_text,
                               price_cols=(mat_col, work_col))
    if res is not None:            # это метка «Калькуляция N»
        basis = arsenal_basis.to_strict_result(res)   # dict для strict_policy.classify
    else:
        basis = _strict.verify_basis(...)             # обычный путь без изменений

`lookup` возвращает None для любого текста, который не является чистой меткой
«Калькуляция N», поэтому встраивается одной веткой перед verify_basis и не
меняет поведение strict_policy.py / process2.py для остальных случаев.

Модуль ничего не пишет: ни в книгу, ни в БД.

Ограничения и точность
----------------------
* Пересчитываются только «школьные» формулы: числа, адреса, + - * /, скобки,
  SUM, ROUND. Всё остальное (VLOOKUP и пр.) даёт None — цена честно не
  показывается, а не выдумывается.
* Учитывается режим книги «точность как на экране» (calcPr fullPrecision="0"):
  без него итоги расходятся с Excel на копейки. Сверено с пересчётом
  LibreOffice по всем 580 ячейкам H/I/J/K обоих листов-калькуляций — расхождений нет.
* Примечания блока (колонки правее итоговой, в т.ч. СМР-ориентиры M24/M40)
  приводятся как справка из калькуляции; это не внешние согласованные КП.
"""
from __future__ import annotations

import os
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl

# Совпадает со strict_policy.STATE_REVIEW; дублируется, чтобы модуль не тянул
# за собой весь strict_policy (и не мог случайно изменить его поведение).
STATE_REVIEW = "Требует решения"
PRICE_EPS = 0.009

# Чистая метка: «Калькуляция 1», «калькуляция №2», «КАЛЬКУЛЯЦИЯ 10».
# Не совпадает с «Калькуляция 1.xlsx», «Калькуляция по потолкам», «КП ...».
RX_LABEL = re.compile(r"^\s*калькуляци\w*\s*№?\s*(\d{1,3})\s*$", re.I)

# Ссылка на ячейку, в т.ч. 'кальк Арсенал'!H24 и H24.
RX_REF = re.compile(
    r"(?:(?:'([^']+)'|([A-Za-zА-Яа-яЁё_][A-Za-zА-Яа-яЁё0-9_. ]*))!)?"
    r"\$?([A-Z]{1,3})\$?(\d{1,7})"
)
RX_NUM = re.compile(r"\d+(?:[.,]\d+)?")
RX_FUNC = re.compile(r"([A-Z]{2,10})\s*\(", re.I)
SHEET_MAX_ROWS = 4000
MAX_CHAIN = 12          # длина цепочки внутрилистовых ссылок
MAX_EVAL_DEPTH = 24     # глубина рекурсии вычислителя


# ------------------------------------------------------------------ утилиты

def norm_text(v: Any) -> str:
    if v is None:
        return ""
    s = str(v).replace("\u00a0", " ").replace("\u202f", " ")
    return re.sub(r"\s+", " ", s).strip()


def label_number(text: Any) -> Optional[int]:
    """Номер из чистой метки «Калькуляция N» или None."""
    m = RX_LABEL.match(norm_text(text))
    return int(m.group(1)) if m else None


def is_internal_calc_label(text: Any) -> bool:
    return label_number(text) is not None


def round_half_up(value: float, digits: int) -> float:
    """Округление как в Excel (half away from zero), без ошибок двоичных дробей."""
    import math
    factor = 10 ** digits
    x = value * factor
    return math.floor(abs(x) + 0.5 + 1e-7) / factor * (1 if x >= 0 else -1)


def _coord(row: int, col: int) -> str:
    from openpyxl.utils import get_column_letter
    return f"{get_column_letter(col)}{row}"


# ------------------------------------------------------------------ формулы

def cross_sheet_refs(formula: Any, sheet: str) -> List[Dict[str, str]]:
    """Все ссылки формулы на ДРУГИЕ листы этой книги (внешние книги — отдельно)."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return []
    out = []
    for m in RX_REF.finditer(formula):
        target = (m.group(1) or m.group(2) or "").strip()
        if not target or "[" in target or target.casefold() == str(sheet).casefold():
            continue   # внешняя книга ([1]Лист) — не внутренняя связь, см. external_links
        out.append({"formula": formula.strip(),
                    "cell": f"{m.group(3).upper()}{m.group(4)}",
                    "sheet": target})
    return out


def _same_sheet_ref(formula: Any) -> Optional[str]:
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    m = RX_REF.fullmatch(formula.strip()[1:].strip())
    if not m or m.group(1) or m.group(2):
        return None
    return f"{m.group(3).upper()}{m.group(4)}"


def resolve_label(book: "Workbook", sheet: str, text: Any,
                  depth: int = 0) -> Tuple[Optional[str], List[str]]:
    """
    Текст метки, если она сама задана формулой на тот же лист (=M19).
    Возвращает (текст, цепочку ячеек). Не разрешает ссылки на другие листы:
    метка обязана жить на том же листе, иначе это не метка обоснования.
    """
    if not isinstance(text, str):
        return None, []
    t = text.strip()
    if not t.startswith("="):
        return t or None, []
    if depth > 5:
        return None, []
    ref = _same_sheet_ref(t)
    if not ref:
        return None, []
    v = book.value(sheet, ref)
    inner, chain = resolve_label(book, sheet, v, depth + 1)
    if inner is None:
        return None, []
    return inner, [f"{sheet}!{ref}"] + chain


class Workbook:
    """Книга с ленивым доступом к значениям и вычислением простых формул."""

    def __init__(self, path: str, loaded=None):
        self.path = path
        self.wb = loaded if loaded is not None else openpyxl.load_workbook(path, data_only=False)
        self._names = {str(s).casefold(): s for s in self.wb.sheetnames}
        self._cache: Dict[Tuple[str, str], Any] = {}
        # «Точность как на экране» (calcPr fullPrecision="0"): Excel сохраняет в
        # ячейке уже округлённое по формату число, поэтому пересчёт обязан делать так же.
        calc = getattr(self.wb, "calculation", None)
        self.precision_as_displayed = bool(calc is not None and getattr(calc, "fullPrecision", True) is False)

    def close(self):
        try:
            self.wb.close()
        except Exception:
            pass

    def sheet(self, name: str):
        real = self._names.get(str(name).casefold(), name)
        return self.wb[real]

    def value(self, sheet: str, coord: str):
        return self.sheet(sheet)[coord].value

    def blocks(self, sheet: str) -> List[Dict[str, Any]]:
        """Блоки листа-калькуляции (кэш на книгу: их ищут для каждой строки КП)."""
        key = ("blocks", str(sheet).casefold())
        if key not in self._cache:
            self._cache[key] = find_blocks(self.sheet(sheet))
        return self._cache[key]

    @staticmethod
    def _decimals(number_format: Any) -> Optional[int]:
        if not isinstance(number_format, str) or not number_format:
            return None
        section = number_format.split(";")[0]
        if "general" in section.lower():
            return None
        m = re.search(r"\.([0#]+)", section)
        return len(m.group(1)) if m else 0

    def _apply_precision(self, sheet: str, coord: str, value: Optional[float]) -> Optional[float]:
        if value is None or not self.precision_as_displayed:
            return value
        digits = self._decimals(self.sheet(sheet)[coord].number_format)
        return value if digits is None else round_half_up(value, digits)

    # --- вычислитель: только арифметика, SUM и ROUND -------------------
    def number(self, sheet: str, coord: str, _depth: int = 0) -> Optional[float]:
        key = (str(sheet).casefold(), coord)
        if key in self._cache:
            return self._cache[key]
        if _depth > MAX_EVAL_DEPTH:
            return None
        self._cache[key] = None
        v = self.value(sheet, coord)
        if isinstance(v, bool):
            res = None
        elif isinstance(v, (int, float)):
            res = float(v)
        elif isinstance(v, str) and v.strip().startswith("="):
            try:
                res = self._eval(v.strip()[1:], sheet, _depth + 1)
            except Exception:
                res = None
            res = self._apply_precision(sheet, coord, res)
        elif v is None or (isinstance(v, str) and not v.strip()):
            res = 0.0
        else:
            res = None
        self._cache[key] = res
        return res

    def _eval(self, expr: str, sheet: str, depth: int) -> Optional[float]:
        # Состояние парсера локально: рекурсия через number() не должна его ломать.
        return _Parser(self, expr, sheet, depth).parse()


class _Parser:
    """Минимальный вычислитель: числа, адреса, + - * /, скобки, SUM, ROUND."""

    def __init__(self, book: "Workbook", expr: str, sheet: str, depth: int):
        self.book, self.expr = book, expr
        self.sheet, self.depth = sheet, depth
        self.pos = 0

    def parse(self) -> Optional[float]:
        val = self.sum()
        self.ws_()
        if self.pos != len(self.expr):
            return None
        return val

    def ws_(self):
        while self.pos < len(self.expr) and self.expr[self.pos] in " \t\r\n":
            self.pos += 1

    def peek(self) -> str:
        self.ws_()
        return self.expr[self.pos] if self.pos < len(self.expr) else ""

    def sum(self) -> Optional[float]:
        left = self.prod()
        while self.peek() in ("+", "-"):
            op = self.expr[self.pos]
            self.pos += 1
            right = self.prod()
            if left is None or right is None:
                return None
            left = left + right if op == "+" else left - right
        return left

    def prod(self) -> Optional[float]:
        left = self.unary()
        while self.peek() in ("*", "/"):
            op = self.expr[self.pos]
            self.pos += 1
            right = self.unary()
            if left is None or right is None:
                return None
            if op == "/":
                if abs(right) < 1e-12:
                    return None
                left = left / right
            else:
                left = left * right
        return left

    def unary(self) -> Optional[float]:
        if self.peek() in ("-", "+"):
            op = self.expr[self.pos]
            self.pos += 1
            v = self.unary()
            return None if v is None else (-v if op == "-" else v)
        return self.primary()

    def primary(self) -> Optional[float]:
        ch = self.peek()
        if ch == "(":
            self.pos += 1
            v = self.sum()
            if self.peek() != ")":
                return None
            self.pos += 1
            return v
        m = RX_FUNC.match(self.expr, self.pos)
        if m:
            name = m.group(1).upper()
            self.pos = m.end()
            args: List[Any] = [self.arg()]
            while self.peek() in (";", ","):
                self.pos += 1
                args.append(self.arg())
            if self.peek() != ")":
                return None
            self.pos += 1
            return self.apply(name, args)
        m = RX_NUM.match(self.expr, self.pos)
        if m:
            self.pos = m.end()
            return float(m.group(0).replace(",", "."))
        m = RX_REF.match(self.expr, self.pos)
        if m:
            self.pos = m.end()
            target = (m.group(1) or m.group(2) or "").strip() or self.sheet
            return self.book.number(target, f"{m.group(3).upper()}{m.group(4)}", self.depth + 1)
        return None

    def arg(self):
        """Аргумент функции: диапазон A1:A9 или выражение."""
        self.ws_()
        save = self.pos
        m = RX_REF.match(self.expr, self.pos)
        if m and self.expr[m.end():m.end() + 1] == ":":
            sheet = (m.group(1) or m.group(2) or "").strip() or self.sheet
            self.pos = m.end() + 1
            m2 = RX_REF.match(self.expr, self.pos)
            if not m2:
                self.pos = save
                return self.sum()
            self.pos = m2.end()
            return ("range", sheet,
                    f"{m.group(3).upper()}{m.group(4)}",
                    f"{m2.group(3).upper()}{m2.group(4)}")
        self.pos = save
        return self.sum()

    def apply(self, name: str, args: List[Any]) -> Optional[float]:
        if name == "SUM":
            total = 0.0
            for a in args:
                if isinstance(a, tuple) and a and a[0] == "range":
                    vals = self.range_values(a[1], a[2], a[3])
                    if vals is None:
                        return None
                    total += sum(vals)
                elif a is None:
                    return None
                elif isinstance(a, (int, float)):
                    total += float(a)
                else:
                    return None
            return total
        if name == "ROUND" and len(args) == 2:
            v, n = args
            if isinstance(v, (int, float)) and isinstance(n, (int, float)):
                return round_half_up(float(v), int(n))
            return None
        return None

    def range_values(self, sheet: str, a: str, b: str) -> Optional[List[float]]:
        from openpyxl.utils import column_index_from_string, get_column_letter
        sa, ra = re.match(r"([A-Z]+)(\d+)", a).groups()
        sb, rb = re.match(r"([A-Z]+)(\d+)", b).groups()
        c1, c2 = column_index_from_string(sa), column_index_from_string(sb)
        r1, r2 = int(ra), int(rb)
        if r1 > r2 or c1 > c2:
            return None
        out = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                v = self.book.number(sheet, f"{get_column_letter(c)}{r}", self.depth + 1)
                if v is None:
                    return None
                out.append(v)
        return out


# ------------------------------------------------------------------ лист-калькуляция

def find_blocks(ws) -> List[Dict[str, Any]]:
    """
    Блоки калькуляции: строка-заголовок (A = номер, B = название) и строка
    «ВСЕГО с НДС». Номер блока — это и есть N в «Калькуляция N».
    """
    headers = []
    for r in range(1, min(ws.max_row, SHEET_MAX_ROWS) + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        # Номер блока бывает и числом, и текстом «1»; «1.1» — уже позиция.
        if isinstance(a, bool):
            block_no = None
        elif isinstance(a, (int, float)):
            block_no = int(a) if float(a).is_integer() else None
        elif isinstance(a, str) and re.fullmatch(r"\s*\d{1,3}\s*", a):
            block_no = int(a.strip())
        else:
            block_no = None
        if block_no is not None and norm_text(b):
            headers.append({"block": block_no, "row": r, "title": norm_text(b)})
    blocks = []
    for i, h in enumerate(headers):
        end = headers[i + 1]["row"] - 1 if i + 1 < len(headers) else min(ws.max_row, SHEET_MAX_ROWS)
        total_row, total_label = None, ""
        for r in range(h["row"], end + 1):
            t = norm_text(ws.cell(r, 2).value)
            if t.lower().startswith("всего"):
                total_row, total_label = r, t
                break
        blocks.append({"block": h["block"], "header_row": h["row"], "end_row": end,
                       "title": h["title"], "total_row": total_row,
                       "total_label": total_label})
    return blocks


def block_at(blocks: Sequence[Dict[str, Any]], row: int) -> Optional[Dict[str, Any]]:
    for b in blocks:
        if b["header_row"] <= row <= b["end_row"]:
            return b
    return None


def price_columns(ws, upto_row: int) -> Tuple[Optional[int], Optional[int]]:
    """Колонки «Материалы» и «Работы» по тексту шапки над строкой."""
    mat = work = None
    for r in range(1, max(2, min(upto_row, 30))):
        for c in range(1, min(ws.max_column, 20) + 1):
            t = norm_text(ws.cell(r, c).value).lower()
            if not t or len(t) > 80:
                continue
            if "материал" in t and mat is None:
                mat = c
            elif "работ" in t and "цена" in t and work is None:
                work = c
    return mat, work


# ------------------------------------------------------------------ основная логика

def _trace_anchor(wb: Workbook, ws, sheet: str, start_row: int,
                  price_cols: Sequence[Optional[int]]) -> Dict[str, Any]:
    """
    Ищем ссылку на другой лист в ценовых ячейках строки. Прямая ссылка —
    приоритет. Если её нет, идём по внутрилистовой цепочке (не длиннее
    MAX_CHAIN) и помечаем связь как косвенную.
    """
    cols = [c for c in price_cols if c]
    if not cols:
        cols = list(range(7, min(ws.max_column, 14) + 1))
    anchors: List[Dict[str, Any]] = []
    chains: List[Dict[str, Any]] = []
    external: List[Dict[str, str]] = []
    for c in cols:
        coord = _coord(start_row, c)
        formula = ws[coord].value
        if isinstance(formula, str) and "[" in formula:
            external.append({"cell": coord, "formula": formula.strip()})
        direct = cross_sheet_refs(formula, sheet)
        if direct:
            for d in direct:
                anchors.append(dict(d, from_cell=coord, link="direct"))
            continue
        chain = [{"cell": coord, "formula": formula}] if isinstance(formula, str) else []
        cur_sheet, cur = sheet, _same_sheet_ref(formula)
        seen = {coord}
        while cur and cur not in seen and len(chain) <= MAX_CHAIN:
            seen.add(cur)
            v = wb.value(cur_sheet, cur)
            if isinstance(v, str) and v.strip().startswith("="):
                xs = cross_sheet_refs(v, cur_sheet)
                if xs:
                    chain.append({"cell": cur, "formula": v.strip()})
                    for d in xs:
                        anchors.append(dict(d, from_cell=cur, link="indirect",
                                            chain=[f"{cur_sheet}!{x['cell']}" for x in chain]))
                    break
                chain.append({"cell": cur, "formula": v.strip()})
                cur = _same_sheet_ref(v)
            else:
                break
        if chain and anchors:
            chains.append({"price_cell": coord, "chain": chain})
    return {"anchors": anchors, "chains": chains, "external": external}


HEADER_LIKE = ("комментари", "характеристик", "наименован", "ед.изм", "цена за ед", "всего, руб")


def _notes(wb: Workbook, sheet: str, block: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Примечания внутри блока (правее итоговой колонки K), без строки шапки."""
    ws = wb.sheet(sheet)
    out = []
    last = block["total_row"] or block["end_row"]
    for r in range(block["header_row"] + 1, last + 1):
        for c in range(12, min(ws.max_column, 16) + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str) or not v.strip():
                continue
            t = norm_text(v)
            if any(t.lower().startswith(h) for h in HEADER_LIKE):
                continue
            out.append({"cell": _coord(r, c), "text": t,
                        "kind": "benchmark" if "СМР" in t else "comment"})
    return out


def _fmt(v: Optional[float]) -> Optional[float]:
    return None if v is None else round_half_up(float(v), 2)


def fmt_ru(v: Optional[float]) -> str:
    """423.39 → «423,39»; 1615.82 → «1 615,82» (для текста обоснования)."""
    if v is None:
        return "—"
    s = f"{float(v):,.2f}".replace(",", " ")
    return s.replace(".", ",")


_WB_CACHE: Dict[Tuple[str, float], "Workbook"] = {}


def get_workbook(path: str) -> "Workbook":
    """Открытая книга по пути с кэшем: process2 обрабатывает десятки строк одной книги."""
    key = (os.path.abspath(path), os.path.getmtime(path))
    book = _WB_CACHE.get(key)
    if book is None:
        book = Workbook(path)
        _WB_CACHE[key] = book
        while len(_WB_CACHE) > 3:                    # не держим в памяти больше трёх книг
            old = next(iter(_WB_CACHE))
            _WB_CACHE.pop(old).close()
    return book


def lookup(workbook_path: str, sheet: str, row: int, basis_text: Any,
           price_cols: Sequence[Optional[int]] = (None, None),
           wb: Optional[Workbook] = None) -> Optional[Dict[str, Any]]:
    """
    Разобрать метку «Калькуляция N» в строке `row` листа `sheet`.

    Возвращает None, если текст — не чистая метка «Калькуляция N» (тогда
    process2 продолжает обычную проверку). Иначе — dict с полями:

      verdict            internal_calc_linked | internal_calc_partial |
                         internal_calc_unlinked | internal_calc_ambiguous
      label, label_number, label_resolved_from (если метка задана формулой =M19)
      calc_sheet, calc_block, calc_title, calc_rows (header..total)
      anchors            [{from_cell, formula, sheet, cell, link}]
      prices             {materials, works, total} — пересчёт формул калькуляции
      notes              примечания внутри блока (в т.ч. СМР-ориентиры M24/M40)
      discrepancies      [{cell, text}] — где цена КП не из калькуляции
      external_links     ссылки на другие книги ([1]Лист) — проверяются отдельно
      evidence           человекочитаемое обоснование
      independent_confirmed = False, is_external_approved_kp = False
    """
    try:
        wb = wb or get_workbook(workbook_path)
        ws = wb.sheet(sheet)
    except Exception:
        return None                      # книга/лист недоступны — пусть решает обычный путь
    label_text, label_chain = resolve_label(wb, sheet, basis_text)
    num = label_number(label_text)
    if num is None:
        return None
    mat_c, work_c = price_columns(ws, row - 1)
    given = [c for c in (price_cols or ()) if c]
    cols = given or [mat_c, work_c]
    # Если колонки цен не распознаны, сверять числа не с чем: остаются только формулы.
    check_cols = bool(given or (mat_c and work_c))
    trace = _trace_anchor(wb, ws, sheet, row, cols)
    res: Dict[str, Any] = {
        "verdict": "internal_calc_unlinked",
        "label": norm_text(label_text),
        "label_resolved_from": label_chain,
        "label_number": num,
        "source_sheet": sheet,
        "source_row": row,
        "calc_sheet": None,
        "calc_block": None,
        "calc_title": None,
        "calc_rows": None,
        "anchors": trace["anchors"],
        "chains": trace["chains"],
        "external_links": trace["external"],
        "prices": {"materials": None, "works": None, "total": None},
        "notes": [],
        "discrepancies": [],
        "independent_confirmed": False,
        "is_external_approved_kp": False,
        "workbook": os.path.basename(workbook_path),
    }

    targets = {}
    for a in trace["anchors"]:
        targets.setdefault(a["sheet"].casefold(), a)

    if not targets:
        ext = trace["external"]
        chain_txt = (f"Метка получена по формуле {' → '.join(label_chain)}. " if label_chain else "")
        mat_v = wb.number(sheet, _coord(row, mat_c)) if mat_c else None
        work_v = wb.number(sheet, _coord(row, work_c)) if work_c else None
        res["evidence"] = (
            chain_txt +
            f"«{res['label']}» — метка внутренней калькуляции, но в строке {row} листа "
            f"«{sheet}» нет ни одной формулы на лист-калькуляцию"
            + (f" (цены {_fmt(mat_v)} / {_fmt(work_v)} введены числами)" if mat_v or work_v else "")
            + (f"; есть ссылка на внешнюю книгу ({ext[0]['cell']}={str(ext[0]['formula']).lstrip('=')}) — "
               f"она проверяется отдельно, внутри этой книги калькуляции нет" if ext else "")
            + f". Связь с блоком №{num} не подтверждена; независимый документ в книге "
              f"не указан. Внутренняя калькуляция не является внешним согласованным КП."
        )
        return res

    if len(targets) > 1:
        res["verdict"] = "internal_calc_ambiguous"
        res["evidence"] = (
            f"«{res['label']}»: строка {row} листа «{sheet}» ссылается сразу на несколько "
            f"листов ({', '.join(sorted(a['sheet'] for a in trace['anchors']))}) — "
            f"однозначный источник не установлен, цена не подтверждается."
        )
        return res

    anchor = trace["anchors"][0]
    calc_sheet = wb.sheet(anchor["sheet"]).title
    res["calc_sheet"] = calc_sheet
    calc_ws = wb.sheet(calc_sheet)
    blocks = find_blocks(calc_ws)
    tgt_row = int(re.sub(r"\D", "", anchor["cell"]))
    blk = block_at(blocks, tgt_row)
    if blk is None:
        res["evidence"] = (
            f"«{res['label']}»: формула {anchor['from_cell']}={str(anchor['formula']).lstrip('=')} ведёт на "
            f"лист «{calc_sheet}»!{anchor['cell']}, но этот адрес не входит ни в один "
            f"блок калькуляции — связь не подтверждена."
        )
        return res

    res["calc_block"] = blk["block"]
    res["calc_title"] = blk["title"]
    res["calc_rows"] = [blk["header_row"], blk["total_row"] or blk["end_row"]]
    total_row = blk["total_row"]
    if total_row:
        res["prices"] = {
            "materials": _fmt(wb.number(calc_sheet, f"H{total_row}")),
            "works": _fmt(wb.number(calc_sheet, f"J{total_row}")),
            "total": _fmt(wb.number(calc_sheet, f"K{total_row}")),
        }
    res["notes"] = _notes(wb, calc_sheet, blk)

    label_ok = blk["block"] == num
    if not label_ok:
        res["discrepancies"].append({
            "cell": f"{sheet}!{anchor['from_cell']}",
            "text": f"метка «{res['label']}» указывает блок №{num}, "
                    f"а формула ведёт в блок №{blk['block']}"})

    # Сверка ценовых ячеек строки с числами калькуляции.
    pairs = [(mat_c, "materials"), (work_c, "works")]
    calc_prices = res["prices"]
    for col, kind in pairs:
        if not col or not check_cols:
            continue
        coord = _coord(row, col)
        raw = ws[coord].value
        val = wb.number(sheet, coord)
        ref = calc_prices.get(kind)
        if isinstance(raw, str) and raw.strip().startswith("="):
            continue  # формула: связь и так видна в anchors
        if val is None:
            continue
        if ref is None or abs(val - ref) > PRICE_EPS:
            res["discrepancies"].append({
                "cell": f"{sheet}!{coord}",
                "text": f"{coord} = {fmt_ru(val)} (число) ≠ {'работам' if kind == 'works' else 'материалам'} "
                        f"калькуляции {fmt_ru(ref)}"})

    linked = label_ok and not res["discrepancies"] and not res.get("external_links")
    res["verdict"] = "internal_calc_linked" if linked else "internal_calc_partial"

    a = anchor
    price_txt = (f"материалы {fmt_ru(res['prices']['materials'])} · работы {fmt_ru(res['prices']['works'])}"
                 f" · итого {fmt_ru(res['prices']['total'])}")
    block_txt = (f"лист «{calc_sheet}», блок №{blk['block']} «{blk['title']}», "
                 f"строки {blk['header_row']}–{blk['total_row'] or blk['end_row']}")
    parts = [f"«{res['label']}» — внутренняя калькуляция ({block_txt}).",
             f"Связь: {a['from_cell']}={str(a['formula']).lstrip('=')} → {calc_sheet}!{a['cell']}"
             + (" (косвенная, через " + " → ".join(a.get("chain") or []) + ")" if a["link"] == "indirect" else "")
             + ".",
             f"Пересчёт формул калькуляции: {price_txt}."]
    if linked:
        parts.append("Цены строки взяты из этой калькуляции; метка и блок совпадают.")
    else:
        parts.append("Расхождения: " + "; ".join(d["text"] for d in res["discrepancies"]) +
                     " — обоснование относится не ко всем ценам строки.")
    if res["notes"]:
        def _short(t):
            t = re.sub(r"\.{2,}$", ".", t.strip())
            return t if len(t) <= 220 else t[:217].rstrip() + "…"
        parts.append("Примечания калькуляции: " + "; ".join(
            f"{n['cell']}: {_short(n['text'])}" for n in res["notes"][:4]) + ".")
    parts.append("Источник внутренний (расчёт подрядчика), НЕ внешний согласованный КП; "
                 "независимого документа в книге нет — независимо не подтверждено.")
    if label_chain:
        parts.insert(0, f"Метка получена по формуле: {' → '.join(label_chain)}.")
    res["evidence"] = " ".join(parts)
    return res


def to_strict_result(res: Dict[str, Any]) -> Dict[str, Any]:
    """Привести результат lookup() к виду, который ждёт strict_policy.classify()."""
    return {
        "present": True,
        "state": STATE_REVIEW,          # внутренняя калькуляция никогда не «Подтверждена»
        "basis": res.get("evidence") or "",
        "reference_price": None,        # как независимая цена не подставляется
        "options": [],
        "doc_status": "internal_calc",
        "resolved": [],
        "special_confirmed": False,
        "internal_calc": {k: res.get(k) for k in
                          ("verdict", "label", "label_number", "calc_sheet", "calc_block",
                           "calc_title", "calc_rows", "prices", "discrepancies", "notes",
                           "anchors", "source_sheet", "source_row")},
        "independent_confirmed": False,
        "is_external_approved_kp": False,
    }
