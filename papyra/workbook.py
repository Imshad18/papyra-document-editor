"""Workbook / sheet data model, independent of Qt.

A sheet stores sparse ``Cell`` records keyed by (row, col).  Values are
computed lazily with memoisation; editing any cell invalidates the cache so
the next paint recomputes what it needs.
"""
from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass, field, replace

from . import numfmt
from .formula import (ERR_CIRC, EvalContext, ExcelError, cell_name, evaluate,
                      parse_formula)

DEFAULT_ROWS = 200
DEFAULT_COLS = 40
DEFAULT_COL_WIDTH = 92
DEFAULT_ROW_HEIGHT = 22


@dataclass(frozen=True)
class Style:
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    font: str = "Calibri"
    size: float = 11.0
    color: str = ""            # "#rrggbb"
    bg: str = ""
    halign: str = ""           # left | center | right | ""
    valign: str = "bottom"
    wrap: bool = False
    fmt: str = numfmt.GENERAL
    border: str = ""           # any of "tblr" letters
    indent: int = 0

    def with_(self, **kw):
        return replace(self, **kw)


DEFAULT_STYLE = Style()


@dataclass
class Cell:
    raw: str = ""
    style: Style = DEFAULT_STYLE
    formula: object = None      # parsed AST cache
    comment: str = ""

    def is_formula(self):
        return isinstance(self.raw, str) and self.raw.startswith("=")


_NUM_RE = re.compile(r"^-?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$")
_PCT_RE = re.compile(r"^-?(\d+\.?\d*|\.\d+)\s*%$")
_CUR_RE = re.compile(r"^([$₹€£])\s*-?[\d,]+\.?\d*$")
_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%Y/%m/%d",
                 "%d %b %Y", "%b %d, %Y", "%d-%b-%Y")


def parse_input(text: str):
    """Turn raw typed text into a stored value + an implied number format."""
    if text is None:
        return "", None
    s = str(text)
    if s == "":
        return "", None
    if s.startswith("="):
        return s, None
    if s.startswith("'"):
        return s[1:], "@"
    t = s.strip()
    if _NUM_RE.match(t.replace(",", "")) and t.count(",") != len(t):
        try:
            return float(t.replace(",", "")), ("#,##0.00" if "," in t else None)
        except ValueError:
            pass
    if _PCT_RE.match(t):
        return float(t.rstrip("%").strip()) / 100.0, "0.00%"
    m = _CUR_RE.match(t)
    if m:
        return float(re.sub(r"[^\d.\-]", "", t)), f'"{m.group(1)}"#,##0.00'
    up = t.upper()
    if up in ("TRUE", "FALSE"):
        return up == "TRUE", None
    for f in _DATE_FORMATS:
        try:
            d = _dt.datetime.strptime(t, f)
            return d, "yyyy-mm-dd"
        except ValueError:
            continue
    for f in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%H:%M", "%H:%M:%S"):
        try:
            d = _dt.datetime.strptime(t, f)
            return d, ("hh:mm" if f.startswith("%H") else "yyyy-mm-dd hh:mm")
        except ValueError:
            continue
    return s, None


class Sheet:
    def __init__(self, name: str, workbook: "Workbook"):
        self.name = name
        self.wb = workbook
        self.cells: dict[tuple[int, int], Cell] = {}
        self.col_widths: dict[int, int] = {}
        self.row_heights: dict[int, int] = {}
        self.hidden_cols: set[int] = set()
        self.hidden_rows: set[int] = set()
        self.merges: list[tuple[int, int, int, int]] = []   # r1,c1,r2,c2
        self.row_count = DEFAULT_ROWS
        self.col_count = DEFAULT_COLS
        self.freeze = (0, 0)
        self.show_gridlines = True
        self.tab_color = ""

    # -- basic access ------------------------------------------------------
    def cell(self, r, c, create=False) -> Cell | None:
        key = (r, c)
        cl = self.cells.get(key)
        if cl is None and create:
            cl = Cell()
            self.cells[key] = cl
        return cl

    def raw(self, r, c):
        cl = self.cells.get((r, c))
        return cl.raw if cl else ""

    def style(self, r, c) -> Style:
        cl = self.cells.get((r, c))
        return cl.style if cl else DEFAULT_STYLE

    def set_raw(self, r, c, text):
        value, implied = parse_input(text)
        cl = self.cell(r, c, create=True)
        cl.raw = value
        cl.formula = None
        if implied and cl.style.fmt == numfmt.GENERAL:
            cl.style = cl.style.with_(fmt=implied)
        if value == "" and cl.style == DEFAULT_STYLE and not cl.comment:
            self.cells.pop((r, c), None)
        self.wb.invalidate()
        self.grow_to(r, c)

    def set_style(self, r, c, style: Style):
        cl = self.cell(r, c, create=True)
        cl.style = style
        if cl.raw == "" and style == DEFAULT_STYLE and not cl.comment:
            self.cells.pop((r, c), None)
        self.grow_to(r, c)

    def grow_to(self, r, c):
        if r + 1 > self.row_count:
            self.row_count = min(1048576, r + 40)
        if c + 1 > self.col_count:
            self.col_count = min(16384, c + 10)

    def used_range(self):
        if not self.cells:
            return 0, 0, 0, 0
        rows = [k[0] for k in self.cells]
        cols = [k[1] for k in self.cells]
        return min(rows), min(cols), max(rows), max(cols)

    def col_width(self, c):
        return self.col_widths.get(c, DEFAULT_COL_WIDTH)

    def row_height(self, r):
        return self.row_heights.get(r, DEFAULT_ROW_HEIGHT)

    def merge_at(self, r, c):
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None

    # -- structural edits --------------------------------------------------
    def insert_rows(self, at, count=1):
        newc = {}
        for (r, c), cl in self.cells.items():
            newc[(r + count if r >= at else r, c)] = cl
        self.cells = newc
        self.row_heights = {(r + count if r >= at else r): h
                            for r, h in self.row_heights.items()}
        self.row_count += count
        self.wb.invalidate()

    def delete_rows(self, at, count=1):
        newc = {}
        for (r, c), cl in self.cells.items():
            if at <= r < at + count:
                continue
            newc[(r - count if r >= at + count else r, c)] = cl
        self.cells = newc
        self.wb.invalidate()

    def insert_cols(self, at, count=1):
        newc = {}
        for (r, c), cl in self.cells.items():
            newc[(r, c + count if c >= at else c)] = cl
        self.cells = newc
        self.col_widths = {(c + count if c >= at else c): w
                           for c, w in self.col_widths.items()}
        self.col_count += count
        self.wb.invalidate()

    def delete_cols(self, at, count=1):
        newc = {}
        for (r, c), cl in self.cells.items():
            if at <= c < at + count:
                continue
            newc[(r, c - count if c >= at + count else c)] = cl
        self.cells = newc
        self.wb.invalidate()

    def clear_range(self, r1, c1, r2, c2, contents=True, formats=False):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cl = self.cells.get((r, c))
                if not cl:
                    continue
                if contents:
                    cl.raw = ""
                    cl.formula = None
                if formats:
                    cl.style = DEFAULT_STYLE
                if cl.raw == "" and cl.style == DEFAULT_STYLE and not cl.comment:
                    self.cells.pop((r, c), None)
        self.wb.invalidate()

    def sort_range(self, r1, c1, r2, c2, key_col, ascending=True, has_header=False):
        start = r1 + (1 if has_header else 0)
        rows = []
        for r in range(start, r2 + 1):
            rows.append([self.cells.pop((r, c), None) for c in range(c1, c2 + 1)])

        def sort_key(row):
            idx = key_col - c1
            cl = row[idx] if 0 <= idx < len(row) else None
            v = self.wb.value_of_cell(self, cl) if cl else None
            if v is None or v == "":
                return (2, 0, "")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return (0, float(v), "")
            return (1, 0, str(v).upper())

        rows.sort(key=sort_key, reverse=not ascending)
        for i, row in enumerate(rows):
            for j, cl in enumerate(row):
                if cl is not None:
                    self.cells[(start + i, c1 + j)] = cl
        self.wb.invalidate()


class Workbook:
    def __init__(self):
        self.sheets: list[Sheet] = []
        self.active = 0
        self._cache: dict[tuple[str, int, int], object] = {}
        self._visiting: set[tuple[str, int, int]] = set()
        self.path = ""
        self.modified = False

    # -- sheet management --------------------------------------------------
    def add_sheet(self, name=None, index=None) -> Sheet:
        name = name or self.unique_name("Sheet1")
        sh = Sheet(name, self)
        if index is None:
            self.sheets.append(sh)
        else:
            self.sheets.insert(index, sh)
        self.invalidate()
        return sh

    def unique_name(self, base="Sheet"):
        existing = {s.name.lower() for s in self.sheets}
        if base.lower() not in existing:
            return base
        stem = re.sub(r"\d+$", "", base) or "Sheet"
        i = len(self.sheets) + 1
        while f"{stem}{i}".lower() in existing:
            i += 1
        return f"{stem}{i}"

    def sheet_by_name(self, name) -> Sheet | None:
        if not name:
            return self.sheets[self.active] if self.sheets else None
        for s in self.sheets:
            if s.name.lower() == str(name).lower():
                return s
        return None

    def remove_sheet(self, index):
        if len(self.sheets) <= 1:
            return False
        self.sheets.pop(index)
        self.active = min(self.active, len(self.sheets) - 1)
        self.invalidate()
        return True

    def move_sheet(self, frm, to):
        sh = self.sheets.pop(frm)
        self.sheets.insert(to, sh)
        self.invalidate()

    # -- evaluation --------------------------------------------------------
    def invalidate(self):
        self._cache.clear()
        self.modified = True

    def max_row(self, sheet_name):
        sh = self.sheet_by_name(sheet_name)
        return (sh.used_range()[2] if sh and sh.cells else 0)

    def max_col(self, sheet_name):
        sh = self.sheet_by_name(sheet_name)
        return (sh.used_range()[3] if sh and sh.cells else 0)

    def value_at(self, sheet_name, row, col):
        sh = self.sheet_by_name(sheet_name)
        if sh is None:
            raise ExcelError("#REF!")
        key = (sh.name, row, col)
        if key in self._cache:
            return self._cache[key]
        cl = sh.cells.get((row, col))
        if cl is None or cl.raw == "":
            return None
        if not cl.is_formula():
            self._cache[key] = cl.raw
            return cl.raw
        if key in self._visiting:
            err = ExcelError(ERR_CIRC)
            self._cache[key] = err
            return err
        self._visiting.add(key)
        try:
            if cl.formula is None:
                cl.formula = parse_formula(cl.raw[1:])
            ctx = EvalContext(self, sh.name, row, col)
            val = evaluate(cl.formula, ctx)
            if isinstance(val, list):        # a bare range in a cell
                from .formula import _scalar
                val = _scalar(val)
        except ExcelError as e:
            val = e
        except RecursionError:
            val = ExcelError(ERR_CIRC)
        except Exception:
            val = ExcelError("#VALUE!")
        finally:
            self._visiting.discard(key)
        self._cache[key] = val
        return val

    def value_of_cell(self, sheet: Sheet, cell: Cell):
        for (r, c), cl in sheet.cells.items():
            if cl is cell:
                return self.value_at(sheet.name, r, c)
        return cell.raw

    def display(self, sheet: Sheet, row, col) -> str:
        v = self.value_at(sheet.name, row, col)
        if v is None:
            return ""
        st = sheet.style(row, col)
        return numfmt.format_value(v, st.fmt)


def new_workbook(sheet_count=1) -> Workbook:
    wb = Workbook()
    for i in range(max(1, sheet_count)):
        wb.add_sheet(f"Sheet{i + 1}")
    wb.modified = False
    return wb


def a1(row, col):
    return cell_name(row, col)
