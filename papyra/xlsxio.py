"""Reading and writing spreadsheets: .xlsx/.xlsm (openpyxl), .xls (xlrd),
.csv / .tsv, and plain export helpers."""
from __future__ import annotations

import csv
import datetime as _dt
import os

from . import numfmt
from .formula import col_to_name
from .workbook import (DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, DEFAULT_STYLE,
                       Style, Workbook, new_workbook)

XLSX_EXT = {".xlsx", ".xlsm", ".xltx"}
XLS_EXT = {".xls", ".xlt"}
CSV_EXT = {".csv", ".tsv", ".txt"}
ALL_SHEET_EXT = XLSX_EXT | XLS_EXT | CSV_EXT


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def _argb_to_hex(color) -> str:
    if color is None:
        return ""
    rgb = getattr(color, "rgb", None)
    if isinstance(rgb, str) and len(rgb) in (6, 8):
        hexpart = rgb[-6:]
        if getattr(color, "type", "") == "theme":
            return ""
        return "#" + hexpart.lower()
    return ""


def _hex_to_argb(hexstr: str) -> str | None:
    if not hexstr:
        return None
    h = hexstr.lstrip("#")
    if len(h) == 6:
        return "FF" + h.upper()
    return None


def width_to_px(chars: float) -> int:
    return max(24, int(round(chars * 7.0 + 5)))


def px_to_width(px: int) -> float:
    return round(max(0.5, (px - 5) / 7.0), 2)


def points_to_px(pt: float) -> int:
    return max(12, int(round(pt * 96 / 72.0)))


def px_to_points(px: int) -> float:
    return round(px * 72 / 96.0, 2)


# --------------------------------------------------------------------------
# xlsx
# --------------------------------------------------------------------------
def load_xlsx(path: str) -> Workbook:
    import openpyxl

    src = openpyxl.load_workbook(path, data_only=False, rich_text=False)
    wb = Workbook()
    wb.path = path
    for ws in src.worksheets:
        sh = wb.add_sheet(ws.title)
        sh.show_gridlines = bool(getattr(ws.sheet_view, "showGridLines", True))
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None and not _has_style(cell):
                    continue
                r, c = cell.row - 1, cell.column - 1
                cl = sh.cell(r, c, create=True)
                cl.raw = _from_openpyxl_value(cell.value)
                cl.style = _style_from_openpyxl(cell)
                sh.grow_to(r, c)
        for letter, dim in (ws.column_dimensions or {}).items():
            if dim.width:
                try:
                    idx = _col_letter_index(letter)
                except ValueError:
                    continue
                sh.col_widths[idx] = width_to_px(dim.width)
            if dim.hidden:
                try:
                    sh.hidden_cols.add(_col_letter_index(letter))
                except ValueError:
                    pass
        for idx, dim in (ws.row_dimensions or {}).items():
            if dim.height:
                sh.row_heights[idx - 1] = points_to_px(dim.height)
            if dim.hidden:
                sh.hidden_rows.add(idx - 1)
        for m in ws.merged_cells.ranges:
            sh.merges.append((m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1))
        fp = ws.freeze_panes
        if fp:
            from .formula import parse_a1
            rc = parse_a1(str(fp))
            if rc:
                sh.freeze = rc
        r2 = max(sh.row_count, ws.max_row + 20)
        sh.row_count = min(1048576, r2)
        sh.col_count = min(16384, max(sh.col_count, ws.max_column + 5))
    if not wb.sheets:
        wb.add_sheet("Sheet1")
    wb.invalidate()
    wb.modified = False
    return wb


def _col_letter_index(letter: str) -> int:
    from openpyxl.utils import column_index_from_string
    return column_index_from_string(letter) - 1


def _has_style(cell) -> bool:
    try:
        return bool(cell.has_style)
    except Exception:
        return False


def _from_openpyxl_value(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return v
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (_dt.datetime, _dt.date)):
        return v if isinstance(v, _dt.datetime) else _dt.datetime(v.year, v.month, v.day)
    if isinstance(v, _dt.time):
        return _dt.datetime(1899, 12, 30, v.hour, v.minute, v.second)
    return str(v)


def _style_from_openpyxl(cell) -> Style:
    st = DEFAULT_STYLE
    try:
        f = cell.font
        if f is not None:
            st = st.with_(
                bold=bool(f.bold), italic=bool(f.italic),
                underline=bool(f.underline), strike=bool(f.strike),
                font=f.name or st.font, size=float(f.sz or st.size),
                color=_argb_to_hex(f.color),
            )
        fill = cell.fill
        if fill is not None and getattr(fill, "fill_type", None) == "solid":
            st = st.with_(bg=_argb_to_hex(fill.fgColor))
        al = cell.alignment
        if al is not None:
            st = st.with_(
                halign=(al.horizontal or ""),
                valign=(al.vertical or "bottom"),
                wrap=bool(al.wrap_text),
                indent=int(al.indent or 0),
            )
        if cell.number_format and cell.number_format != "General":
            st = st.with_(fmt=cell.number_format)
        b = cell.border
        if b is not None:
            edges = ""
            for letter, side in (("t", b.top), ("b", b.bottom), ("l", b.left), ("r", b.right)):
                if side is not None and side.style:
                    edges += letter
            if edges:
                st = st.with_(border=edges)
    except Exception:
        pass
    return st


def save_xlsx(wb: Workbook, path: str):
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    out = openpyxl.Workbook()
    out.remove(out.active)
    thin = Side(style="thin", color="FF808080")
    for sh in wb.sheets:
        ws = out.create_sheet(title=sh.name[:31] or "Sheet")
        ws.sheet_view.showGridLines = sh.show_gridlines
        for (r, c), cl in sh.cells.items():
            if cl.raw == "" and cl.style == DEFAULT_STYLE:
                continue
            target = ws.cell(row=r + 1, column=c + 1)
            target.value = cl.raw if cl.raw != "" else None
            st = cl.style
            if st is not DEFAULT_STYLE:
                target.font = Font(
                    name=st.font, size=st.size, bold=st.bold, italic=st.italic,
                    underline=("single" if st.underline else None), strike=st.strike,
                    color=_hex_to_argb(st.color),
                )
                if st.bg:
                    argb = _hex_to_argb(st.bg)
                    if argb:
                        target.fill = PatternFill("solid", fgColor=argb)
                target.alignment = Alignment(
                    horizontal=st.halign or None,
                    vertical=st.valign if st.valign != "bottom" else None,
                    wrap_text=st.wrap or None, indent=st.indent or 0,
                )
                if st.fmt and st.fmt != numfmt.GENERAL:
                    target.number_format = st.fmt
                if st.border:
                    target.border = Border(
                        top=thin if "t" in st.border else None,
                        bottom=thin if "b" in st.border else None,
                        left=thin if "l" in st.border else None,
                        right=thin if "r" in st.border else None,
                    )
        for c, px in sh.col_widths.items():
            ws.column_dimensions[get_column_letter(c + 1)].width = px_to_width(px)
        for c in sh.hidden_cols:
            ws.column_dimensions[get_column_letter(c + 1)].hidden = True
        for r, px in sh.row_heights.items():
            ws.row_dimensions[r + 1].height = px_to_points(px)
        for r in sh.hidden_rows:
            ws.row_dimensions[r + 1].hidden = True
        for (r1, c1, r2, c2) in sh.merges:
            ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1,
                           end_row=r2 + 1, end_column=c2 + 1)
        fr, fc = sh.freeze
        if fr or fc:
            ws.freeze_panes = f"{get_column_letter(fc + 1)}{fr + 1}"
    if not out.worksheets:
        out.create_sheet("Sheet1")
    out.save(path)
    wb.path = path
    wb.modified = False


# --------------------------------------------------------------------------
# legacy .xls
# --------------------------------------------------------------------------
def load_xls(path: str) -> Workbook:
    import xlrd

    book = xlrd.open_workbook(path, formatting_info=False)
    wb = Workbook()
    wb.path = path
    datemode = book.datemode
    for s in book.sheets():
        sh = wb.add_sheet(s.name)
        for r in range(s.nrows):
            for c in range(s.ncols):
                cell = s.cell(r, c)
                v, fmt = _xlrd_value(cell, datemode)
                if v == "" or v is None:
                    continue
                cl = sh.cell(r, c, create=True)
                cl.raw = v
                if fmt:
                    cl.style = cl.style.with_(fmt=fmt)
                sh.grow_to(r, c)
        sh.row_count = max(sh.row_count, s.nrows + 20)
        sh.col_count = max(sh.col_count, s.ncols + 5)
    if not wb.sheets:
        wb.add_sheet("Sheet1")
    wb.invalidate()
    wb.modified = False
    return wb


def _xlrd_value(cell, datemode):
    import xlrd

    t = cell.ctype
    if t == xlrd.XL_CELL_EMPTY or t == xlrd.XL_CELL_BLANK:
        return "", None
    if t == xlrd.XL_CELL_TEXT:
        return cell.value, None
    if t == xlrd.XL_CELL_NUMBER:
        return float(cell.value), None
    if t == xlrd.XL_CELL_DATE:
        try:
            tup = xlrd.xldate_as_tuple(cell.value, datemode)
            if tup[:3] == (0, 0, 0):
                return _dt.datetime(1899, 12, 30, *tup[3:]), "hh:mm"
            return _dt.datetime(*tup), "yyyy-mm-dd"
        except Exception:
            return float(cell.value), None
    if t == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value), None
    if t == xlrd.XL_CELL_ERROR:
        return "#VALUE!", None
    return str(cell.value), None


# --------------------------------------------------------------------------
# csv
# --------------------------------------------------------------------------
def load_csv(path: str) -> Workbook:
    delim = "\t" if path.lower().endswith(".tsv") else None
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        sample = fh.read(8192)
        fh.seek(0)
        if delim is None:
            try:
                delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
            except csv.Error:
                delim = ","
        reader = csv.reader(fh, delimiter=delim)
        wb = new_workbook()
        wb.path = path
        sh = wb.sheets[0]
        sh.name = os.path.splitext(os.path.basename(path))[0][:31] or "Sheet1"
        for r, row in enumerate(reader):
            for c, text in enumerate(row):
                if text != "":
                    sh.set_raw(r, c, text)
    wb.invalidate()
    wb.modified = False
    return wb


def save_csv(wb: Workbook, path: str, sheet_index: int | None = None):
    sh = wb.sheets[sheet_index if sheet_index is not None else wb.active]
    r1, c1, r2, c2 = sh.used_range()
    delim = "\t" if path.lower().endswith(".tsv") else ","
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh, delimiter=delim)
        for r in range(0, r2 + 1):
            w.writerow([wb.display(sh, r, c) for c in range(0, c2 + 1)])


# --------------------------------------------------------------------------
# dispatch
# --------------------------------------------------------------------------
def load_any(path: str) -> Workbook:
    ext = os.path.splitext(path)[1].lower()
    if ext in XLSX_EXT:
        return load_xlsx(path)
    if ext in XLS_EXT:
        try:
            return load_xls(path)
        except Exception:
            from .comio import convert_legacy
            tmp = convert_legacy(path, ".xlsx")
            wb = load_xlsx(tmp)
            wb.path = path
            return wb
    if ext in CSV_EXT:
        return load_csv(path)
    raise ValueError(f"Unsupported spreadsheet format: {ext}")


def save_any(wb: Workbook, path: str):
    ext = os.path.splitext(path)[1].lower()
    if ext in XLSX_EXT:
        save_xlsx(wb, path)
    elif ext in CSV_EXT:
        save_csv(wb, path)
    elif ext in XLS_EXT:
        from .comio import save_as_legacy
        save_as_legacy(wb, path, save_xlsx, ".xlsx", 56)
    else:
        raise ValueError(f"Unsupported spreadsheet format: {ext}")


def sheet_to_html(wb: Workbook, sh, r1=None, c1=None, r2=None, c2=None,
                  with_headers=False) -> str:
    """Render a sheet region to HTML - used for PDF export and rich clipboard."""
    ur = sh.used_range()
    r1 = 0 if r1 is None else r1
    c1 = 0 if c1 is None else c1
    r2 = ur[2] if r2 is None else r2
    c2 = ur[3] if c2 is None else c2
    parts = ['<table cellspacing="0" cellpadding="4" '
             'style="border-collapse:collapse;font-family:Calibri;font-size:11pt">']
    if with_headers:
        parts.append("<tr><th></th>" + "".join(
            f'<th style="background:#f0f0f0;border:1px solid #bbb">{col_to_name(c)}</th>'
            for c in range(c1, c2 + 1)) + "</tr>")
    skip = set()
    for (m1, mc1, m2, mc2) in sh.merges:
        for r in range(m1, m2 + 1):
            for c in range(mc1, mc2 + 1):
                if (r, c) != (m1, mc1):
                    skip.add((r, c))
    for r in range(r1, r2 + 1):
        if r in sh.hidden_rows:
            continue
        parts.append("<tr>")
        if with_headers:
            parts.append(f'<td style="background:#f0f0f0;border:1px solid #bbb">{r + 1}</td>')
        for c in range(c1, c2 + 1):
            if c in sh.hidden_cols or (r, c) in skip:
                continue
            span = ""
            merge = sh.merge_at(r, c)
            if merge and (merge[0], merge[1]) == (r, c):
                rs, cs = merge[2] - merge[0] + 1, merge[3] - merge[1] + 1
                if rs > 1:
                    span += f' rowspan="{rs}"'
                if cs > 1:
                    span += f' colspan="{cs}"'
            st = sh.style(r, c)
            text = wb.display(sh, r, c)
            css = _style_to_css(st, wb.value_at(sh.name, r, c))
            parts.append(f'<td{span} style="{css}">{_esc(text)}</td>')
        parts.append("</tr>")
    parts.append("</table>")
    return "".join(parts)


def _esc(s: str) -> str:
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace("\n", "<br>") or "&nbsp;")


def _style_to_css(st: Style, value=None) -> str:
    css = [f"font-family:{st.font}", f"font-size:{st.size}pt",
           "border:1px solid #c8c8c8", "padding:3px 5px"]
    if st.bold:
        css.append("font-weight:bold")
    if st.italic:
        css.append("font-style:italic")
    deco = []
    if st.underline:
        deco.append("underline")
    if st.strike:
        deco.append("line-through")
    if deco:
        css.append("text-decoration:" + " ".join(deco))
    if st.color:
        css.append(f"color:{st.color}")
    if st.bg:
        css.append(f"background-color:{st.bg}")
    align = st.halign or ("right" if numfmt.right_aligned(value) else "left")
    css.append(f"text-align:{align}")
    css.append(f"vertical-align:{st.valign or 'bottom'}")
    if st.wrap:
        css.append("white-space:pre-wrap")
    else:
        css.append("white-space:nowrap")
    return ";".join(css)
