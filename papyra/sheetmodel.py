"""Qt model/delegate layer over the workbook data model."""
from __future__ import annotations

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt
from PySide6.QtGui import QBrush, QColor, QFont
from PySide6.QtWidgets import (QCompleter, QLineEdit, QStyledItemDelegate)

from . import numfmt
from .formula import ExcelError, col_to_name, function_names
from .workbook import Sheet, Workbook


class SheetModel(QAbstractTableModel):
    def __init__(self, wb: Workbook, sheet: Sheet, parent=None):
        super().__init__(parent)
        self.wb = wb
        self.sheet = sheet

    # -- shape -------------------------------------------------------------
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.sheet.row_count

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.sheet.col_count

    def set_sheet(self, sheet: Sheet):
        self.beginResetModel()
        self.sheet = sheet
        self.endResetModel()

    def refresh(self):
        self.beginResetModel()
        self.endResetModel()

    def refresh_values(self):
        top = self.index(0, 0)
        bottom = self.index(self.rowCount() - 1, self.columnCount() - 1)
        self.dataChanged.emit(top, bottom)

    # -- data --------------------------------------------------------------
    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        sh = self.sheet

        if role == Qt.ItemDataRole.DisplayRole:
            merge = sh.merge_at(r, c)
            if merge and (merge[0], merge[1]) != (r, c):
                return ""
            return self.wb.display(sh, r, c)
        if role == Qt.ItemDataRole.EditRole:
            return raw_text(sh, r, c)
        if role == Qt.ItemDataRole.ToolTipRole:
            cl = sh.cells.get((r, c))
            bits = []
            if cl and cl.comment:
                bits.append(cl.comment)
            if cl and cl.is_formula():
                bits.append(cl.raw)
            v = self.wb.value_at(sh.name, r, c)
            if isinstance(v, ExcelError):
                bits.append(_error_help(v.text))
            return "\n".join(bits) or None

        st = sh.style(r, c)
        if role == Qt.ItemDataRole.FontRole:
            f = QFont(st.font, int(st.size))
            f.setPointSizeF(st.size)
            f.setBold(st.bold)
            f.setItalic(st.italic)
            f.setUnderline(st.underline)
            f.setStrikeOut(st.strike)
            return f
        if role == Qt.ItemDataRole.ForegroundRole:
            v = self.wb.value_at(sh.name, r, c)
            if isinstance(v, ExcelError):
                return QBrush(QColor("#c0392b"))
            if st.color:
                return QBrush(QColor(st.color))
            return None
        if role == Qt.ItemDataRole.BackgroundRole:
            if st.bg:
                return QBrush(QColor(st.bg))
            return None
        if role == Qt.ItemDataRole.TextAlignmentRole:
            v = self.wb.value_at(sh.name, r, c)
            h = {"left": Qt.AlignmentFlag.AlignLeft,
                 "center": Qt.AlignmentFlag.AlignHCenter,
                 "centerContinuous": Qt.AlignmentFlag.AlignHCenter,
                 "right": Qt.AlignmentFlag.AlignRight,
                 "justify": Qt.AlignmentFlag.AlignJustify}.get(
                     st.halign,
                     Qt.AlignmentFlag.AlignRight if numfmt.right_aligned(v)
                     else Qt.AlignmentFlag.AlignLeft)
            v_align = {"top": Qt.AlignmentFlag.AlignTop,
                       "center": Qt.AlignmentFlag.AlignVCenter,
                       "bottom": Qt.AlignmentFlag.AlignBottom}.get(
                           st.valign, Qt.AlignmentFlag.AlignVCenter)
            return int(h | v_align)
        return None

    def setData(self, index, value, role=Qt.ItemDataRole.EditRole):
        if role != Qt.ItemDataRole.EditRole or not index.isValid():
            return False
        self.sheet.set_raw(index.row(), index.column(), value)
        self.refresh_values()
        return True

    def flags(self, index):
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags
        return (Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
                | Qt.ItemFlag.ItemIsEditable)

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        if role == Qt.ItemDataRole.DisplayRole:
            return col_to_name(section) if orientation == Qt.Orientation.Horizontal \
                else str(section + 1)
        if role == Qt.ItemDataRole.TextAlignmentRole:
            return int(Qt.AlignmentFlag.AlignCenter)
        return None


def raw_text(sheet: Sheet, r: int, c: int) -> str:
    """The text shown when editing a cell - formulas verbatim, values as typed."""
    cl = sheet.cells.get((r, c))
    if cl is None or cl.raw == "":
        return ""
    if isinstance(cl.raw, str):
        return cl.raw
    st = sheet.style(r, c)
    import datetime as _dt
    if isinstance(cl.raw, _dt.datetime):
        if cl.raw.hour or cl.raw.minute:
            return cl.raw.strftime("%Y-%m-%d %H:%M")
        return cl.raw.strftime("%Y-%m-%d")
    if isinstance(cl.raw, bool):
        return "TRUE" if cl.raw else "FALSE"
    if isinstance(cl.raw, float):
        if cl.raw == int(cl.raw) and abs(cl.raw) < 1e15:
            return str(int(cl.raw))
        return repr(cl.raw)
    return str(cl.raw)


def _error_help(code: str) -> str:
    return {
        "#DIV/0!": "A formula divides by zero or an empty cell.",
        "#VALUE!": "A value has the wrong type for this operation.",
        "#REF!": "A reference points outside the sheet.",
        "#NAME?": "Unknown function or name.",
        "#N/A": "A lookup found no match.",
        "#NUM!": "The number is out of range for this function.",
        "#CIRC!": "Circular reference: the formula refers back to itself.",
    }.get(code, code)


class CellDelegate(QStyledItemDelegate):
    """Editor with function auto-completion for formulas."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._names = [n + "(" for n in function_names()]

    def createEditor(self, parent, option, index):
        editor = QLineEdit(parent)
        completer = QCompleter(self._names, editor)
        completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        editor.setCompleter(completer)
        editor.setFrame(False)
        return editor

    def setEditorData(self, editor, index):
        editor.setText(index.data(Qt.ItemDataRole.EditRole) or "")

    def setModelData(self, editor, model, index):
        model.setData(index, editor.text(), Qt.ItemDataRole.EditRole)
