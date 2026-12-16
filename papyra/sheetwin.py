"""The spreadsheet window."""
from __future__ import annotations

import copy
import datetime
import os

from PySide6.QtCore import (QItemSelectionModel, QModelIndex, QSize, Qt,
                            QUrl, Signal)
from PySide6.QtGui import (QAction, QActionGroup, QColor, QDesktopServices,
                           QFont, QGuiApplication, QKeySequence, QTextDocument)
from PySide6.QtPrintSupport import (QPrintDialog, QPrinter, QPrintPreviewDialog)
from PySide6.QtWidgets import (QAbstractItemView, QApplication, QColorDialog,
                               QComboBox, QDialog, QDialogButtonBox,
                               QFileDialog, QFontComboBox, QFormLayout,
                               QHBoxLayout, QHeaderView, QInputDialog, QLabel,
                               QLineEdit, QMainWindow, QMenu, QMessageBox,
                               QPushButton, QSlider, QTabBar, QTableView,
                               QToolBar, QVBoxLayout, QWidget, QCheckBox,
                               QSpinBox)

from . import icons, numfmt, settings, xlsxio
from .dialogs import (ChartDialog, FindReplaceDialog, FunctionBrowser,
                      NumberFormatDialog, PageSetupDialog, ShortcutsDialog)
from .formula import ExcelError, cell_name, col_to_name, parse_a1
from .pdfexport import PageSetup, export_workbook_pdf
from .sheetmodel import CellDelegate, SheetModel, raw_text
from .workbook import DEFAULT_STYLE, Sheet, Workbook, new_workbook

SHEET_FILTER = ("Workbook (*.xlsx);;Legacy Workbook (*.xls);;"
                "Macro-Enabled Workbook (*.xlsm);;"
                "CSV (Comma delimited) (*.csv);;"
                "Text (Tab delimited) (*.tsv);;All Files (*)")

QUICK_FORMATS = [
    ("General", numfmt.GENERAL), ("Number", "#,##0.00"), ("Currency", '"$"#,##0.00'),
    ("Rupee", '"₹"#,##0.00'), ("Percent", "0.00%"), ("Scientific", "0.00E+00"),
    ("Date", "yyyy-mm-dd"), ("Time", "hh:mm"), ("Text", "@"),
]

FILL_COLORS = ["#ffffff", "#fff2cc", "#fce4d6", "#e2efda", "#ddebf7", "#fbe5d6",
               "#d9d9d9", "#ffff00", "#92d050", "#00b0f0", "#ff0000", "#7030a0"]


class UndoStack:
    """Snapshot-based undo, which keeps structural edits honest."""

    LIMIT = 60

    def __init__(self):
        self.past: list[tuple[str, object]] = []
        self.future: list[tuple[str, object]] = []

    def snapshot(self, sheet: Sheet):
        return {
            "cells": {k: copy.copy(v) for k, v in sheet.cells.items()},
            "col_widths": dict(sheet.col_widths),
            "row_heights": dict(sheet.row_heights),
            "merges": list(sheet.merges),
            "hidden_rows": set(sheet.hidden_rows),
            "hidden_cols": set(sheet.hidden_cols),
            "row_count": sheet.row_count,
            "col_count": sheet.col_count,
            "freeze": sheet.freeze,
            "name": sheet.name,
        }

    def restore(self, sheet: Sheet, snap):
        sheet.cells = {k: copy.copy(v) for k, v in snap["cells"].items()}
        sheet.col_widths = dict(snap["col_widths"])
        sheet.row_heights = dict(snap["row_heights"])
        sheet.merges = list(snap["merges"])
        sheet.hidden_rows = set(snap["hidden_rows"])
        sheet.hidden_cols = set(snap["hidden_cols"])
        sheet.row_count = snap["row_count"]
        sheet.col_count = snap["col_count"]
        sheet.freeze = snap["freeze"]
        sheet.name = snap["name"]
        sheet.wb.invalidate()

    def push(self, label, sheet):
        self.past.append((label, self.snapshot(sheet)))
        if len(self.past) > self.LIMIT:
            self.past.pop(0)
        self.future.clear()

    def can_undo(self):
        return bool(self.past)

    def can_redo(self):
        return bool(self.future)


class SheetView(QTableView):
    """Table view with familiar spreadsheet keyboard behaviour."""

    fillRequested = Signal(str)

    def keyPressEvent(self, event):
        key = event.key()
        mods = event.modifiers()
        if key == Qt.Key.Key_F2:
            self.edit(self.currentIndex())
            return
        if key in (Qt.Key.Key_Delete, Qt.Key.Key_Backspace) and \
                not (mods & Qt.KeyboardModifier.ControlModifier):
            self.window().clear_contents()
            return
        if mods & Qt.KeyboardModifier.ControlModifier and key == Qt.Key.Key_D:
            self.fillRequested.emit("down")
            return
        if mods & Qt.KeyboardModifier.ControlModifier and key == Qt.Key.Key_R:
            self.fillRequested.emit("right")
            return
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and \
                mods & Qt.KeyboardModifier.ControlModifier:
            self.window().fill_selection_with_active()
            return
        if event.text() and event.text().isprintable() and \
                not (mods & (Qt.KeyboardModifier.ControlModifier
                             | Qt.KeyboardModifier.AltModifier)):
            index = self.currentIndex()
            if index.isValid():
                self.edit(index)
                focus = QApplication.focusWidget()
                if isinstance(focus, QLineEdit):
                    focus.setText(event.text())
                    # started by typing, so the arrow keys should store the
                    # value and move on, the way they do in Excel
                    if hasattr(focus, "begin_typing"):
                        focus.begin_typing()
                return
        super().keyPressEvent(event)

    def move_current(self, key):
        """Move the selection one cell in the direction of *key*."""
        index = self.currentIndex()
        if not index.isValid():
            return
        row, column = index.row(), index.column()
        if key == Qt.Key.Key_Left:
            column -= 1
        elif key == Qt.Key.Key_Right:
            column += 1
        elif key == Qt.Key.Key_Up:
            row -= 1
        elif key == Qt.Key.Key_Down:
            row += 1
        model = self.model()
        row = max(0, min(model.rowCount() - 1, row))
        column = max(0, min(model.columnCount() - 1, column))
        target = model.index(row, column)
        if target.isValid():
            self.setCurrentIndex(target)
            self.scrollTo(target)
        self.setFocus()

    def wheelEvent(self, event):
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.window().zoom_by(1 if event.angleDelta().y() > 0 else -1)
            event.accept()
            return
        super().wheelEvent(event)


class SheetWindow(QMainWindow):
    closed = Signal(object)

    def __init__(self, app_ctx, path: str | None = None):
        super().__init__()
        self.ctx = app_ctx
        self.wb: Workbook = new_workbook()
        self.page = PageSetup(landscape=True, fit_to_width=True)
        self.undo = UndoStack()
        self.find_dialog = None
        self._zoom = 100
        self._clip = None

        self.view = SheetView(self)
        self.model = SheetModel(self.wb, self.wb.sheets[0], self)
        self.view.setModel(self.model)
        self.delegate = CellDelegate(self)
        self.delegate.moveCurrent.connect(self.view.move_current)
        self.view.setItemDelegate(self.delegate)
        self.view.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.view.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked
                                  | QAbstractItemView.EditTrigger.EditKeyPressed
                                  | QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.view.horizontalHeader().setSectionsMovable(False)
        self.view.horizontalHeader().setDefaultSectionSize(92)
        self.view.verticalHeader().setDefaultSectionSize(22)
        self.view.horizontalHeader().setContextMenuPolicy(
            Qt.ContextMenuPolicy.CustomContextMenu)
        self.view.verticalHeader().setContextMenuPolicy(
            Qt.ContextMenuPolicy.CustomContextMenu)
        self.view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.view.fillRequested.connect(self.fill)

        self.setWindowIcon(icons.app_icon())
        self.resize(1240, 820)
        self._build_central()
        self._build_actions()
        self._build_menus()
        self._build_toolbars()
        self._build_status()

        self.view.selectionModel().currentChanged.connect(self._on_current)
        self.view.selectionModel().selectionChanged.connect(self._on_selection)
        self.view.customContextMenuRequested.connect(self._cell_menu)
        self.view.horizontalHeader().customContextMenuRequested.connect(self._col_menu)
        self.view.verticalHeader().customContextMenuRequested.connect(self._row_menu)
        self.view.horizontalHeader().sectionResized.connect(self._col_resized)
        self.view.verticalHeader().sectionResized.connect(self._row_resized)

        if path:
            self.load(path)
        else:
            self._rebuild_tabs()
            self._update_title()
        self.view.setCurrentIndex(self.model.index(0, 0))

    # ------------------------------------------------------------------
    def _build_central(self):
        central = QWidget()
        lay = QVBoxLayout(central)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        bar = QWidget()
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(4, 3, 4, 3)
        self.name_box = QLineEdit("A1")
        self.name_box.setFixedWidth(90)
        self.name_box.setToolTip("Name box - type a cell reference and press Enter")
        self.name_box.returnPressed.connect(self.goto_reference)
        fx = QLabel("  fx  ")
        fx.setStyleSheet("font-family:Georgia;font-style:italic;color:#555")
        fx.setToolTip("Formula bar")
        self.formula_bar = QLineEdit()
        self.formula_bar.setPlaceholderText("Enter a value or a formula starting with =")
        self.formula_bar.returnPressed.connect(self.commit_formula_bar)
        fn_btn = QPushButton("ƒ")
        fn_btn.setFixedWidth(28)
        fn_btn.setToolTip("Insert function")
        fn_btn.clicked.connect(self.insert_function)
        bl.addWidget(self.name_box)
        bl.addWidget(fx)
        bl.addWidget(self.formula_bar, 1)
        bl.addWidget(fn_btn)
        lay.addWidget(bar)
        lay.addWidget(self.view, 1)

        self.tabs = QTabBar()
        self.tabs.setExpanding(False)
        self.tabs.setDrawBase(True)
        self.tabs.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.tabs.currentChanged.connect(self.switch_sheet)
        self.tabs.customContextMenuRequested.connect(self._tab_menu)
        self.tabs.tabBarDoubleClicked.connect(lambda _: self.rename_sheet())

        tabrow = QWidget()
        tl = QHBoxLayout(tabrow)
        tl.setContentsMargins(2, 0, 2, 2)
        add = QPushButton("+")
        add.setFixedSize(24, 22)
        add.setToolTip("Add sheet")
        add.clicked.connect(self.add_sheet)
        tl.addWidget(self.tabs)
        tl.addWidget(add)
        tl.addStretch(1)
        lay.addWidget(tabrow)
        self.setCentralWidget(central)

    def _act(self, text, slot=None, shortcut=None, icon=None, checkable=False, tip=None):
        a = QAction(text, self)
        if icon is not None:
            a.setIcon(icon)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        if checkable:
            a.setCheckable(True)
        if slot:
            a.triggered.connect(slot)
        a.setToolTip(tip or text.replace("&", ""))
        return a

    def _build_actions(self):
        icons.sync_theme()
        self.a_new = self._act("New &Workbook", self.ctx.new_workbook, "Ctrl+N",
                               icons.grid_icon())
        self.a_new_doc = self._act("New &Document", self.ctx.new_document,
                                   "Ctrl+Shift+N", icons.doc_icon(letter="W"))
        self.a_open = self._act("&Open…", self.open_file, "Ctrl+O",
                                icons.tool_icon("open"))
        self.a_open_pdf = self._act("Open &PDF…", self.open_pdf_file,
                                    icon=icons.pdf_icon())
        self.a_save = self._act("&Save", self.save, "Ctrl+S",
                                icons.tool_icon("save"))
        self.a_save_as = self._act("Save &As…", self.save_as, "Ctrl+Shift+S")
        self.a_pdf = self._act("Export as &PDF…", self.export_pdf, "Ctrl+Shift+P",
                               icons.pdf_icon())
        self.a_csv = self._act("Export Sheet as &CSV…", self.export_csv)
        self.a_print = self._act("&Print…", self.print_sheet, "Ctrl+P",
                                 icons.tool_icon("print"))
        self.a_preview = self._act("Print Pre&view…", self.print_preview)
        self.a_page_setup = self._act("Page Set&up…", self.page_setup)
        self.a_close = self._act("&Close Window", self.close, "Ctrl+W")

        self.a_undo = self._act("&Undo", self.do_undo, "Ctrl+Z", icons.arrow_icon("left"))
        self.a_redo = self._act("&Redo", self.do_redo, "Ctrl+Y", icons.arrow_icon("right"))
        self.a_undo.setEnabled(False)
        self.a_redo.setEnabled(False)
        self.a_cut = self._act("Cu&t", self.cut, "Ctrl+X", icons.tool_icon("cut"))
        self.a_copy = self._act("&Copy", self.copy, "Ctrl+C", icons.tool_icon("copy"))
        self.a_paste = self._act("&Paste", self.paste, "Ctrl+V", icons.tool_icon("paste"))
        self.a_paste_values = self._act("Paste &Values Only", lambda: self.paste(values_only=True),
                                        "Ctrl+Shift+V")
        self.a_clear = self._act("Clear &Contents", self.clear_contents, "Del")
        self.a_clear_fmt = self._act("Clear &Formats", lambda: self.clear_contents(formats=True))
        self.a_select_all = self._act("Select &All", self.view.selectAll, "Ctrl+A")
        self.a_find = self._act("&Find…", lambda: self.show_find(False), "Ctrl+F",
                                icons.tool_icon("find"))
        self.a_replace = self._act("R&eplace…", lambda: self.show_find(True), "Ctrl+H")
        self.a_goto = self._act("&Go To…", self.goto_dialog, "Ctrl+G")
        self.a_fill_down = self._act("Fill &Down", lambda: self.fill("down"), "Ctrl+D")
        self.a_fill_right = self._act("Fill &Right", lambda: self.fill("right"), "Ctrl+R")

        self.a_bold = self._act("&Bold", lambda: self.style_toggle("bold"), "Ctrl+B",
                                icons.glyph("B", bold=True), checkable=True)
        self.a_italic = self._act("&Italic", lambda: self.style_toggle("italic"), "Ctrl+I",
                                  icons.glyph("I", italic=True), checkable=True)
        self.a_underline = self._act("&Underline", lambda: self.style_toggle("underline"),
                                     "Ctrl+U", icons.glyph("U", underline=True), checkable=True)
        self.a_strike = self._act("Stri&kethrough", lambda: self.style_toggle("strike"),
                                  "Ctrl+Shift+K", icons.glyph("S", strike=True), checkable=True)
        self.a_color = self._act("Font &Colour…", self.pick_color,
                                 icon=icons.color_icon("A", "#c0392b"))
        self.a_fill_color = self._act("Fill Colo&ur…", self.pick_fill,
                                      icon=icons.color_icon("▧", "#ffd966", bold=False))
        self.a_borders = self._act("&Borders", self.apply_borders,
                                   icon=icons.grid_icon(color="#555", cells=(2, 2)))
        self.a_no_borders = self._act("Remove Borders", lambda: self.apply_borders(""))

        self.a_al = self._act("Align &Left", lambda: self.set_align("left"),
                              icon=icons.lines_icon("left"), checkable=True)
        self.a_ac = self._act("&Centre", lambda: self.set_align("center"),
                              icon=icons.lines_icon("center"), checkable=True)
        self.a_ar = self._act("Align &Right", lambda: self.set_align("right"),
                              icon=icons.lines_icon("right"), checkable=True)
        group = QActionGroup(self)
        group.setExclusive(False)
        for a in (self.a_al, self.a_ac, self.a_ar):
            group.addAction(a)
        self.a_wrap = self._act("&Wrap Text", self.toggle_wrap, checkable=True,
                                icon=icons.lines_icon("justify"))
        self.a_merge = self._act("&Merge Cells", self.merge_cells,
                                 icon=icons.grid_icon(cells=(1, 2), color="#888"))
        self.a_unmerge = self._act("&Unmerge Cells", self.unmerge_cells)

        self.a_fmt_dialog = self._act("&Number Format…", self.number_format_dialog, "Ctrl+1")
        self.a_pct = self._act("Percent Style", lambda: self.set_format("0.00%"),
                               icon=icons.glyph("%", family="Segoe UI"))
        self.a_cur = self._act("Currency Style", lambda: self.set_format('"$"#,##0.00'),
                               icon=icons.glyph("$", family="Segoe UI"))
        self.a_comma = self._act("Comma Style", lambda: self.set_format("#,##0.00"),
                                 icon=icons.glyph(",", family="Segoe UI"))
        self.a_dec_more = self._act("Increase Decimal", lambda: self.change_decimals(1),
                                    icon=icons.glyph(".0", family="Segoe UI"))
        self.a_dec_less = self._act("Decrease Decimal", lambda: self.change_decimals(-1),
                                    icon=icons.glyph(".00", family="Segoe UI"))

        self.a_autosum = self._act("&AutoSum", self.autosum, "Alt+=",
                                   icons.glyph("Σ", family="Segoe UI Symbol"))
        self.a_function = self._act("Insert &Function…", self.insert_function, "Shift+F3")
        self.a_sort_asc = self._act("Sort &Ascending", lambda: self.sort(True),
                                    icon=icons.glyph("A↓", family="Segoe UI"))
        self.a_sort_desc = self._act("Sort &Descending", lambda: self.sort(False),
                                     icon=icons.glyph("Z↓", family="Segoe UI"))
        self.a_dedupe = self._act("Remove &Duplicates…", self.remove_duplicates)
        self.a_chart = self._act("&Chart…", self.make_chart,
                                 icon=icons.glyph("📊", family="Segoe UI Emoji"))
        self.a_transpose = self._act("&Transpose Selection", self.transpose)

        self.a_ins_rows = self._act("Insert &Rows", lambda: self.insert_rows(), "Ctrl+Shift++")
        self.a_ins_cols = self._act("Insert &Columns", lambda: self.insert_cols())
        self.a_del_rows = self._act("Delete &Rows", lambda: self.delete_rows(), "Ctrl+-")
        self.a_del_cols = self._act("Delete C&olumns", lambda: self.delete_cols())
        self.a_row_height = self._act("Row &Height…", self.set_row_height)
        self.a_col_width = self._act("Column &Width…", self.set_col_width)
        self.a_autofit = self._act("&Autofit Columns", self.autofit_columns)
        self.a_hide_rows = self._act("&Hide Rows", lambda: self.set_hidden("rows", True))
        self.a_show_rows = self._act("&Unhide Rows", lambda: self.set_hidden("rows", False))
        self.a_hide_cols = self._act("H&ide Columns", lambda: self.set_hidden("cols", True))
        self.a_show_cols = self._act("U&nhide Columns", lambda: self.set_hidden("cols", False))
        self.a_freeze = self._act("&Freeze Panes", self.freeze_panes, checkable=True)
        self.a_gridlines = self._act("Show &Gridlines", self.toggle_gridlines, checkable=True)
        self.a_gridlines.setChecked(True)

        self.a_add_sheet = self._act("&Insert Sheet", self.add_sheet, "Shift+F11")
        self.a_rename_sheet = self._act("&Rename Sheet…", self.rename_sheet)
        self.a_dup_sheet = self._act("&Duplicate Sheet", self.duplicate_sheet)
        self.a_del_sheet = self._act("De&lete Sheet", self.delete_sheet)
        self.a_move_left = self._act("Move Sheet &Left", lambda: self.move_sheet(-1))
        self.a_move_right = self._act("Move Sheet &Right", lambda: self.move_sheet(1))

        self.a_zoom_in = self._act("Zoom &In", lambda: self.zoom_by(1), "Ctrl++")
        self.a_zoom_out = self._act("Zoom &Out", lambda: self.zoom_by(-1), "Ctrl+-")
        self.a_zoom_reset = self._act("&Reset Zoom", lambda: self.set_zoom(100), "Ctrl+0")
        self.a_fullscreen = self._act("&Full Screen", self.toggle_fullscreen, "F11",
                                      checkable=True)
        self.a_assoc = self._act("File &Associations…", self.ctx.file_associations)
        self.a_shortcuts = self._act("&Keyboard Shortcuts", lambda: ShortcutsDialog(self).exec())
        self.a_about = self._act("&About Papyra", self.ctx.about)
        self.a_date = self._act("Insert &Date", lambda: self.type_into_cell(
            datetime.date.today().strftime("%Y-%m-%d")), "Ctrl+;")
        self.a_time = self._act("Insert &Time", lambda: self.type_into_cell(
            datetime.datetime.now().strftime("%H:%M")), "Ctrl+Shift+;")

    def _build_menus(self):
        mb = self.menuBar()
        m = mb.addMenu("&File")
        for a in (self.a_new, self.a_new_doc, self.a_open, self.a_open_pdf):
            m.addAction(a)
        self.recent_menu = m.addMenu("Open &Recent")
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        for a in (None, self.a_save, self.a_save_as, self.a_pdf, self.a_csv,
                  None, self.a_page_setup, self.a_preview, self.a_print,
                  None, self.a_close):
            m.addSeparator() if a is None else m.addAction(a)
        m.addAction(self._act("E&xit", self.ctx.quit, "Ctrl+Q"))

        m = mb.addMenu("&Edit")
        for a in (self.a_undo, self.a_redo, None, self.a_cut, self.a_copy,
                  self.a_paste, self.a_paste_values, None, self.a_clear,
                  self.a_clear_fmt, None, self.a_fill_down, self.a_fill_right,
                  None, self.a_select_all, self.a_find, self.a_replace, self.a_goto):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Insert")
        for a in (self.a_ins_rows, self.a_ins_cols, None, self.a_add_sheet,
                  None, self.a_function, self.a_chart, None, self.a_date, self.a_time):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("F&ormat")
        for a in (self.a_bold, self.a_italic, self.a_underline, self.a_strike, None,
                  self.a_color, self.a_fill_color, self.a_borders, self.a_no_borders,
                  None, self.a_al, self.a_ac, self.a_ar, self.a_wrap, None,
                  self.a_merge, self.a_unmerge, None, self.a_fmt_dialog, self.a_pct,
                  self.a_cur, self.a_comma, self.a_dec_more, self.a_dec_less,
                  None, self.a_row_height, self.a_col_width, self.a_autofit,
                  None, self.a_hide_rows, self.a_show_rows, self.a_hide_cols,
                  self.a_show_cols):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Data")
        for a in (self.a_autosum, None, self.a_sort_asc, self.a_sort_desc,
                  self._act("&Sort Range…", self.sort_dialog), None,
                  self.a_dedupe, self.a_transpose, None, self.a_del_rows,
                  self.a_del_cols):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Sheet")
        for a in (self.a_add_sheet, self.a_rename_sheet, self.a_dup_sheet,
                  self.a_del_sheet, None, self.a_move_left, self.a_move_right,
                  None, self.a_freeze, self.a_gridlines):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&View")
        for a in (self.a_zoom_in, self.a_zoom_out, self.a_zoom_reset, None,
                  self.a_freeze, self.a_gridlines, None, self.a_fullscreen):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Tools")
        m.addAction(self.a_assoc)
        m.addAction(self._act("Open Containing &Folder", self.open_folder))

        m = mb.addMenu("&Help")
        m.addAction(self.a_shortcuts)
        m.addAction(self.a_about)

    def _build_toolbars(self):
        tb = QToolBar("Standard")
        tb.setObjectName("standard")
        tb.setIconSize(QSize(20, 20))
        for a in (self.a_new, self.a_open, self.a_save, None, self.a_print,
                  self.a_pdf, None, self.a_undo, self.a_redo, None, self.a_cut,
                  self.a_copy, self.a_paste, None, self.a_autosum, self.a_sort_asc,
                  self.a_sort_desc, self.a_chart, None, self.a_find):
            tb.addSeparator() if a is None else tb.addAction(a)
        self.addToolBar(tb)

        self.addToolBarBreak()
        fb = QToolBar("Formatting")
        fb.setObjectName("formatting")
        fb.setIconSize(QSize(20, 20))
        self.font_box = QFontComboBox()
        self.font_box.setFixedWidth(165)
        self.font_box.currentFontChanged.connect(
            lambda f: self.style_set(font=f.family()))
        fb.addWidget(self.font_box)
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.addItems(["8", "9", "10", "11", "12", "14", "16", "18",
                                "20", "24", "28", "36", "48"])
        self.size_box.setFixedWidth(60)
        self.size_box.activated.connect(
            lambda: self.style_set(size=_float(self.size_box.currentText(), 11)))
        fb.addWidget(self.size_box)
        fb.addSeparator()
        for a in (self.a_bold, self.a_italic, self.a_underline, self.a_strike, None,
                  self.a_color, self.a_fill_color, self.a_borders, None,
                  self.a_al, self.a_ac, self.a_ar, self.a_wrap, self.a_merge, None,
                  self.a_pct, self.a_cur, self.a_comma, self.a_dec_more, self.a_dec_less):
            fb.addSeparator() if a is None else fb.addAction(a)
        self.fmt_box = QComboBox()
        self.fmt_box.addItems([n for n, _ in QUICK_FORMATS])
        self.fmt_box.setFixedWidth(110)
        self.fmt_box.activated.connect(
            lambda i: self.set_format(QUICK_FORMATS[i][1]))
        fb.addWidget(self.fmt_box)
        self.addToolBar(fb)

    def _build_status(self):
        sb = self.statusBar()
        self.lbl_cell = QLabel("A1")
        self.lbl_stats = QLabel("")
        self.lbl_info = QLabel("")
        sb.addWidget(self.lbl_cell)
        sb.addWidget(self.lbl_stats, 1)
        sb.addWidget(self.lbl_info)
        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(50, 250)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(130)
        self.zoom_slider.valueChanged.connect(self.set_zoom)
        self.lbl_zoom = QLabel("100%")
        sb.addPermanentWidget(self.zoom_slider)
        sb.addPermanentWidget(self.lbl_zoom)

    # ------------------------------------------------------------------
    # helpers
    # ------------------------------------------------------------------
    @property
    def sheet(self) -> Sheet:
        return self.model.sheet

    def selected_range(self):
        """(r1, c1, r2, c2) covering the current selection."""
        sel = self.view.selectionModel().selectedIndexes()
        if not sel:
            idx = self.view.currentIndex()
            r, c = (idx.row(), idx.column()) if idx.isValid() else (0, 0)
            return r, c, r, c
        rows = [i.row() for i in sel]
        cols = [i.column() for i in sel]
        return min(rows), min(cols), max(rows), max(cols)

    def selected_cells(self):
        r1, c1, r2, c2 = self.selected_range()
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                yield r, c

    def push_undo(self, label="edit"):
        self.undo.push(label, self.sheet)
        self._sync_undo_actions()

    def _sync_undo_actions(self):
        self.a_undo.setEnabled(self.undo.can_undo())
        self.a_redo.setEnabled(self.undo.can_redo())
        self._update_title()

    def do_undo(self):
        if not self.undo.can_undo():
            return
        label, snap = self.undo.past.pop()
        self.undo.future.append((label, self.undo.snapshot(self.sheet)))
        self.undo.restore(self.sheet, snap)
        self.model.refresh()
        self._rebuild_tabs()
        self._sync_undo_actions()

    def do_redo(self):
        if not self.undo.can_redo():
            return
        label, snap = self.undo.future.pop()
        self.undo.past.append((label, self.undo.snapshot(self.sheet)))
        self.undo.restore(self.sheet, snap)
        self.model.refresh()
        self._rebuild_tabs()
        self._sync_undo_actions()

    # ------------------------------------------------------------------
    # file handling
    # ------------------------------------------------------------------
    def load(self, path: str):
        try:
            QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            self.wb = xlsxio.load_any(path)
            self.model.wb = self.wb
            self.model.set_sheet(self.wb.sheets[0])
            self.undo = UndoStack()
            settings.push_recent(os.path.abspath(path))
            self._rebuild_tabs()
            self._apply_sheet_geometry()
            self._sync_undo_actions()
        except Exception as exc:
            QMessageBox.critical(self, "Cannot open file",
                                 f"{os.path.basename(path)}\n\n{exc}")
        finally:
            QGuiApplication.restoreOverrideCursor()
        self._update_title()

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Workbook", self._start_dir(),
            "All Supported (*.xlsx *.xlsm *.xls *.csv *.tsv);;" + SHEET_FILTER)
        if path:
            self.ctx.open_path(path, prefer=self)

    def open_pdf_file(self):
        self.ctx.open_pdf_dialog(self)

    def _start_dir(self):
        return os.path.dirname(self.wb.path) if self.wb.path else \
            settings.get("lastDir", os.path.expanduser("~"))

    def save(self) -> bool:
        if not self.wb.path or os.path.splitext(self.wb.path)[1].lower() not in \
                xlsxio.ALL_SHEET_EXT:
            return self.save_as()
        return self._write(self.wb.path)

    def save_as(self) -> bool:
        start = self.wb.path or os.path.join(self._start_dir(), "Workbook.xlsx")
        path, _ = QFileDialog.getSaveFileName(self, "Save Workbook As", start,
                                              SHEET_FILTER)
        if not path:
            return False
        if not os.path.splitext(path)[1]:
            path += ".xlsx"
        return self._write(path)

    def _write(self, path) -> bool:
        ext = os.path.splitext(path)[1].lower()
        if ext in xlsxio.CSV_EXT and len(self.wb.sheets) > 1:
            if QMessageBox.question(
                self, "Single sheet only",
                "CSV files hold one sheet. Only the active sheet "
                f"(“{self.sheet.name}”) will be saved.\n\nContinue?"
            ) != QMessageBox.StandardButton.Yes:
                return False
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            self.wb.active = self.tabs.currentIndex()
            xlsxio.save_any(self.wb, path)
            self.wb.path = os.path.abspath(path)
            self.wb.modified = False
            settings.push_recent(self.wb.path)
            settings.put("lastDir", os.path.dirname(self.wb.path))
            self.statusBar().showMessage(f"Saved to {self.wb.path}", 4000)
            self._update_title()
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Cannot save", str(exc))
            return False
        finally:
            QGuiApplication.restoreOverrideCursor()

    def export_pdf(self):
        default = (os.path.splitext(self.wb.path)[0] + ".pdf") if self.wb.path \
            else os.path.join(self._start_dir(), "Workbook.pdf")
        path, _ = QFileDialog.getSaveFileName(self, "Export as PDF", default,
                                              "PDF Document (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        scope = QMessageBox(self)
        scope.setWindowTitle("Export as PDF")
        scope.setText("What should be exported?")
        b_sheet = scope.addButton("Active sheet", QMessageBox.ButtonRole.AcceptRole)
        b_all = scope.addButton("All sheets", QMessageBox.ButtonRole.AcceptRole)
        b_sel = scope.addButton("Selection", QMessageBox.ButtonRole.AcceptRole)
        scope.addButton(QMessageBox.StandardButton.Cancel)
        scope.exec()
        clicked = scope.clickedButton()
        if clicked not in (b_sheet, b_all, b_sel):
            return
        sheets = list(range(len(self.wb.sheets))) if clicked is b_all \
            else [self.tabs.currentIndex()]
        selection = self.selected_range() if clicked is b_sel else None

        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            self.wb.active = self.tabs.currentIndex()
            export_workbook_pdf(self.wb, path, self.page, sheets, selection,
                                with_headers=False)
        except Exception as exc:
            QMessageBox.critical(self, "PDF export failed", str(exc))
            return
        finally:
            QGuiApplication.restoreOverrideCursor()
        if QMessageBox.question(
            self, "PDF created", f"Saved to:\n{path}\n\nOpen it now?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        ) == QMessageBox.StandardButton.Yes:
            self.ctx.open_path(path)

    def export_csv(self):
        default = os.path.join(self._start_dir(), f"{self.sheet.name}.csv")
        path, _ = QFileDialog.getSaveFileName(self, "Export Sheet as CSV", default,
                                              "CSV (*.csv);;Tab delimited (*.tsv)")
        if not path:
            return
        try:
            xlsxio.save_csv(self.wb, path, self.tabs.currentIndex())
            self.statusBar().showMessage(f"Exported {path}", 4000)
        except Exception as exc:
            QMessageBox.critical(self, "Export failed", str(exc))

    def print_sheet(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self._paint_to_printer(printer)

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintPreviewDialog(printer, self)
        dlg.resize(950, 780)
        dlg.paintRequested.connect(self._paint_to_printer)
        dlg.exec()

    def _paint_to_printer(self, printer):
        from .pdfexport import configure_printer, export_from_document
        configure_printer(printer, self.page)
        doc = QTextDocument()
        doc.setHtml("<html><body>" +
                    xlsxio.sheet_to_html(self.wb, self.sheet) + "</body></html>")
        export_from_document(doc, printer, self.page, self.sheet.name)

    def page_setup(self):
        dlg = PageSetupDialog(self, self.page, for_sheet=True)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.page = dlg.apply()

    def open_folder(self):
        if self.wb.path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(self.wb.path)))

    def _fill_recent(self):
        self.recent_menu.clear()
        files = settings.recent_files()
        if not files:
            act = self.recent_menu.addAction("(nothing yet)")
            act.setEnabled(False)
            return
        for f in files:
            act = QAction(os.path.basename(f), self)
            act.setToolTip(f)
            act.triggered.connect(lambda _=False, p=f: self.ctx.open_path(p))
            self.recent_menu.addAction(act)
        self.recent_menu.addSeparator()
        self.recent_menu.addAction("Clear List", settings.clear_recent)

    # ------------------------------------------------------------------
    # sheets
    # ------------------------------------------------------------------
    def _rebuild_tabs(self):
        self.tabs.blockSignals(True)
        while self.tabs.count():
            self.tabs.removeTab(0)
        for sh in self.wb.sheets:
            self.tabs.addTab(sh.name)
        idx = self.wb.sheets.index(self.sheet) if self.sheet in self.wb.sheets else 0
        self.tabs.setCurrentIndex(idx)
        self.tabs.blockSignals(False)

    def switch_sheet(self, index):
        if 0 <= index < len(self.wb.sheets):
            self.wb.active = index
            self.model.set_sheet(self.wb.sheets[index])
            self._apply_sheet_geometry()
            self.view.setCurrentIndex(self.model.index(0, 0))
            self.a_gridlines.setChecked(self.sheet.show_gridlines)
            self.view.setShowGrid(self.sheet.show_gridlines)

    def add_sheet(self):
        self.wb.add_sheet(self.wb.unique_name("Sheet"))
        self._rebuild_tabs()
        self.tabs.setCurrentIndex(len(self.wb.sheets) - 1)

    def rename_sheet(self):
        idx = self.tabs.currentIndex()
        name, ok = QInputDialog.getText(self, "Rename Sheet", "Sheet name:",
                                        text=self.wb.sheets[idx].name)
        if not ok or not name.strip():
            return
        name = name.strip()[:31]
        if any(s.name.lower() == name.lower() and i != idx
               for i, s in enumerate(self.wb.sheets)):
            QMessageBox.warning(self, "Rename Sheet", "That name is already used.")
            return
        self.wb.sheets[idx].name = name
        self.wb.invalidate()
        self._rebuild_tabs()
        self._update_title()

    def duplicate_sheet(self):
        idx = self.tabs.currentIndex()
        src = self.wb.sheets[idx]
        new = self.wb.add_sheet(self.wb.unique_name(src.name + " (2)"), idx + 1)
        new.cells = {k: copy.copy(v) for k, v in src.cells.items()}
        new.col_widths = dict(src.col_widths)
        new.row_heights = dict(src.row_heights)
        new.merges = list(src.merges)
        new.row_count, new.col_count = src.row_count, src.col_count
        new.freeze = src.freeze
        self.wb.invalidate()
        self._rebuild_tabs()
        self.tabs.setCurrentIndex(idx + 1)

    def delete_sheet(self):
        if len(self.wb.sheets) == 1:
            QMessageBox.information(self, "Delete Sheet",
                                    "A workbook needs at least one sheet.")
            return
        idx = self.tabs.currentIndex()
        if QMessageBox.question(
            self, "Delete Sheet",
            f"Delete “{self.wb.sheets[idx].name}” and everything on it?"
        ) != QMessageBox.StandardButton.Yes:
            return
        self.wb.remove_sheet(idx)
        self.model.set_sheet(self.wb.sheets[min(idx, len(self.wb.sheets) - 1)])
        self._rebuild_tabs()

    def move_sheet(self, delta):
        idx = self.tabs.currentIndex()
        target = idx + delta
        if 0 <= target < len(self.wb.sheets):
            self.wb.move_sheet(idx, target)
            self._rebuild_tabs()
            self.tabs.setCurrentIndex(target)

    def _tab_menu(self, pos):
        menu = QMenu(self)
        for a in (self.a_add_sheet, self.a_rename_sheet, self.a_dup_sheet,
                  self.a_del_sheet, self.a_move_left, self.a_move_right):
            menu.addAction(a)
        menu.exec(self.tabs.mapToGlobal(pos))

    def _apply_sheet_geometry(self):
        sh = self.sheet
        hh, vh = self.view.horizontalHeader(), self.view.verticalHeader()
        hh.blockSignals(True)
        vh.blockSignals(True)
        for c, w in sh.col_widths.items():
            if c < self.model.columnCount():
                hh.resizeSection(c, int(w * self._zoom / 100))
        for r, h in sh.row_heights.items():
            if r < self.model.rowCount():
                vh.resizeSection(r, int(h * self._zoom / 100))
        for c in range(min(self.model.columnCount(), 16384)):
            hh.setSectionHidden(c, c in sh.hidden_cols)
        for r in sh.hidden_rows:
            if r < self.model.rowCount():
                vh.setSectionHidden(r, True)
        hh.blockSignals(False)
        vh.blockSignals(False)
        self.view.setShowGrid(sh.show_gridlines)
        fr, fc = sh.freeze
        self.a_freeze.setChecked(bool(fr or fc))

    def _col_resized(self, index, old, new):
        self.sheet.col_widths[index] = int(new * 100 / self._zoom)
        self.wb.modified = True

    def _row_resized(self, index, old, new):
        self.sheet.row_heights[index] = int(new * 100 / self._zoom)
        self.wb.modified = True

    # ------------------------------------------------------------------
    # editing
    # ------------------------------------------------------------------
    def commit_formula_bar(self):
        idx = self.view.currentIndex()
        if not idx.isValid():
            return
        self.push_undo("type")
        self.sheet.set_raw(idx.row(), idx.column(), self.formula_bar.text())
        self.model.refresh_values()
        below = self.model.index(min(idx.row() + 1, self.model.rowCount() - 1),
                                 idx.column())
        self.view.setCurrentIndex(below)
        self.view.setFocus()

    def type_into_cell(self, text):
        idx = self.view.currentIndex()
        if not idx.isValid():
            return
        self.push_undo("type")
        self.sheet.set_raw(idx.row(), idx.column(), text)
        self.model.refresh_values()
        self._on_current(idx, idx)

    def fill_selection_with_active(self):
        idx = self.view.currentIndex()
        if not idx.isValid():
            return
        text = raw_text(self.sheet, idx.row(), idx.column())
        self.push_undo("fill")
        for r, c in self.selected_cells():
            self.sheet.set_raw(r, c, text)
        self.model.refresh_values()

    def fill(self, direction):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("fill")
        if direction == "down":
            for c in range(c1, c2 + 1):
                for r in range(r1 + 1, r2 + 1):
                    self._copy_cell(r1, c, r, c, offset=(r - r1, 0))
        else:
            for r in range(r1, r2 + 1):
                for c in range(c1 + 1, c2 + 1):
                    self._copy_cell(r, c1, r, c, offset=(0, c - c1))
        self.model.refresh_values()

    def _copy_cell(self, sr, sc, dr, dc, offset=(0, 0), values_only=False):
        src = self.sheet.cells.get((sr, sc))
        if src is None:
            self.sheet.cells.pop((dr, dc), None)
            return
        cell = self.sheet.cell(dr, dc, create=True)
        if values_only:
            v = self.wb.value_at(self.sheet.name, sr, sc)
            cell.raw = "" if v is None else (v.text if isinstance(v, ExcelError) else v)
        elif isinstance(src.raw, str) and src.raw.startswith("="):
            cell.raw = _shift_formula(src.raw, offset[0], offset[1])
        else:
            cell.raw = src.raw
        cell.formula = None
        if not values_only:
            cell.style = src.style
        self.sheet.grow_to(dr, dc)
        self.wb.invalidate()

    def clear_contents(self, formats=False):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("clear")
        self.sheet.clear_range(r1, c1, r2, c2, contents=not formats, formats=formats)
        self.model.refresh_values()

    def cut(self):
        self.copy()
        self.clear_contents()

    def copy(self):
        r1, c1, r2, c2 = self.selected_range()
        rows = []
        self._clip = []
        for r in range(r1, r2 + 1):
            line, clip_row = [], []
            for c in range(c1, c2 + 1):
                line.append(self.wb.display(self.sheet, r, c))
                cl = self.sheet.cells.get((r, c))
                clip_row.append((raw_text(self.sheet, r, c),
                                 cl.style if cl else DEFAULT_STYLE))
            rows.append("\t".join(line))
            self._clip.append(clip_row)
        QApplication.clipboard().setText("\n".join(rows))
        self.statusBar().showMessage(
            f"Copied {r2 - r1 + 1} x {c2 - c1 + 1} cells", 2500)

    def paste(self, values_only=False):
        idx = self.view.currentIndex()
        if not idx.isValid():
            return
        r0, c0 = idx.row(), idx.column()
        self.push_undo("paste")
        text = QApplication.clipboard().text()
        if self._clip and not values_only:
            for i, row in enumerate(self._clip):
                for j, (raw, style) in enumerate(row):
                    cell = self.sheet.cell(r0 + i, c0 + j, create=True)
                    value, implied = _parse(raw)
                    cell.raw = value
                    cell.formula = None
                    cell.style = style
                    self.sheet.grow_to(r0 + i, c0 + j)
            self.wb.invalidate()
        elif text:
            for i, line in enumerate(text.replace("\r\n", "\n").split("\n")):
                if line == "" and i == len(text.split("\n")) - 1:
                    continue
                for j, part in enumerate(line.split("\t")):
                    self.sheet.set_raw(r0 + i, c0 + j, part)
        self.model.refresh_values()
        self._apply_sheet_geometry()

    def insert_rows(self, count=None):
        r1, c1, r2, c2 = self.selected_range()
        n = count or (r2 - r1 + 1)
        self.push_undo("insert rows")
        self.sheet.insert_rows(r1, n)
        self.model.refresh()

    def insert_cols(self, count=None):
        r1, c1, r2, c2 = self.selected_range()
        n = count or (c2 - c1 + 1)
        self.push_undo("insert columns")
        self.sheet.insert_cols(c1, n)
        self.model.refresh()

    def delete_rows(self):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("delete rows")
        self.sheet.delete_rows(r1, r2 - r1 + 1)
        self.model.refresh()

    def delete_cols(self):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("delete columns")
        self.sheet.delete_cols(c1, c2 - c1 + 1)
        self.model.refresh()

    # ------------------------------------------------------------------
    # styling
    # ------------------------------------------------------------------
    def style_toggle(self, attr):
        checked = {"bold": self.a_bold, "italic": self.a_italic,
                   "underline": self.a_underline, "strike": self.a_strike}[attr].isChecked()
        self.style_set(**{attr: checked})

    def style_set(self, **kw):
        self.push_undo("format")
        for r, c in self.selected_cells():
            st = self.sheet.style(r, c)
            self.sheet.set_style(r, c, st.with_(**kw))
        self.wb.modified = True
        self.model.refresh_values()

    def set_align(self, how):
        current = {"left": self.a_al, "center": self.a_ac, "right": self.a_ar}
        for key, act in current.items():
            act.setChecked(key == how and act.isChecked())
        value = how if current[how].isChecked() else ""
        self.style_set(halign=value)

    def toggle_wrap(self):
        on = self.a_wrap.isChecked()
        self.style_set(wrap=on)
        if on:
            self.view.resizeRowsToContents()

    def pick_color(self):
        col = QColorDialog.getColor(QColor("#000000"), self, "Font Colour")
        if col.isValid():
            self.a_color.setIcon(icons.color_icon("A", col.name()))
            self.style_set(color=col.name())

    def pick_fill(self):
        col = QColorDialog.getColor(QColor("#ffff00"), self, "Fill Colour")
        if col.isValid():
            self.a_fill_color.setIcon(icons.color_icon("▧", col.name(), bold=False))
            self.style_set(bg=col.name())

    def apply_borders(self, edges=None):
        if edges is None:
            options = ["All edges", "Outline", "Top", "Bottom", "Left", "Right", "None"]
            choice, ok = QInputDialog.getItem(self, "Borders", "Apply:", options, 0, False)
            if not ok:
                return
            edges = {"All edges": "tblr", "Outline": "tblr", "Top": "t", "Bottom": "b",
                     "Left": "l", "Right": "r", "None": ""}[choice]
            if choice == "Outline":
                self._outline_borders()
                return
        self.style_set(border=edges)

    def _outline_borders(self):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("borders")
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                edges = ""
                if r == r1:
                    edges += "t"
                if r == r2:
                    edges += "b"
                if c == c1:
                    edges += "l"
                if c == c2:
                    edges += "r"
                st = self.sheet.style(r, c)
                self.sheet.set_style(r, c, st.with_(border=edges))
        self.model.refresh_values()

    def merge_cells(self):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2 and c1 == c2:
            return
        self.push_undo("merge")
        self.sheet.merges = [m for m in self.sheet.merges
                             if not _overlaps(m, (r1, c1, r2, c2))]
        self.sheet.merges.append((r1, c1, r2, c2))
        self.view.setSpan(r1, c1, r2 - r1 + 1, c2 - c1 + 1)
        st = self.sheet.style(r1, c1)
        if not st.halign:
            self.sheet.set_style(r1, c1, st.with_(halign="center"))
        self.model.refresh_values()

    def unmerge_cells(self):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("unmerge")
        keep = []
        for m in self.sheet.merges:
            if _overlaps(m, (r1, c1, r2, c2)):
                self.view.setSpan(m[0], m[1], 1, 1)
            else:
                keep.append(m)
        self.sheet.merges = keep
        self.model.refresh_values()

    def _restore_spans(self):
        self.view.clearSpans()
        for (r1, c1, r2, c2) in self.sheet.merges:
            self.view.setSpan(r1, c1, r2 - r1 + 1, c2 - c1 + 1)

    def set_format(self, code):
        self.style_set(fmt=code)

    def number_format_dialog(self):
        idx = self.view.currentIndex()
        current = self.sheet.style(idx.row(), idx.column()).fmt if idx.isValid() \
            else numfmt.GENERAL
        dlg = NumberFormatDialog(self, current)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.set_format(dlg.code())

    def change_decimals(self, delta):
        self.push_undo("decimals")
        for r, c in self.selected_cells():
            st = self.sheet.style(r, c)
            code = st.fmt if st.fmt != numfmt.GENERAL else "0"
            self.sheet.set_style(r, c, st.with_(fmt=_shift_decimals(code, delta)))
        self.model.refresh_values()

    def set_row_height(self):
        r1, _, r2, _ = self.selected_range()
        current = self.sheet.row_height(r1)
        value, ok = QInputDialog.getInt(self, "Row Height", "Height (pixels):",
                                        current, 8, 500)
        if not ok:
            return
        self.push_undo("row height")
        for r in range(r1, r2 + 1):
            self.sheet.row_heights[r] = value
            self.view.verticalHeader().resizeSection(r, int(value * self._zoom / 100))

    def set_col_width(self):
        _, c1, _, c2 = self.selected_range()
        current = self.sheet.col_width(c1)
        value, ok = QInputDialog.getInt(self, "Column Width", "Width (pixels):",
                                        current, 16, 900)
        if not ok:
            return
        self.push_undo("column width")
        for c in range(c1, c2 + 1):
            self.sheet.col_widths[c] = value
            self.view.horizontalHeader().resizeSection(c, int(value * self._zoom / 100))

    def autofit_columns(self):
        _, c1, _, c2 = self.selected_range()
        self.push_undo("autofit")
        self.view.resizeColumnsToContents()
        for c in range(c1, c2 + 1):
            w = max(48, min(420, self.view.columnWidth(c) + 12))
            self.view.horizontalHeader().resizeSection(c, w)
            self.sheet.col_widths[c] = int(w * 100 / self._zoom)

    def set_hidden(self, what, hidden):
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("hide")
        if what == "rows":
            for r in range(r1, r2 + 1):
                self.view.verticalHeader().setSectionHidden(r, hidden)
                self.sheet.hidden_rows.add(r) if hidden else \
                    self.sheet.hidden_rows.discard(r)
            if not hidden:
                for r in list(self.sheet.hidden_rows):
                    if r1 <= r <= r2:
                        self.view.verticalHeader().setSectionHidden(r, False)
        else:
            for c in range(c1, c2 + 1):
                self.view.horizontalHeader().setSectionHidden(c, hidden)
                self.sheet.hidden_cols.add(c) if hidden else \
                    self.sheet.hidden_cols.discard(c)

    def freeze_panes(self):
        if self.a_freeze.isChecked():
            idx = self.view.currentIndex()
            self.sheet.freeze = (idx.row(), idx.column()) if idx.isValid() else (1, 0)
            self.statusBar().showMessage(
                f"Frozen above row {self.sheet.freeze[0] + 1} and left of column "
                f"{col_to_name(self.sheet.freeze[1])} (applies when saved to .xlsx)", 6000)
        else:
            self.sheet.freeze = (0, 0)
        self.wb.modified = True

    def toggle_gridlines(self):
        self.sheet.show_gridlines = self.a_gridlines.isChecked()
        self.view.setShowGrid(self.sheet.show_gridlines)
        self.wb.modified = True

    # ------------------------------------------------------------------
    # data tools
    # ------------------------------------------------------------------
    def autosum(self):
        idx = self.view.currentIndex()
        if not idx.isValid():
            return
        r, c = idx.row(), idx.column()
        r1, c1, r2, c2 = self.selected_range()
        self.push_undo("autosum")
        if r1 != r2 or c1 != c2:
            # sum each selected column into the row beneath the selection
            for col in range(c1, c2 + 1):
                ref = f"{col_to_name(col)}{r1 + 1}:{col_to_name(col)}{r2 + 1}"
                self.sheet.set_raw(r2 + 1, col, f"=SUM({ref})")
        else:
            top = r - 1
            while top >= 0 and self.sheet.cells.get((top, c)) is not None:
                top -= 1
            top += 1
            if top < r:
                ref = f"{col_to_name(c)}{top + 1}:{col_to_name(c)}{r}"
            else:
                left = c - 1
                while left >= 0 and self.sheet.cells.get((r, left)) is not None:
                    left -= 1
                left += 1
                if left >= c:
                    self.formula_bar.setText("=SUM()")
                    self.formula_bar.setFocus()
                    return
                ref = f"{col_to_name(left)}{r + 1}:{col_to_name(c - 1)}{r + 1}"
            self.sheet.set_raw(r, c, f"=SUM({ref})")
        self.model.refresh_values()

    def insert_function(self):
        dlg = FunctionBrowser(self)

        def do_insert(name):
            idx = self.view.currentIndex()
            if idx.isValid():
                r1, c1, r2, c2 = self.selected_range()
                arg = ""
                if (r1, c1) != (r2, c2):
                    arg = f"{cell_name(r1, c1)}:{cell_name(r2, c2)}"
                self.formula_bar.setText(f"={name}({arg})")
                self.formula_bar.setFocus()
                pos = len(self.formula_bar.text()) - 1
                self.formula_bar.setCursorPosition(pos)
            dlg.accept()

        dlg.inserted.connect(do_insert)
        dlg.exec()

    def sort(self, ascending=True):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2 and c1 == c2:
            ur = self.sheet.used_range()
            r1, c1, r2, c2 = 0, 0, ur[2], ur[3]
            key = c1
        else:
            key = c1
        self.push_undo("sort")
        has_header = self._looks_like_header(r1, c1, c2)
        self.sheet.sort_range(r1, c1, r2, c2, key, ascending, has_header)
        self.model.refresh_values()

    def sort_dialog(self):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2 and c1 == c2:
            ur = self.sheet.used_range()
            r1, c1, r2, c2 = 0, 0, ur[2], ur[3]
        dlg = QDialog(self)
        dlg.setWindowTitle("Sort Range")
        col_box = QComboBox()
        for c in range(c1, c2 + 1):
            label = self.wb.display(self.sheet, r1, c) or col_to_name(c)
            col_box.addItem(f"{col_to_name(c)} — {label}", c)
        order = QComboBox()
        order.addItems(["Ascending (A→Z, 0→9)", "Descending (Z→A, 9→0)"])
        header = QCheckBox("My data has a header row")
        header.setChecked(self._looks_like_header(r1, c1, c2))
        form = QFormLayout()
        form.addRow("Sort by column:", col_box)
        form.addRow("Order:", order)
        form.addRow("", header)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        lay = QVBoxLayout(dlg)
        lay.addWidget(QLabel(f"Range: {cell_name(r1, c1)}:{cell_name(r2, c2)}"))
        lay.addLayout(form)
        lay.addWidget(bb)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        self.push_undo("sort")
        self.sheet.sort_range(r1, c1, r2, c2, col_box.currentData(),
                              order.currentIndex() == 0, header.isChecked())
        self.model.refresh_values()

    def _looks_like_header(self, r1, c1, c2):
        """A first row of text over numeric columns is treated as a header."""
        texts = 0
        numbers = 0
        for c in range(c1, c2 + 1):
            v = self.wb.value_at(self.sheet.name, r1, c)
            if isinstance(v, str) and v.strip():
                texts += 1
            v2 = self.wb.value_at(self.sheet.name, r1 + 1, c)
            if isinstance(v2, (int, float)) and not isinstance(v2, bool):
                numbers += 1
        return texts and numbers

    def remove_duplicates(self):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2:
            ur = self.sheet.used_range()
            r1, c1, r2, c2 = 0, 0, ur[2], ur[3]
        has_header = self._looks_like_header(r1, c1, c2)
        start = r1 + (1 if has_header else 0)
        seen = set()
        keep_rows = []
        for r in range(start, r2 + 1):
            key = tuple(self.wb.display(self.sheet, r, c) for c in range(c1, c2 + 1))
            if key in seen:
                continue
            seen.add(key)
            keep_rows.append(r)
        removed = (r2 - start + 1) - len(keep_rows)
        if not removed:
            QMessageBox.information(self, "Remove Duplicates", "No duplicate rows found.")
            return
        if QMessageBox.question(
            self, "Remove Duplicates",
            f"{removed} duplicate row(s) will be removed. Continue?"
        ) != QMessageBox.StandardButton.Yes:
            return
        self.push_undo("remove duplicates")
        saved = [[self.sheet.cells.get((r, c)) for c in range(c1, c2 + 1)]
                 for r in keep_rows]
        self.sheet.clear_range(start, c1, r2, c2, contents=True, formats=True)
        for i, row in enumerate(saved):
            for j, cl in enumerate(row):
                if cl is not None:
                    self.sheet.cells[(start + i, c1 + j)] = cl
        self.wb.invalidate()
        self.model.refresh_values()
        self.statusBar().showMessage(f"Removed {removed} duplicate row(s)", 5000)

    def transpose(self):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2 and c1 == c2:
            return
        self.push_undo("transpose")
        block = {}
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cl = self.sheet.cells.get((r, c))
                if cl is not None:
                    block[(r - r1, c - c1)] = copy.copy(cl)
        self.sheet.clear_range(r1, c1, r2, c2, contents=True, formats=True)
        for (dr, dc), cl in block.items():
            self.sheet.cells[(r1 + dc, c1 + dr)] = cl
            self.sheet.grow_to(r1 + dc, c1 + dr)
        self.wb.invalidate()
        self.model.refresh_values()

    def make_chart(self):
        r1, c1, r2, c2 = self.selected_range()
        if r1 == r2 and c1 == c2:
            QMessageBox.information(self, "Chart",
                                    "Select the cells you want to chart first "
                                    "(labels in the first column, values to the right).")
            return
        has_header = self._looks_like_header(r1, c1, c2)
        headers = []
        if has_header:
            headers = [self.wb.display(self.sheet, r1, c) for c in range(c1, c2 + 1)]
            r1 += 1
        rows = []
        for r in range(r1, r2 + 1):
            row = []
            for c in range(c1, c2 + 1):
                v = self.wb.value_at(self.sheet.name, r, c)
                row.append(v.text if isinstance(v, ExcelError) else v)
            rows.append(row)
        ChartDialog(self, headers, rows, self.sheet.name).exec()

    # ------------------------------------------------------------------
    # navigation & search
    # ------------------------------------------------------------------
    def goto_reference(self):
        text = self.name_box.text().strip()
        rc = parse_a1(text)
        if rc is None:
            self.name_box.setText(self._current_ref())
            return
        r, c = rc
        self.sheet.grow_to(r, c)
        self.model.refresh()
        self.view.setCurrentIndex(self.model.index(r, c))
        self.view.setFocus()

    def goto_dialog(self):
        text, ok = QInputDialog.getText(self, "Go To", "Cell reference (e.g. B12):")
        if ok and text:
            self.name_box.setText(text)
            self.goto_reference()

    def show_find(self, replace):
        if self.find_dialog is None:
            self.find_dialog = FindReplaceDialog(self, sheet_search=self._search,
                                                 replace=True)
        self.find_dialog.show()
        self.find_dialog.raise_()
        self.find_dialog.find_edit.setFocus()

    def _search(self, needle, match_case, replacement=None, all_cells=False):
        sh = self.sheet
        ur = sh.used_range()
        start = self.view.currentIndex()
        sr, sc = (start.row(), start.column()) if start.isValid() else (0, 0)

        def matches(text):
            return needle in text if match_case else needle.lower() in text.lower()

        if replacement is not None and all_cells:
            count = 0
            self.push_undo("replace all")
            for (r, c) in list(sh.cells.keys()):
                text = raw_text(sh, r, c)
                if text and matches(text):
                    new = (text.replace(needle, replacement) if match_case
                           else _ireplace(text, needle, replacement))
                    sh.set_raw(r, c, new)
                    count += 1
            self.model.refresh_values()
            return count

        cells = [(r, c) for r in range(0, ur[2] + 1) for c in range(0, ur[3] + 1)]
        try:
            begin = cells.index((sr, sc)) + 1
        except ValueError:
            begin = 0
        order = cells[begin:] + cells[:begin]
        for (r, c) in order:
            text = raw_text(sh, r, c) or self.wb.display(sh, r, c)
            if text and matches(text):
                if replacement is not None:
                    self.push_undo("replace")
                    new = (text.replace(needle, replacement) if match_case
                           else _ireplace(text, needle, replacement))
                    sh.set_raw(r, c, new)
                    self.model.refresh_values()
                self.view.setCurrentIndex(self.model.index(r, c))
                self.view.scrollTo(self.model.index(r, c))
                return True
        return False

    # ------------------------------------------------------------------
    # view state
    # ------------------------------------------------------------------
    def zoom_by(self, steps):
        self.set_zoom(self._zoom + steps * 10)

    def set_zoom(self, percent):
        percent = max(50, min(250, int(percent)))
        if percent == self._zoom:
            return
        self._zoom = percent
        f = self.view.font()
        f.setPointSizeF(11 * percent / 100)
        self.view.setFont(f)
        self.view.verticalHeader().setDefaultSectionSize(int(22 * percent / 100))
        self.view.horizontalHeader().setDefaultSectionSize(int(92 * percent / 100))
        self._apply_sheet_geometry()
        self.lbl_zoom.setText(f"{percent}%")
        self.zoom_slider.blockSignals(True)
        self.zoom_slider.setValue(percent)
        self.zoom_slider.blockSignals(False)

    def toggle_fullscreen(self):
        self.showFullScreen() if self.a_fullscreen.isChecked() else self.showNormal()

    def _current_ref(self):
        idx = self.view.currentIndex()
        return cell_name(idx.row(), idx.column()) if idx.isValid() else "A1"

    def _on_current(self, current: QModelIndex, previous: QModelIndex):
        if not current.isValid():
            return
        r, c = current.row(), current.column()
        self.name_box.setText(cell_name(r, c))
        self.lbl_cell.setText(cell_name(r, c))
        self.formula_bar.blockSignals(True)
        self.formula_bar.setText(raw_text(self.sheet, r, c))
        self.formula_bar.blockSignals(False)
        st = self.sheet.style(r, c)
        for act, val in ((self.a_bold, st.bold), (self.a_italic, st.italic),
                         (self.a_underline, st.underline), (self.a_strike, st.strike),
                         (self.a_wrap, st.wrap)):
            act.blockSignals(True)
            act.setChecked(val)
            act.blockSignals(False)
        for act, key in ((self.a_al, "left"), (self.a_ac, "center"), (self.a_ar, "right")):
            act.blockSignals(True)
            act.setChecked(st.halign == key)
            act.blockSignals(False)
        self.font_box.blockSignals(True)
        self.font_box.setCurrentFont(QFont(st.font))
        self.font_box.blockSignals(False)
        self.size_box.blockSignals(True)
        self.size_box.setCurrentText(str(int(st.size)))
        self.size_box.blockSignals(False)
        v = self.wb.value_at(self.sheet.name, r, c)
        self.lbl_info.setText(v.text if isinstance(v, ExcelError) else "")

    def _on_selection(self, *_):
        r1, c1, r2, c2 = self.selected_range()
        values = []
        count = 0
        for r in range(r1, min(r2, r1 + 5000) + 1):
            for c in range(c1, min(c2, c1 + 200) + 1):
                v = self.wb.value_at(self.sheet.name, r, c)
                if v is None or v == "":
                    continue
                count += 1
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    values.append(float(v))
        if values:
            total = sum(values)
            self.lbl_stats.setText(
                f"Count: {count}    Numbers: {len(values)}    Sum: {_fmt(total)}    "
                f"Average: {_fmt(total / len(values))}    "
                f"Min: {_fmt(min(values))}    Max: {_fmt(max(values))}")
        elif count:
            self.lbl_stats.setText(f"Count: {count}")
        else:
            self.lbl_stats.setText("")
        if (r1, c1) != (r2, c2):
            self.lbl_cell.setText(
                f"{cell_name(r1, c1)}:{cell_name(r2, c2)}  "
                f"({r2 - r1 + 1}R x {c2 - c1 + 1}C)")

    # ------------------------------------------------------------------
    def _cell_menu(self, pos):
        menu = QMenu(self)
        for a in (self.a_cut, self.a_copy, self.a_paste, self.a_paste_values, None,
                  self.a_ins_rows, self.a_ins_cols, self.a_del_rows, self.a_del_cols,
                  None, self.a_clear, self.a_clear_fmt, None, self.a_merge,
                  self.a_unmerge, None, self.a_fmt_dialog, self.a_chart):
            menu.addSeparator() if a is None else menu.addAction(a)
        menu.exec(self.view.viewport().mapToGlobal(pos))

    def _col_menu(self, pos):
        menu = QMenu(self)
        for a in (self.a_ins_cols, self.a_del_cols, self.a_col_width,
                  self.a_autofit, self.a_hide_cols, self.a_show_cols, None,
                  self.a_sort_asc, self.a_sort_desc):
            menu.addSeparator() if a is None else menu.addAction(a)
        menu.exec(self.view.horizontalHeader().mapToGlobal(pos))

    def _row_menu(self, pos):
        menu = QMenu(self)
        for a in (self.a_ins_rows, self.a_del_rows, self.a_row_height,
                  self.a_hide_rows, self.a_show_rows):
            menu.addAction(a)
        menu.exec(self.view.verticalHeader().mapToGlobal(pos))

    def _update_title(self):
        name = os.path.basename(self.wb.path) if self.wb.path else "Untitled Workbook"
        dirty = "*" if self.wb.modified else ""
        self.setWindowTitle(f"{dirty}{name} — Papyra Sheets")

    def maybe_save(self) -> bool:
        if not self.wb.modified:
            return True
        name = os.path.basename(self.wb.path) if self.wb.path else "this workbook"
        res = QMessageBox.question(
            self, "Save changes?", f"Save changes to {name} before closing?",
            QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard
            | QMessageBox.StandardButton.Cancel)
        if res == QMessageBox.StandardButton.Save:
            return self.save()
        return res == QMessageBox.StandardButton.Discard

    def closeEvent(self, event):
        if self.maybe_save():
            self.closed.emit(self)
            event.accept()
        else:
            event.ignore()


# ==========================================================================
# helpers
# ==========================================================================
def _float(text, fallback):
    try:
        return float(text)
    except (TypeError, ValueError):
        return fallback


def _fmt(v: float) -> str:
    if v == int(v) and abs(v) < 1e15:
        return f"{int(v):,}"
    return f"{v:,.4f}".rstrip("0").rstrip(".")


def _parse(raw):
    from .workbook import parse_input
    return parse_input(raw)


def _overlaps(a, b):
    return not (a[2] < b[0] or a[0] > b[2] or a[3] < b[1] or a[1] > b[3])


def _ireplace(text, needle, replacement):
    import re
    return re.sub(re.escape(needle), replacement.replace("\\", "\\\\"),
                  text, flags=re.IGNORECASE)


def _shift_decimals(code: str, delta: int) -> str:
    import re
    m = re.search(r"\.(0+)", code)
    current = len(m.group(1)) if m else 0
    new = max(0, min(9, current + delta))
    if m:
        if new == 0:
            return code.replace(m.group(0), "", 1)
        return code.replace(m.group(0), "." + "0" * new, 1)
    if new == 0:
        return code
    # insert before any trailing literal (%, currency suffix, etc.)
    m2 = re.search(r"[#0,]+", code)
    if not m2:
        return code
    return code[:m2.end()] + "." + "0" * new + code[m2.end():]


def _shift_formula(formula: str, dr: int, dc: int) -> str:
    """Relative-reference adjustment for fill-down / fill-right."""
    import re

    def repl(m):
        col_abs, col, row_abs, row = m.group(1), m.group(2), m.group(3), m.group(4)
        from .formula import col_to_name, name_to_col
        c = name_to_col(col) + (0 if col_abs else dc)
        r = int(row) - 1 + (0 if row_abs else dr)
        if c < 0 or r < 0:
            return "#REF!"
        return f"{col_abs}{col_to_name(c)}{row_abs}{r + 1}"

    return re.sub(r"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})", repl, formula)
