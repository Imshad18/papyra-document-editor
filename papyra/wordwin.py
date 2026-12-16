"""The word-processor window."""
from __future__ import annotations

import datetime
import os

from PySide6.QtCore import QSize, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import (QAction, QActionGroup, QColor, QDesktopServices,
                           QFont, QFontDatabase, QGuiApplication, QImage,
                           QKeySequence, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextFrameFormat,
                           QTextImageFormat, QTextLength, QTextListFormat,
                           QTextTableFormat)
from PySide6.QtPrintSupport import (QPrintDialog, QPrinter, QPrintPreviewDialog)
from PySide6.QtWidgets import (QApplication, QColorDialog, QComboBox,
                               QFileDialog, QFontComboBox, QInputDialog,
                               QLabel, QMainWindow, QMenu, QMessageBox,
                               QSlider, QTextEdit, QToolBar, QVBoxLayout,
                               QWidget)

from . import docxio, icons, settings
from .dialogs import (FindReplaceDialog, InsertTableDialog, PageSetupDialog,
                      ShortcutsDialog, WordCountDialog)
from .pageview import PageCanvas, PageRuler
from .pdfexport import PageSetup, export_qdocument_pdf, print_qdocument

OPEN_FILTER = (
    "All Documents (*.docx *.docm *.dotx *.doc *.dot *.rtf *.odt *.ott "
    "*.txt *.md *.log *.html *.htm);;"
    "Word Document (*.docx *.docm *.dotx);;"
    "Word 97-2003 Document (*.doc *.dot);;"
    "Rich Text Format (*.rtf);;"
    "OpenDocument Text (*.odt *.ott);;"
    "Web Page (*.html *.htm);;"
    "Plain Text (*.txt *.md *.log);;"
    "All Files (*)")

SAVE_FILTER = (
    "Word Document (*.docx);;"
    "Word 97-2003 Document (*.doc);;"
    "Rich Text Format (*.rtf);;"
    "OpenDocument Text (*.odt);;"
    "PDF Document (*.pdf);;"
    "Web Page (*.html);;"
    "Plain Text (*.txt);;"
    "All Files (*)")

DOC_FILTER = OPEN_FILTER            # kept for older callers

FONT_SIZES = ["8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28",
              "32", "36", "48", "72"]

STYLES = [
    ("Normal", 0, 11, False),
    ("Title", 1, 26, True),
    ("Heading 1", 1, 20, True),
    ("Heading 2", 2, 16, True),
    ("Heading 3", 3, 14, True),
    ("Heading 4", 4, 12, True),
    ("Quote", 0, 11, False),
    ("Code", 0, 10, False),
]


class WordWindow(QMainWindow):
    closed = Signal(object)

    def __init__(self, app_ctx, path: str | None = None):
        super().__init__()
        self.ctx = app_ctx
        self.path = ""
        self.page = PageSetup()
        self.find_dialog = None
        self._loading = False

        self.editor = PageCanvas(page=self.page)
        self.ruler = PageRuler(self.editor)

        centre = QWidget(self)
        box = QVBoxLayout(centre)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(0)
        box.addWidget(self.ruler)
        box.addWidget(self.editor, 1)
        self.setCentralWidget(centre)
        self.setWindowIcon(icons.app_icon())
        self.resize(1200, 860)

        self._build_actions()
        self._build_menus()
        self._build_toolbars()
        self._build_status()
        self._apply_theme()

        self.editor.currentCharFormatChanged.connect(self._sync_format_ui)
        self.editor.cursorPositionChanged.connect(self._on_cursor_moved)
        self.editor.document().modificationChanged.connect(self._update_title)
        self.editor.document().contentsChanged.connect(self._schedule_counts)
        self.editor.zoomChanged.connect(self._on_zoom_changed)
        self.editor.pageChanged.connect(self._on_page_changed)

        self._count_timer = QTimer(self)
        self._count_timer.setSingleShot(True)
        self._count_timer.setInterval(400)
        self._count_timer.timeout.connect(self._update_counts)

        base = QFont(settings.get("writer/font", "Calibri"),
                     int(settings.get("writer/size", 11)))
        self.editor.setFont(base)
        self.editor.document().setDefaultFont(base)
        self.editor.set_margin_guides(settings.get("writer/guides", False))
        self._set_page_width_mode(settings.get("writer/pageWidth", True))
        self.editor.set_zoom(int(settings.get("writer/zoom", 100)))
        self.ruler.setVisible(settings.get("writer/ruler", True))

        if path:
            self.load(path)
        else:
            self.new_document()

    # ------------------------------------------------------------------
    # actions
    # ------------------------------------------------------------------
    def _act(self, text, slot=None, shortcut=None, icon=None, checkable=False,
             tip=None):
        a = QAction(text, self)
        if icon is not None:
            a.setIcon(icon)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        if checkable:
            a.setCheckable(True)
        if slot:
            a.triggered.connect(slot)
        a.setToolTip(tip or text.replace("&", "") +
                     (f"  ({QKeySequence(shortcut).toString()})" if shortcut else ""))
        return a

    def _build_actions(self):
        icons.sync_theme()
        ed = self.editor
        self.a_new = self._act("&New Document", self.ctx.new_document, "Ctrl+N",
                               icons.doc_icon(letter="W"))
        self.a_new_sheet = self._act("New &Workbook", self.ctx.new_workbook,
                                     "Ctrl+Shift+N", icons.grid_icon())
        self.a_open = self._act("&Open…", self.open_file, "Ctrl+O",
                                icons.tool_icon("open"))
        self.a_open_pdf = self._act("Open &PDF…", self.open_pdf_file,
                                    icon=icons.pdf_icon())
        self.a_save = self._act("&Save", self.save, "Ctrl+S",
                                icons.tool_icon("save"))
        self.a_save_as = self._act("Save &As…", self.save_as, "Ctrl+Shift+S")
        self.a_pdf = self._act("Export as &PDF…", self.export_pdf, "Ctrl+Shift+P",
                               icons.pdf_icon())
        self.a_print = self._act("&Print…", self.print_doc, "Ctrl+P",
                                 icons.tool_icon("print"))
        self.a_preview = self._act("Print Pre&view…", self.print_preview)
        self.a_page_setup = self._act("Page Set&up…", self.page_setup)
        self.a_close = self._act("&Close Window", self.close, "Ctrl+W")

        self.a_undo = self._act("&Undo", ed.undo, "Ctrl+Z", icons.arrow_icon("left"))
        self.a_redo = self._act("&Redo", ed.redo, "Ctrl+Y", icons.arrow_icon("right"))
        self.a_cut = self._act("Cu&t", ed.cut, "Ctrl+X", icons.tool_icon("cut"))
        self.a_copy = self._act("&Copy", ed.copy, "Ctrl+C", icons.tool_icon("copy"))
        self.a_paste = self._act("&Paste", ed.paste, "Ctrl+V", icons.tool_icon("paste"))
        self.a_paste_plain = self._act("Paste &Special (plain text)",
                                       self.paste_plain, "Ctrl+Shift+V")
        self.a_select_all = self._act("Select &All", ed.selectAll, "Ctrl+A")
        self.a_find = self._act("&Find…", lambda: self.show_find(False), "Ctrl+F",
                                icons.tool_icon("find"))
        self.a_replace = self._act("R&eplace…", lambda: self.show_find(True), "Ctrl+H")

        ed.undoAvailable.connect(self.a_undo.setEnabled)
        ed.redoAvailable.connect(self.a_redo.setEnabled)
        ed.copyAvailable.connect(self.a_cut.setEnabled)
        ed.copyAvailable.connect(self.a_copy.setEnabled)
        self.a_undo.setEnabled(False)
        self.a_redo.setEnabled(False)

        self.a_bold = self._act("&Bold", self.toggle_bold, "Ctrl+B",
                                icons.glyph("B", bold=True), checkable=True)
        self.a_italic = self._act("&Italic", self.toggle_italic, "Ctrl+I",
                                  icons.glyph("I", italic=True), checkable=True)
        self.a_underline = self._act("&Underline", self.toggle_underline, "Ctrl+U",
                                     icons.glyph("U", underline=True), checkable=True)
        self.a_strike = self._act("Stri&kethrough", self.toggle_strike, "Ctrl+Shift+K",
                                  icons.glyph("S", strike=True), checkable=True)
        self.a_sub = self._act("Su&bscript", self.toggle_sub, "Ctrl+=",
                               icons.glyph("x₂", family="Segoe UI"), checkable=True)
        self.a_sup = self._act("Su&perscript", self.toggle_sup, "Ctrl+Shift+=",
                               icons.glyph("x²", family="Segoe UI"), checkable=True)
        self.a_color = self._act("Font &Colour…", self.pick_color,
                                 icon=icons.color_icon("A", "#c0392b"))
        self.a_highlight = self._act("Text &Highlight…", self.pick_highlight,
                                     icon=icons.color_icon("A", "#f1c40f"))
        self.a_clear_fmt = self._act("Clear &Formatting", self.clear_format, "Ctrl+Space",
                                     icons.glyph("A̶", family="Segoe UI"))

        self.a_left = self._act("Align &Left", lambda: self.set_align(Qt.AlignmentFlag.AlignLeft),
                                "Ctrl+L", icons.lines_icon("left"), checkable=True)
        self.a_center = self._act("&Centre", lambda: self.set_align(Qt.AlignmentFlag.AlignHCenter),
                                  "Ctrl+E", icons.lines_icon("center"), checkable=True)
        self.a_right = self._act("Align &Right", lambda: self.set_align(Qt.AlignmentFlag.AlignRight),
                                 "Ctrl+R", icons.lines_icon("right"), checkable=True)
        self.a_justify = self._act("&Justify", lambda: self.set_align(Qt.AlignmentFlag.AlignJustify),
                                   "Ctrl+J", icons.lines_icon("justify"), checkable=True)
        align_group = QActionGroup(self)
        for a in (self.a_left, self.a_center, self.a_right, self.a_justify):
            align_group.addAction(a)
        align_group.setExclusive(True)

        self.a_bullets = self._act("&Bulleted List", lambda: self.set_list("bullet"),
                                   "Ctrl+Shift+L", icons.lines_icon(bullets="bullet"),
                                   checkable=True)
        self.a_numbers = self._act("&Numbered List", lambda: self.set_list("number"),
                                   "Ctrl+Shift+O", icons.lines_icon(bullets="number"),
                                   checkable=True)
        self.a_indent = self._act("Increase &Indent", lambda: self.change_indent(1),
                                  "Ctrl+M", icons.arrow_icon("right", circular=False))
        self.a_outdent = self._act("Decrease I&ndent", lambda: self.change_indent(-1),
                                   "Ctrl+Shift+M", icons.arrow_icon("left", circular=False))

        self.a_ins_table = self._act("&Table…", self.insert_table, icon=icons.grid_icon())
        self.a_ins_image = self._act("&Picture…", self.insert_image,
                                     icon=icons.tool_icon("image"))
        self.a_ins_link = self._act("&Hyperlink…", self.insert_link, "Ctrl+K",
                                    icons.tool_icon("link"))
        self.a_ins_break = self._act("Page &Break", self.insert_page_break,
                                     "Ctrl+Return", icons.tool_icon("break"))
        self.a_ins_rule = self._act("Horizontal &Line", self.insert_rule)
        self.a_ins_date = self._act("&Date", lambda: self.insert_text(
            datetime.date.today().strftime("%d %B %Y")), "Ctrl+;")
        self.a_ins_time = self._act("Ti&me", lambda: self.insert_text(
            datetime.datetime.now().strftime("%H:%M")), "Ctrl+Shift+;")
        self.a_ins_symbol = self._act("&Symbol…", self.insert_symbol,
                                      icon=icons.tool_icon("symbol"))

        self.a_row_above = self._act("Insert Row &Above", lambda: self.table_op("row_above"))
        self.a_row_below = self._act("Insert Row &Below", lambda: self.table_op("row_below"))
        self.a_col_left = self._act("Insert Column &Left", lambda: self.table_op("col_left"))
        self.a_col_right = self._act("Insert Column &Right", lambda: self.table_op("col_right"))
        self.a_del_row = self._act("&Delete Row", lambda: self.table_op("del_row"))
        self.a_del_col = self._act("De&lete Column", lambda: self.table_op("del_col"))
        self.a_merge = self._act("&Merge Cells", lambda: self.table_op("merge"))
        self.a_split = self._act("&Split Cells", lambda: self.table_op("split"))

        self.a_word_count = self._act("&Word Count…", self.word_count, "Ctrl+Shift+C")
        self.a_case = self._act("Change &Case…", self.change_case, "Shift+F3")
        self.a_readonly = self._act("&Read-only Mode", self.toggle_readonly, checkable=True)
        self.a_dark = self._act("&Dark Mode", self.toggle_dark, checkable=True)
        self.a_dark.setChecked(settings.get("ui/dark", False))
        self.a_pagewidth = self._act("&Page Width Layout", self.toggle_page_width,
                                     checkable=True)
        self.a_zoom_in = self._act("Zoom &In", lambda: self.editor.set_zoom(
            self.editor.zoom_percent() + 10), "Ctrl++")
        self.a_zoom_out = self._act("Zoom &Out", lambda: self.editor.set_zoom(
            self.editor.zoom_percent() - 10), "Ctrl+-")
        self.a_zoom_reset = self._act("&Reset Zoom", lambda: self.editor.set_zoom(100), "Ctrl+0")
        self.a_zoom_page = self._act("Fit &Whole Page",
                                     lambda: self.editor.zoom_to_fit(True))
        self.a_zoom_width = self._act("Fit Page &Width",
                                      lambda: self.editor.zoom_to_fit(False))
        self.a_ruler = self._act("Show &Ruler", self.toggle_ruler, checkable=True)
        self.a_ruler.setChecked(settings.get("writer/ruler", True))
        self.a_guides = self._act("Show &Margin Guides", self.toggle_guides,
                                  checkable=True)
        self.a_guides.setChecked(settings.get("writer/guides", False))
        self.a_goto = self._act("&Go to Page…", self.go_to_page, "Ctrl+G")
        self.a_fullscreen = self._act("&Full Screen", self.toggle_fullscreen, "F11",
                                      checkable=True)
        self.a_assoc = self._act("File &Associations…", self.ctx.file_associations)
        self.a_shortcuts = self._act("&Keyboard Shortcuts", lambda: ShortcutsDialog(self).exec())
        self.a_about = self._act("&About Papyra", self.ctx.about)

    # ------------------------------------------------------------------
    def _build_menus(self):
        mb = self.menuBar()
        m = mb.addMenu("&File")
        m.addAction(self.a_new)
        m.addAction(self.a_new_sheet)
        m.addAction(self.a_open)
        m.addAction(self.a_open_pdf)
        self.recent_menu = m.addMenu("Open &Recent")
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        m.addSeparator()
        m.addAction(self.a_save)
        m.addAction(self.a_save_as)
        m.addAction(self.a_pdf)
        m.addSeparator()
        m.addAction(self.a_page_setup)
        m.addAction(self.a_preview)
        m.addAction(self.a_print)
        m.addSeparator()
        m.addAction(self.a_close)
        m.addAction(self._act("E&xit", self.ctx.quit, "Ctrl+Q"))

        m = mb.addMenu("&Edit")
        for a in (self.a_undo, self.a_redo, None, self.a_cut, self.a_copy,
                  self.a_paste, self.a_paste_plain, None, self.a_select_all,
                  None, self.a_find, self.a_replace):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Insert")
        for a in (self.a_ins_table, self.a_ins_image, self.a_ins_link, None,
                  self.a_ins_break, self.a_ins_rule, None, self.a_ins_date,
                  self.a_ins_time, self.a_ins_symbol):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("F&ormat")
        for a in (self.a_bold, self.a_italic, self.a_underline, self.a_strike,
                  self.a_sub, self.a_sup, None, self.a_color, self.a_highlight,
                  self.a_case, self.a_clear_fmt, None, self.a_left, self.a_center,
                  self.a_right, self.a_justify, None, self.a_bullets,
                  self.a_numbers, self.a_indent, self.a_outdent):
            m.addSeparator() if a is None else m.addAction(a)
        sp = m.addMenu("Line &Spacing")
        for label, val in (("Single", 100), ("1.15", 115), ("1.5", 150), ("Double", 200)):
            sp.addAction(self._act(label, lambda _=False, v=val: self.set_line_spacing(v)))
        m.addAction(self._act("Paragraph S&pacing…", self.paragraph_spacing))

        m = mb.addMenu("&Table")
        for a in (self.a_ins_table, None, self.a_row_above, self.a_row_below,
                  self.a_col_left, self.a_col_right, None, self.a_del_row,
                  self.a_del_col, None, self.a_merge, self.a_split):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&View")
        for a in (self.a_pagewidth, self.a_ruler, self.a_guides, None,
                  self.a_zoom_in, self.a_zoom_out, self.a_zoom_reset,
                  self.a_zoom_width, self.a_zoom_page, None, self.a_goto,
                  None, self.a_dark, self.a_readonly, None, self.a_fullscreen):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Tools")
        m.addAction(self.a_word_count)
        m.addAction(self.a_assoc)
        m.addAction(self._act("Open Containing &Folder", self.open_folder))

        m = mb.addMenu("&Help")
        m.addAction(self.a_shortcuts)
        m.addAction(self.a_about)

        self.editor.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.editor.customContextMenuRequested.connect(self._context_menu)

    def _context_menu(self, pos):
        menu = self.editor.createStandardContextMenu()
        menu.addSeparator()
        menu.addAction(self.a_bold)
        menu.addAction(self.a_italic)
        menu.addAction(self.a_underline)
        if self.editor.textCursor().currentTable() is not None:
            t = menu.addMenu("Table")
            for a in (self.a_row_above, self.a_row_below, self.a_col_left,
                      self.a_col_right, self.a_del_row, self.a_del_col,
                      self.a_merge, self.a_split):
                t.addAction(a)
        menu.addSeparator()
        menu.addAction(self.a_ins_link)
        menu.exec(self.editor.mapToGlobal(pos))

    def _build_toolbars(self):
        tb = QToolBar("Standard")
        tb.setIconSize(QSize(20, 20))
        tb.setObjectName("standard")
        for a in (self.a_new, self.a_open, self.a_save, None, self.a_print,
                  self.a_pdf, None, self.a_undo, self.a_redo, None,
                  self.a_cut, self.a_copy, self.a_paste, None, self.a_find):
            tb.addSeparator() if a is None else tb.addAction(a)
        self.addToolBar(tb)

        self.addToolBarBreak()
        fb = QToolBar("Formatting")
        fb.setIconSize(QSize(20, 20))
        fb.setObjectName("formatting")

        self.style_box = QComboBox()
        self.style_box.addItems([s[0] for s in STYLES])
        self.style_box.setFixedWidth(110)
        self.style_box.activated.connect(self.apply_style)
        fb.addWidget(self.style_box)

        self.font_box = QFontComboBox()
        self.font_box.setFixedWidth(180)
        self.font_box.currentFontChanged.connect(self.set_font_family)
        fb.addWidget(self.font_box)

        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.addItems(FONT_SIZES)
        self.size_box.setFixedWidth(64)
        self.size_box.activated.connect(lambda: self.set_font_size(self.size_box.currentText()))
        self.size_box.lineEdit().returnPressed.connect(
            lambda: self.set_font_size(self.size_box.currentText()))
        fb.addWidget(self.size_box)

        fb.addSeparator()
        for a in (self.a_bold, self.a_italic, self.a_underline, self.a_strike,
                  self.a_sub, self.a_sup, None, self.a_color, self.a_highlight,
                  self.a_clear_fmt, None, self.a_left, self.a_center, self.a_right,
                  self.a_justify, None, self.a_bullets, self.a_numbers,
                  self.a_outdent, self.a_indent, None, self.a_ins_table,
                  self.a_ins_image, self.a_ins_link):
            fb.addSeparator() if a is None else fb.addAction(a)
        self.addToolBar(fb)

    def _build_status(self):
        sb = self.statusBar()
        sb.setSizeGripEnabled(True)
        self.lbl_page = QLabel("Page 1 of 1")
        self.lbl_page.setToolTip("Click to jump to a page")
        self.lbl_page.setCursor(Qt.CursorShape.PointingHandCursor)
        self.lbl_counts = QLabel("0 words")
        self.lbl_pos = QLabel("Ln 1, Col 1")
        self.lbl_info = QLabel("")
        sb.addWidget(self.lbl_page)
        sb.addWidget(self.lbl_counts)
        sb.addWidget(self.lbl_pos)
        sb.addWidget(self.lbl_info, 1)

        credit = QLabel("Papyra — by Shadab")
        credit.setStyleSheet("color:palette(mid);padding-right:8px")
        sb.addPermanentWidget(credit)

        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(25, 500)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(140)
        self.zoom_slider.valueChanged.connect(self.editor.set_zoom)
        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setFixedWidth(44)
        sb.addPermanentWidget(self.zoom_slider)
        sb.addPermanentWidget(self.lbl_zoom)

    def _apply_theme(self):
        dark = settings.get("ui/dark", False)
        self.editor.set_dark(dark)
        self.ruler.update()
        self.a_dark.setChecked(dark)

    # ------------------------------------------------------------------
    # file handling
    # ------------------------------------------------------------------
    def new_document(self):
        self.editor.clear()
        self.path = ""
        self.editor.document().setModified(False)
        self._update_title()
        self._update_counts()

    def load(self, path: str):
        self._loading = True
        try:
            html, note = docxio.load_html(path)
            self.editor.setHtml(html)
            self.path = os.path.abspath(path)
            self.editor.document().setModified(False)
            settings.push_recent(self.path)
            # a note belongs in the status bar, not in a modal box the user
            # has to dismiss every single time they open a file
            self.lbl_info.setText(note.split(".")[0] + "." if note else "")
            self.lbl_info.setToolTip(note)
            if note:
                self.statusBar().showMessage(note, 12000)
        except Exception as exc:
            QMessageBox.critical(self, "Cannot open file",
                                 f"{os.path.basename(path)}\n\n{exc}")
            self.lbl_info.setText("")
        finally:
            self._loading = False
        self._update_title()
        self._update_counts()

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open Document", self._start_dir(), OPEN_FILTER)
        if path:
            self.ctx.open_path(path, prefer=self)

    def open_pdf_file(self):
        self.ctx.open_pdf_dialog(self)

    def _start_dir(self):
        return os.path.dirname(self.path) if self.path else \
            settings.get("lastDir", os.path.expanduser("~"))

    def save(self) -> bool:
        if not self.path:
            return self.save_as()
        return self._write(self.path)

    def save_as(self) -> bool:
        start = self.path or os.path.join(self._start_dir(), "Document.docx")
        path, chosen = QFileDialog.getSaveFileName(
            self, "Save Document As", start, SAVE_FILTER)
        if not path:
            return False
        if not os.path.splitext(path)[1]:
            # take the extension from the filter the user picked
            import re as _re
            match = _re.search(r"\*(\.[a-z0-9]+)", chosen or "")
            path += match.group(1) if match else ".docx"
        return self._write(path)

    def _write(self, path: str) -> bool:
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            docxio.save_document(self.editor.document(), path, self.page)
            self.path = os.path.abspath(path)
            self.editor.document().setModified(False)
            settings.push_recent(self.path)
            settings.put("lastDir", os.path.dirname(self.path))
            self.statusBar().showMessage(f"Saved to {self.path}", 4000)
            self._update_title()
            return True
        except Exception as exc:
            QMessageBox.critical(self, "Cannot save", str(exc))
            return False
        finally:
            QGuiApplication.restoreOverrideCursor()

    def export_pdf(self):
        default = os.path.splitext(self.path)[0] + ".pdf" if self.path else \
            os.path.join(self._start_dir(), "Document.pdf")
        path, _ = QFileDialog.getSaveFileName(self, "Export as PDF", default,
                                              "PDF Document (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            export_qdocument_pdf(self.editor.document(), path, self.page,
                                 os.path.basename(self.path or "Document"))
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

    def print_doc(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle("Print Document")
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            print_qdocument(self.editor.document(), printer, self.page,
                            os.path.basename(self.path or "Document"))

    def print_preview(self):
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintPreviewDialog(printer, self)
        dlg.resize(950, 780)
        dlg.paintRequested.connect(
            lambda p: print_qdocument(self.editor.document(), p, self.page,
                                      os.path.basename(self.path or "Document")))
        dlg.exec()

    def page_setup(self):
        dlg = PageSetupDialog(self, self.page)
        if dlg.exec() == PageSetupDialog.DialogCode.Accepted:
            self.page = dlg.apply()
            self.editor.set_page_setup(self.page)
            self.ruler.update()
            self._set_page_width_mode(self.a_pagewidth.isChecked())

    def open_folder(self):
        if self.path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(self.path)))

    def _fill_recent(self):
        self.recent_menu.clear()
        files = settings.recent_files()
        if not files:
            self.recent_menu.addAction(self._act("(nothing yet)")).setEnabled(False)
            return
        for f in files:
            act = QAction(os.path.basename(f), self)
            act.setToolTip(f)
            act.triggered.connect(lambda _=False, p=f: self.ctx.open_path(p))
            self.recent_menu.addAction(act)
        self.recent_menu.addSeparator()
        self.recent_menu.addAction(self._act("Clear List", settings.clear_recent))

    # ------------------------------------------------------------------
    # formatting
    # ------------------------------------------------------------------
    def _merge_char(self, fmt: QTextCharFormat):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)

    def toggle_bold(self):
        f = QTextCharFormat()
        f.setFontWeight(QFont.Weight.Bold if self.a_bold.isChecked() else QFont.Weight.Normal)
        self._merge_char(f)

    def toggle_italic(self):
        f = QTextCharFormat()
        f.setFontItalic(self.a_italic.isChecked())
        self._merge_char(f)

    def toggle_underline(self):
        f = QTextCharFormat()
        f.setFontUnderline(self.a_underline.isChecked())
        self._merge_char(f)

    def toggle_strike(self):
        f = QTextCharFormat()
        f.setFontStrikeOut(self.a_strike.isChecked())
        self._merge_char(f)

    def toggle_sub(self):
        f = QTextCharFormat()
        f.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSubScript
                               if self.a_sub.isChecked()
                               else QTextCharFormat.VerticalAlignment.AlignNormal)
        self.a_sup.setChecked(False)
        self._merge_char(f)

    def toggle_sup(self):
        f = QTextCharFormat()
        f.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript
                               if self.a_sup.isChecked()
                               else QTextCharFormat.VerticalAlignment.AlignNormal)
        self.a_sub.setChecked(False)
        self._merge_char(f)

    def pick_color(self):
        col = QColorDialog.getColor(self.editor.textColor(), self, "Font Colour")
        if col.isValid():
            f = QTextCharFormat()
            f.setForeground(col)
            self._merge_char(f)
            self.a_color.setIcon(icons.color_icon("A", col.name()))

    def pick_highlight(self):
        col = QColorDialog.getColor(QColor("#ffff00"), self, "Highlight Colour")
        if col.isValid():
            f = QTextCharFormat()
            f.setBackground(col)
            self._merge_char(f)
            self.a_highlight.setIcon(icons.color_icon("A", col.name()))

    def clear_format(self):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
        fmt = QTextCharFormat()
        fmt.setFont(self.editor.document().defaultFont())
        cursor.setCharFormat(fmt)
        block = QTextBlockFormat()
        block.setAlignment(Qt.AlignmentFlag.AlignLeft)
        cursor.setBlockFormat(block)

    def set_font_family(self, font: QFont):
        f = QTextCharFormat()
        f.setFontFamilies([font.family()])
        self._merge_char(f)

    def set_font_size(self, text):
        try:
            size = float(str(text))
        except ValueError:
            return
        if size <= 0:
            return
        f = QTextCharFormat()
        f.setFontPointSize(size)
        self._merge_char(f)

    def set_align(self, alignment):
        self.editor.setAlignment(alignment)

    def set_list(self, kind):
        cursor = self.editor.textCursor()
        current = cursor.currentList()
        want_on = self.a_bullets.isChecked() if kind == "bullet" else self.a_numbers.isChecked()
        cursor.beginEditBlock()
        if current is not None and not want_on:
            fmt = cursor.blockFormat()
            fmt.setIndent(0)
            current.remove(cursor.block())
            cursor.setBlockFormat(fmt)
        else:
            style = (QTextListFormat.Style.ListDisc if kind == "bullet"
                     else QTextListFormat.Style.ListDecimal)
            lf = QTextListFormat()
            lf.setStyle(style)
            lf.setIndent(max(1, cursor.blockFormat().indent()))
            cursor.createList(lf)
        cursor.endEditBlock()
        self._sync_paragraph_ui()

    def change_indent(self, delta):
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()
        fmt = cursor.blockFormat()
        lst = cursor.currentList()
        if lst is not None:
            lf = lst.format()
            lf.setIndent(max(1, lf.indent() + delta))
            lst.setFormat(lf)
        else:
            fmt.setIndent(max(0, fmt.indent() + delta))
            cursor.setBlockFormat(fmt)
        cursor.endEditBlock()

    def set_line_spacing(self, percent):
        cursor = self.editor.textCursor()
        fmt = cursor.blockFormat()
        fmt.setLineHeight(percent, QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        cursor.setBlockFormat(fmt)

    def paragraph_spacing(self):
        before, ok = QInputDialog.getDouble(self, "Paragraph Spacing",
                                            "Space before (pt):", 0, 0, 200, 1)
        if not ok:
            return
        after, ok = QInputDialog.getDouble(self, "Paragraph Spacing",
                                           "Space after (pt):", 8, 0, 200, 1)
        if not ok:
            return
        cursor = self.editor.textCursor()
        fmt = cursor.blockFormat()
        fmt.setTopMargin(before / 0.75)
        fmt.setBottomMargin(after / 0.75)
        cursor.setBlockFormat(fmt)

    def apply_style(self, index):
        name, level, size, bold = STYLES[index]
        cursor = self.editor.textCursor()
        cursor.beginEditBlock()
        cursor.select(QTextCursor.SelectionType.BlockUnderCursor)
        char = QTextCharFormat()
        char.setFontPointSize(size)
        char.setFontWeight(QFont.Weight.Bold if bold else QFont.Weight.Normal)
        char.setFontItalic(name == "Quote")
        base = self.editor.document().defaultFont().family()
        char.setFontFamilies(["Consolas" if name == "Code" else base])
        if name == "Code":
            char.setBackground(QColor("#f4f4f4"))
        else:
            char.setBackground(Qt.GlobalColor.transparent)
        char.setForeground(QColor("#1f3864") if level else
                           (QColor("#555555") if name == "Quote" else QColor("#1a1a1a")))
        block = QTextBlockFormat()
        block.setHeadingLevel(level)
        block.setTopMargin(10 if level else 0)
        block.setBottomMargin(6 if level else 6)
        if name == "Quote":
            block.setLeftMargin(28)
        cursor.mergeBlockFormat(block)
        cursor.mergeCharFormat(char)
        cursor.endEditBlock()
        self.editor.setFocus()

    def change_case(self):
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        text = cursor.selectedText()
        if not text:
            return
        options = ["UPPERCASE", "lowercase", "Title Case", "Sentence case", "tOGGLE cASE"]
        choice, ok = QInputDialog.getItem(self, "Change Case", "Convert to:",
                                          options, 0, False)
        if not ok:
            return
        if choice == "UPPERCASE":
            new = text.upper()
        elif choice == "lowercase":
            new = text.lower()
        elif choice == "Title Case":
            new = text.title()
        elif choice == "Sentence case":
            new = text[:1].upper() + text[1:].lower()
        else:
            new = text.swapcase()
        cursor.insertText(new)

    # ------------------------------------------------------------------
    # insert
    # ------------------------------------------------------------------
    def insert_table(self):
        dlg = InsertTableDialog(self)
        if dlg.exec() != InsertTableDialog.DialogCode.Accepted:
            return
        rows, cols, border, header, width = dlg.values()
        fmt = QTextTableFormat()
        fmt.setBorder(border)
        fmt.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
        fmt.setCellPadding(4)
        fmt.setCellSpacing(0)
        fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, width))
        cursor = self.editor.textCursor()
        table = cursor.insertTable(rows, cols, fmt)
        if header:
            hdr = QTextCharFormat()
            hdr.setFontWeight(QFont.Weight.Bold)
            hdr.setBackground(QColor("#eef2f7"))
            for c in range(cols):
                cell = table.cellAt(0, c)
                cur = cell.firstCursorPosition()
                cur.select(QTextCursor.SelectionType.BlockUnderCursor)
                cell.setFormat(_cell_format(QColor("#eef2f7")))
                cur.mergeCharFormat(hdr)
        self.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())

    def table_op(self, op):
        cursor = self.editor.textCursor()
        table = cursor.currentTable()
        if table is None:
            QMessageBox.information(self, "Table", "Place the cursor inside a table first.")
            return
        cell = table.cellAt(cursor)
        r, c = cell.row(), cell.column()
        if op == "row_above":
            table.insertRows(r, 1)
        elif op == "row_below":
            table.insertRows(r + 1, 1)
        elif op == "col_left":
            table.insertColumns(c, 1)
        elif op == "col_right":
            table.insertColumns(c + 1, 1)
        elif op == "del_row":
            table.removeRows(r, 1)
        elif op == "del_col":
            table.removeColumns(c, 1)
        elif op == "merge":
            if cursor.hasSelection():
                table.mergeCells(cursor)
            else:
                QMessageBox.information(self, "Merge Cells",
                                        "Select the cells you want to merge.")
        elif op == "split":
            table.splitCell(r, c, 1, 1)

    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Insert Picture", self._start_dir(),
            "Images (*.png *.jpg *.jpeg *.bmp *.gif *.webp);;All Files (*)")
        if not path:
            return
        img = QImage(path)
        if img.isNull():
            QMessageBox.warning(self, "Insert Picture", "That image could not be read.")
            return
        self.editor.insert_image(img, path)

    def insert_link(self):
        cursor = self.editor.textCursor()
        text = cursor.selectedText()
        url, ok = QInputDialog.getText(self, "Insert Hyperlink", "Address:",
                                       text="https://")
        if not ok or not url:
            return
        if not text:
            text, ok = QInputDialog.getText(self, "Insert Hyperlink",
                                            "Text to display:", text=url)
            if not ok:
                return
        fmt = QTextCharFormat()
        fmt.setAnchor(True)
        fmt.setAnchorHref(url)
        fmt.setForeground(QColor("#0563c1"))
        fmt.setFontUnderline(True)
        fmt.setToolTip(f"{url}  (Ctrl+click to open)")
        cursor.insertText(text, fmt)
        plain = QTextCharFormat()
        plain.setAnchor(False)
        plain.setForeground(QColor("#1a1a1a"))
        plain.setFontUnderline(False)
        self.editor.setCurrentCharFormat(plain)

    def insert_page_break(self):
        self.editor.insert_page_break()

    def insert_rule(self):
        self.editor.textCursor().insertHtml("<hr>")

    def insert_text(self, text):
        self.editor.textCursor().insertText(text)

    def insert_symbol(self):
        symbols = "© ® ™ § ¶ † ‡ • … – — ° ± × ÷ ≠ ≤ ≥ ≈ ∞ √ ∑ ∏ ∫ µ α β γ δ π Ω " \
                  "€ £ ¥ ₹ ¢ ← → ↑ ↓ ↔ ⇒ ⇔ ★ ☆ ✓ ✗ ☐ ☑ ♦ ♣ ♥ ♠"
        item, ok = QInputDialog.getItem(self, "Insert Symbol", "Symbol:",
                                        symbols.split(" "), 0, False)
        if ok and item:
            self.insert_text(item)

    def paste_plain(self):
        text = QApplication.clipboard().text()
        if text:
            self.editor.textCursor().insertText(text)

    # ------------------------------------------------------------------
    # view / tools
    # ------------------------------------------------------------------
    def show_find(self, replace):
        if self.find_dialog is None:
            self.find_dialog = FindReplaceDialog(self, editor=self.editor, replace=True)
        cursor = self.editor.textCursor()
        if cursor.hasSelection():
            self.find_dialog.find_edit.setText(cursor.selectedText())
        self.find_dialog.replace_edit.setVisible(True)
        self.find_dialog.show()
        self.find_dialog.raise_()
        self.find_dialog.find_edit.setFocus()
        self.find_dialog.find_edit.selectAll()

    def word_count(self):
        doc = self.editor.document()
        text = doc.toPlainText()
        words = len([w for w in text.split() if any(ch.isalnum() for ch in w)])
        chars = len(text)
        no_spaces = len(text.replace(" ", "").replace("\n", ""))
        paragraphs = sum(1 for b in _blocks(doc) if b.text().strip())
        stats = {
            "Pages": max(1, doc.pageCount()),
            "Words": words,
            "Characters (with spaces)": chars,
            "Characters (no spaces)": no_spaces,
            "Paragraphs": paragraphs,
            "Lines": doc.lineCount(),
        }
        WordCountDialog(self, stats).exec()

    def toggle_readonly(self):
        self.editor.setReadOnly(self.a_readonly.isChecked())
        self.lbl_info.setText("Read-only" if self.a_readonly.isChecked() else "")

    def toggle_dark(self):
        settings.put("ui/dark", self.a_dark.isChecked())
        self._apply_theme()

    def toggle_page_width(self):
        self._set_page_width_mode(self.a_pagewidth.isChecked())
        settings.put("writer/pageWidth", self.a_pagewidth.isChecked())

    def _set_page_width_mode(self, on: bool):
        """On: real sheets of paper. Off: one continuous strip (web layout)."""
        self.a_pagewidth.setChecked(on)
        self.editor.set_page_mode(on)
        self.ruler.setVisible(on and self.a_ruler.isChecked())
        self._on_page_changed(self.editor.current_page(),
                              self.editor.page_count())

    def toggle_ruler(self):
        show = self.a_ruler.isChecked()
        settings.put("writer/ruler", show)
        self.ruler.setVisible(show and self.a_pagewidth.isChecked())

    def toggle_guides(self):
        settings.put("writer/guides", self.a_guides.isChecked())
        self.editor.set_margin_guides(self.a_guides.isChecked())

    def go_to_page(self):
        total = self.editor.page_count()
        number, ok = QInputDialog.getInt(self, "Go to Page", f"Page (1-{total}):",
                                         self.editor.current_page(), 1, total)
        if ok:
            self.editor.go_to_page(number)

    def _on_page_changed(self, current: int, total: int):
        if self.editor.page_mode():
            self.lbl_page.setText(f"Page {current} of {total}")
        else:
            self.lbl_page.setText("Web layout")

    def toggle_fullscreen(self):
        self.showFullScreen() if self.a_fullscreen.isChecked() else self.showNormal()

    # ------------------------------------------------------------------
    # state sync
    # ------------------------------------------------------------------
    def _sync_format_ui(self, fmt: QTextCharFormat = None):
        fmt = fmt or self.editor.currentCharFormat()
        self.a_bold.setChecked(fmt.fontWeight() >= QFont.Weight.Bold)
        self.a_italic.setChecked(fmt.fontItalic())
        self.a_underline.setChecked(fmt.fontUnderline())
        self.a_strike.setChecked(fmt.fontStrikeOut())
        va = fmt.verticalAlignment()
        self.a_sub.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSubScript)
        self.a_sup.setChecked(va == QTextCharFormat.VerticalAlignment.AlignSuperScript)
        fams = fmt.fontFamilies()
        if isinstance(fams, (list, tuple)) and fams:
            family = str(fams[0])
        elif isinstance(fams, str):
            family = fams
        else:
            family = fmt.font().family()
        if family:
            self.font_box.blockSignals(True)
            self.font_box.setCurrentFont(QFont(family))
            self.font_box.blockSignals(False)
        size = fmt.fontPointSize() or self.editor.document().defaultFont().pointSizeF()
        self.size_box.blockSignals(True)
        self.size_box.setCurrentText(str(int(size)))
        self.size_box.blockSignals(False)

    def _sync_paragraph_ui(self):
        align = self.editor.alignment()
        self.a_left.setChecked(bool(align & Qt.AlignmentFlag.AlignLeft))
        self.a_center.setChecked(bool(align & Qt.AlignmentFlag.AlignHCenter))
        self.a_right.setChecked(bool(align & Qt.AlignmentFlag.AlignRight))
        self.a_justify.setChecked(bool(align & Qt.AlignmentFlag.AlignJustify))
        lst = self.editor.textCursor().currentList()
        style = lst.format().style() if lst is not None else None
        self.a_bullets.setChecked(style in (QTextListFormat.Style.ListDisc,
                                            QTextListFormat.Style.ListCircle,
                                            QTextListFormat.Style.ListSquare))
        self.a_numbers.setChecked(style in (QTextListFormat.Style.ListDecimal,
                                            QTextListFormat.Style.ListLowerAlpha,
                                            QTextListFormat.Style.ListUpperAlpha,
                                            QTextListFormat.Style.ListLowerRoman,
                                            QTextListFormat.Style.ListUpperRoman))

    def _on_cursor_moved(self):
        cursor = self.editor.textCursor()
        line = cursor.blockNumber() + 1
        col = cursor.positionInBlock() + 1
        extra = ""
        if cursor.hasSelection():
            sel = cursor.selectedText()
            extra = f"   |   {len(sel)} selected"
        table = cursor.currentTable()
        if table is not None:
            cell = table.cellAt(cursor)
            extra += f"   |   Table cell R{cell.row() + 1}C{cell.column() + 1}"
        self.lbl_pos.setText(f"Ln {line}, Col {col}{extra}")
        self._sync_paragraph_ui()

    def _schedule_counts(self):
        self._count_timer.start()

    def _update_counts(self):
        text = self.editor.toPlainText()
        words = len([w for w in text.split() if any(ch.isalnum() for ch in w)])
        self.lbl_counts.setText(f"{words} words, {len(text)} characters")
        self._on_page_changed(self.editor.current_page(),
                              self.editor.page_count())

    def _on_zoom_changed(self, percent):
        self.lbl_zoom.setText(f"{percent}%")
        self.zoom_slider.blockSignals(True)
        self.zoom_slider.setValue(percent)
        self.zoom_slider.blockSignals(False)
        self.ruler.update()
        settings.put("writer/zoom", percent)

    def _update_title(self, *_):
        name = os.path.basename(self.path) if self.path else "Untitled Document"
        dirty = "*" if self.editor.document().isModified() else ""
        self.setWindowTitle(f"{dirty}{name} — Papyra Writer")

    # ------------------------------------------------------------------
    def maybe_save(self) -> bool:
        if not self.editor.document().isModified():
            return True
        name = os.path.basename(self.path) if self.path else "this document"
        res = QMessageBox.question(
            self, "Save changes?",
            f"Save changes to {name} before closing?",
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


def _cell_format(color: QColor):
    from PySide6.QtGui import QTextTableCellFormat
    fmt = QTextTableCellFormat()
    fmt.setBackground(color)
    fmt.setPadding(4)
    return fmt


def _blocks(doc: QTextDocument):
    block = doc.begin()
    while block.isValid():
        yield block
        block = block.next()
