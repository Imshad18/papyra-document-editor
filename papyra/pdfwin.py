"""The PDF reader window.

Built on Qt's own PDF engine (QtPdf/QtPdfWidgets), so no external viewer or
converter is needed.  The module imports the backend defensively: PySide6 is
occasionally installed without the PDF add-on, and in that case Papyra keeps
working and simply says so instead of failing to start.
"""
from __future__ import annotations

import html
import os
import shutil

from PySide6.QtCore import (QDateTime, QMargins, QModelIndex, QPointF, QRectF,
                            QSize, Qt, QTimer, QUrl, Signal)
from PySide6.QtGui import (QAction, QActionGroup, QColor, QDesktopServices,
                           QGuiApplication, QIcon, QImage, QKeySequence,
                           QPainter, QPalette, QPixmap)
from PySide6.QtPrintSupport import (QAbstractPrintDialog, QPrintDialog,
                                    QPrinter, QPrintPreviewDialog)
from PySide6.QtWidgets import (QApplication, QComboBox, QDockWidget,
                               QFileDialog, QInputDialog, QLabel, QLineEdit,
                               QListWidget, QListWidgetItem, QMainWindow,
                               QMenu, QMessageBox, QSpinBox, QTabWidget,
                               QToolBar, QTreeView, QVBoxLayout, QWidget)

from . import icons, settings

try:  # QtPdf ships with PySide6-Addons; treat it as optional
    from PySide6.QtPdf import (QPdfBookmarkModel, QPdfDocument,
                               QPdfDocumentRenderOptions, QPdfSearchModel)
    from PySide6.QtPdfWidgets import QPdfView
    PDF_AVAILABLE = True
    PDF_IMPORT_ERROR = ""
except ImportError as _exc:  # pragma: no cover - depends on the install
    PDF_AVAILABLE = False
    PDF_IMPORT_ERROR = str(_exc)
    QPdfView = object  # so the subclass below can still be defined

PDF_FILTER = "PDF Document (*.pdf);;All Files (*)"

ZOOM_STEPS = [25, 33, 50, 67, 75, 100, 125, 150, 175, 200, 300, 400, 600, 800]

# Printers report 1200 dpi in HighResolution mode; rasterising a page at that
# density would mean a ~550 MB image per A4 page, so pages are rendered at this
# density and the painter scales them up to the real page rectangle instead.
PRINT_RENDER_DPI = 300

FIT_WIDTH = "Fit Width"
FIT_PAGE = "Fit Page"

MISSING_BACKEND_MESSAGE = (
    "Papyra's PDF reader needs the Qt PDF module, which is part of the "
    "PySide6 add-ons package.\n\nInstall it with:\n\n"
    "    pip install --upgrade PySide6\n\n"
    "(or  pip install PySide6-Addons  if you installed PySide6-Essentials "
    "on its own)."
)


def _row_count(model) -> int:
    """QPdfSearchModel/QPdfBookmarkModel want the parent index explicitly."""
    return model.rowCount(QModelIndex())


def _enum_value(role):
    """Qt roles come through as enums in PySide6 but model.data() wants int."""
    return role.value if hasattr(role, "value") else int(role)


def _no_error():
    """The "everything is fine" member of QPdfDocument.Error.

    PySide6 enums do not compare equal to plain ints, so the member itself
    has to be handed back rather than a 0.
    """
    E = QPdfDocument.Error
    for name in ("None_", "NoError", "None"):
        member = getattr(E, name, None)
        if member is not None:
            return member
    return 0


class PdfView(QPdfView):
    """QPdfView with ctrl+wheel zoom and a zoom-percentage signal."""

    zoomPercentChanged = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setPageMode(QPdfView.PageMode.MultiPage)
        self.setZoomMode(QPdfView.ZoomMode.FitToWidth)
        self.setDocumentMargins(QMargins(12, 12, 12, 12))
        self.setPageSpacing(10)
        self.zoomFactorChanged.connect(
            lambda f: self.zoomPercentChanged.emit(int(round(f * 100))))

    def wheelEvent(self, event):
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            step = 1.1 if event.angleDelta().y() > 0 else 1 / 1.1
            self.set_zoom_percent(int(round(self.zoomFactor() * step * 100)))
            event.accept()
            return
        super().wheelEvent(event)

    def set_zoom_percent(self, percent: int):
        percent = max(10, min(1600, int(percent)))
        self.setZoomMode(QPdfView.ZoomMode.Custom)
        self.setZoomFactor(percent / 100.0)
        self.zoomPercentChanged.emit(percent)

    def zoom_percent(self) -> int:
        return int(round(self.zoomFactor() * 100))


class PdfWindow(QMainWindow):
    """A read-only PDF viewer: navigate, search, print and extract text."""

    closed = Signal(object)

    def __init__(self, app_ctx, path: str | None = None):
        super().__init__()
        self.ctx = app_ctx
        self.path = ""
        self._thumb_done: set[int] = set()
        self._page_guard = False

        self.doc = QPdfDocument(self)
        self.view = PdfView(self)
        self.view.setDocument(self.doc)
        self.setCentralWidget(self.view)
        self.setWindowIcon(icons.app_icon())
        self.resize(1180, 860)

        self.search_model = QPdfSearchModel(self)
        self.search_model.setDocument(self.doc)
        if hasattr(self.view, "setSearchModel"):
            self.view.setSearchModel(self.search_model)
        self._search_index = -1

        self.bookmarks = QPdfBookmarkModel(self)
        self.bookmarks.setDocument(self.doc)

        self._build_actions()
        self._build_menus()
        self._build_toolbar()
        self._build_sidebar()
        self._build_status()
        self._apply_theme()

        self.nav = self.view.pageNavigator()
        self.nav.currentPageChanged.connect(self._on_page_changed)
        self.view.zoomPercentChanged.connect(self._on_zoom_changed)
        self.doc.statusChanged.connect(self._on_status_changed)

        self._thumb_timer = QTimer(self)
        self._thumb_timer.setSingleShot(True)
        self._thumb_timer.setInterval(80)
        self._thumb_timer.timeout.connect(self._render_visible_thumbs)

        self._search_timer = QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(300)
        self._search_timer.timeout.connect(self._run_search)

        self._restore_view_settings()
        self._update_title()
        if path:
            self.load(path)

    # ------------------------------------------------------------------
    # chrome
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
        self.a_new = self._act("&New Document", self.ctx.new_document, "Ctrl+N",
                               icons.doc_icon(letter="W"))
        self.a_new_sheet = self._act("New &Workbook", self.ctx.new_workbook,
                                     "Ctrl+Shift+N", icons.grid_icon())
        self.a_open = self._act("&Open…", self.open_file, "Ctrl+O",
                                icons.tool_icon("open"))
        self.a_open_pdf = self._act("Open &PDF…", self.open_pdf_file,
                                    icon=icons.pdf_icon())
        self.a_save_copy = self._act("Save a &Copy…", self.save_copy, "Ctrl+S",
                                     icons.tool_icon("save"))
        self.a_print = self._act("&Print…", self.print_doc, "Ctrl+P",
                                 icons.tool_icon("print"))
        self.a_preview = self._act("Print Pre&view…", self.print_preview)
        self.a_close = self._act("&Close Window", self.close, "Ctrl+W")

        self.a_first = self._act("&First Page", self.first_page, "Ctrl+Home")
        self.a_prev = self._act("&Previous Page", self.prev_page, "Ctrl+PgUp",
                                icons.arrow_icon("left"))
        self.a_next = self._act("&Next Page", self.next_page, "Ctrl+PgDown",
                                icons.arrow_icon("right"))
        self.a_last = self._act("&Last Page", self.last_page, "Ctrl+End")
        self.a_goto = self._act("&Go to Page…", self.goto_page_dialog, "Ctrl+G")
        self.a_back = self._act("Bac&k", lambda: self.nav.back(), "Alt+Left")
        self.a_forward = self._act("For&ward", lambda: self.nav.forward(), "Alt+Right")

        self.a_zoom_in = self._act("Zoom &In", self.zoom_in, "Ctrl++")
        self.a_zoom_out = self._act("Zoom &Out", self.zoom_out, "Ctrl+-")
        self.a_zoom_reset = self._act("&Actual Size", lambda: self.set_zoom(100), "Ctrl+0")
        self.a_fit_width = self._act("Fit &Width", self.fit_width, "Ctrl+1",
                                     checkable=True)
        self.a_fit_page = self._act("Fit &Page", self.fit_page, "Ctrl+2",
                                    checkable=True)
        fit_group = QActionGroup(self)
        fit_group.setExclusive(True)
        for a in (self.a_fit_width, self.a_fit_page):
            fit_group.addAction(a)

        self.a_continuous = self._act("&Continuous Scrolling",
                                      self.toggle_continuous, checkable=True)
        self.a_continuous.setChecked(True)
        self.a_sidebar = self._act("Show &Sidebar", self.toggle_sidebar, "F9",
                                   checkable=True)
        self.a_sidebar.setChecked(True)
        self.a_find = self._act("&Find…", self.show_find, "Ctrl+F",
                                icons.tool_icon("find"))
        self.a_find_next = self._act("Find &Next", lambda: self.step_result(1), "F3")
        self.a_find_prev = self._act("Find Pre&vious", lambda: self.step_result(-1),
                                     "Shift+F3")
        self.a_fullscreen = self._act("&Full Screen", self.toggle_fullscreen, "F11",
                                      checkable=True)
        self.a_dark = self._act("&Dark Mode", self.toggle_dark, checkable=True)
        self.a_dark.setChecked(settings.get("ui/dark", False))

        self.a_copy_page = self._act("&Copy Text on This Page", self.copy_page_text,
                                     "Ctrl+C")
        self.a_to_writer = self._act("Open &Text in Writer", self.text_to_writer,
                                     icon=icons.doc_icon(letter="W"))
        self.a_save_text = self._act("Save Text &As…", self.save_text)
        self.a_page_image = self._act("Save Page as &Image…", self.save_page_image)
        self.a_props = self._act("Document &Properties…", self.show_properties)
        self.a_folder = self._act("Open Containing &Folder", self.open_folder)
        self.a_external = self._act("Open in &System Viewer", self.open_external)
        self.a_assoc = self._act("File &Associations…", self.ctx.file_associations)
        self.a_about = self._act("&About Papyra", self.ctx.about)

    def _build_menus(self):
        mb = self.menuBar()
        m = mb.addMenu("&File")
        for a in (self.a_new, self.a_new_sheet, self.a_open, self.a_open_pdf):
            m.addAction(a)
        self.recent_menu = m.addMenu("Open &Recent")
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        m.addSeparator()
        for a in (self.a_save_copy, self.a_save_text, self.a_page_image, None,
                  self.a_preview, self.a_print, None, self.a_props, None,
                  self.a_close):
            m.addSeparator() if a is None else m.addAction(a)
        m.addAction(self._act("E&xit", self.ctx.quit, "Ctrl+Q"))

        m = mb.addMenu("&Edit")
        for a in (self.a_copy_page, self.a_to_writer, None, self.a_find,
                  self.a_find_next, self.a_find_prev):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&View")
        for a in (self.a_zoom_in, self.a_zoom_out, self.a_zoom_reset, None,
                  self.a_fit_width, self.a_fit_page, None, self.a_continuous,
                  self.a_sidebar, None, self.a_dark, self.a_fullscreen):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Go")
        for a in (self.a_first, self.a_prev, self.a_next, self.a_last, None,
                  self.a_goto, None, self.a_back, self.a_forward):
            m.addSeparator() if a is None else m.addAction(a)

        m = mb.addMenu("&Tools")
        m.addAction(self.a_external)
        m.addAction(self.a_folder)
        m.addAction(self.a_assoc)

        m = mb.addMenu("&Help")
        from .dialogs import ShortcutsDialog
        m.addAction(self._act("&Keyboard Shortcuts",
                              lambda: ShortcutsDialog(self).exec()))
        m.addAction(self.a_about)

        self.view.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.view.customContextMenuRequested.connect(self._context_menu)

    def _context_menu(self, pos):
        menu = QMenu(self)
        for a in (self.a_copy_page, self.a_to_writer, None, self.a_prev,
                  self.a_next, self.a_goto, None, self.a_fit_width,
                  self.a_fit_page, None, self.a_print, self.a_props):
            menu.addSeparator() if a is None else menu.addAction(a)
        menu.exec(self.view.mapToGlobal(pos))

    def _build_toolbar(self):
        tb = QToolBar("PDF")
        tb.setObjectName("pdf")
        tb.setIconSize(QSize(20, 20))
        for a in (self.a_open, self.a_save_copy, self.a_print, None,
                  self.a_prev):
            tb.addSeparator() if a is None else tb.addAction(a)

        self.page_box = QSpinBox()
        self.page_box.setRange(1, 1)
        self.page_box.setFixedWidth(64)
        self.page_box.setToolTip("Current page")
        self.page_box.valueChanged.connect(self._page_box_changed)
        tb.addWidget(self.page_box)

        self.lbl_pages = QLabel(" of 0 ")
        tb.addWidget(self.lbl_pages)
        tb.addAction(self.a_next)
        tb.addSeparator()
        tb.addAction(self.a_zoom_out)

        self.zoom_box = QComboBox()
        self.zoom_box.setEditable(True)
        self.zoom_box.setFixedWidth(104)
        self.zoom_box.addItems([FIT_WIDTH, FIT_PAGE] +
                               [f"{z}%" for z in ZOOM_STEPS])
        self.zoom_box.setCurrentText(FIT_WIDTH)
        self.zoom_box.activated.connect(self._zoom_box_activated)
        self.zoom_box.lineEdit().returnPressed.connect(
            lambda: self._zoom_box_activated(-1))
        tb.addWidget(self.zoom_box)

        tb.addAction(self.a_zoom_in)
        tb.addAction(self.a_fit_width)
        tb.addAction(self.a_fit_page)
        tb.addSeparator()
        tb.addAction(self.a_sidebar)
        tb.addAction(self.a_find)
        tb.addSeparator()
        tb.addAction(self.a_to_writer)
        self.addToolBar(tb)

    def _build_sidebar(self):
        self.dock = QDockWidget("Navigation", self)
        self.dock.setObjectName("pdfSidebar")
        self.dock.setAllowedAreas(Qt.DockWidgetArea.LeftDockWidgetArea |
                                  Qt.DockWidgetArea.RightDockWidgetArea)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)

        # -- thumbnails ---------------------------------------------------
        self.thumbs = QListWidget()
        self.thumbs.setViewMode(QListWidget.ViewMode.IconMode)
        self.thumbs.setIconSize(QSize(120, 160))
        self.thumbs.setGridSize(QSize(146, 196))
        self.thumbs.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.thumbs.setMovement(QListWidget.Movement.Static)
        self.thumbs.setSpacing(4)
        self.thumbs.setUniformItemSizes(True)
        self.thumbs.currentRowChanged.connect(self._thumb_selected)
        self.thumbs.verticalScrollBar().valueChanged.connect(
            lambda *_: self._thumb_timer.start())
        self.tabs.addTab(self.thumbs, "Pages")

        # -- outline ------------------------------------------------------
        self.outline = QTreeView()
        self.outline.setModel(self.bookmarks)
        self.outline.setHeaderHidden(True)
        self.outline.setEditTriggers(QTreeView.EditTrigger.NoEditTriggers)
        self.outline.activated.connect(self._bookmark_activated)
        self.outline.clicked.connect(self._bookmark_activated)
        self.tabs.addTab(self.outline, "Outline")

        # -- search -------------------------------------------------------
        panel = QWidget()
        lay = QVBoxLayout(panel)
        lay.setContentsMargins(6, 6, 6, 6)
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("Search the document…")
        self.search_edit.setClearButtonEnabled(True)
        self.search_edit.textChanged.connect(lambda *_: self._search_timer.start())
        self.search_edit.returnPressed.connect(lambda: self.step_result(1))
        self.lbl_results = QLabel("Type to search.")
        self.lbl_results.setStyleSheet("color:#666")
        self.results = QListWidget()
        self.results.setAlternatingRowColors(True)
        self.results.currentRowChanged.connect(self._result_selected)
        lay.addWidget(self.search_edit)
        lay.addWidget(self.lbl_results)
        lay.addWidget(self.results, 1)
        self.tabs.addTab(panel, "Search")

        self.dock.setWidget(self.tabs)
        self.addDockWidget(Qt.DockWidgetArea.LeftDockWidgetArea, self.dock)
        self.dock.setMinimumWidth(190)
        self.dock.visibilityChanged.connect(
            lambda vis: self.a_sidebar.setChecked(vis))

        self._results_timer = QTimer(self)
        self._results_timer.setSingleShot(True)
        self._results_timer.setInterval(60)
        self._results_timer.timeout.connect(self._refresh_results)
        for sig in (self.search_model.rowsInserted, self.search_model.modelReset,
                    self.search_model.layoutChanged):
            sig.connect(lambda *_: self._results_timer.start())

    def _build_status(self):
        sb = self.statusBar()
        self.lbl_file = QLabel("No document")
        self.lbl_info = QLabel("")
        sb.addWidget(self.lbl_file)
        sb.addWidget(self.lbl_info, 1)
        self.lbl_zoom = QLabel("—")
        sb.addPermanentWidget(self.lbl_zoom)

    def _apply_theme(self):
        dark = settings.get("ui/dark", False)
        backdrop = QColor("#1b1b1b" if dark else "#767b83")
        viewport = self.view.viewport()
        pal = viewport.palette()
        for role in (QPalette.ColorRole.Base, QPalette.ColorRole.Window):
            pal.setColor(role, backdrop)
        viewport.setPalette(pal)
        viewport.setAutoFillBackground(True)
        self.view.setStyleSheet("QPdfView{background:%s}" % backdrop.name())
        self.a_dark.setChecked(dark)

    def _restore_view_settings(self):
        continuous = settings.get("pdf/continuous", True)
        self.a_continuous.setChecked(continuous)
        self.view.setPageMode(QPdfView.PageMode.MultiPage if continuous
                              else QPdfView.PageMode.SinglePage)
        mode = settings.get("pdf/zoomMode", FIT_WIDTH)
        if mode == FIT_PAGE:
            self.fit_page()
        elif mode == FIT_WIDTH:
            self.fit_width()
        else:
            try:
                self.set_zoom(int(mode))
            except (TypeError, ValueError):
                self.fit_width()
        visible = settings.get("pdf/sidebar", True)
        self.dock.setVisible(visible)
        self.a_sidebar.setChecked(visible)

    # ------------------------------------------------------------------
    # loading
    # ------------------------------------------------------------------
    def load(self, path: str) -> bool:
        path = os.path.abspath(path)
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            err = self.doc.load(path)
        finally:
            QGuiApplication.restoreOverrideCursor()

        attempts = 0
        while err == QPdfDocument.Error.IncorrectPassword and attempts < 3:
            pw, ok = QInputDialog.getText(
                self, "Password required",
                f"“{os.path.basename(path)}” is protected.\nEnter the password:",
                QLineEdit.EchoMode.Password)
            if not ok:
                return False
            self.doc.setPassword(pw)
            err = self.doc.load(path)
            attempts += 1

        if err != _no_error():
            QMessageBox.critical(
                self, "Cannot open PDF",
                f"{os.path.basename(path)}\n\n{self._error_text(err)}")
            return False

        self.path = path
        settings.push_recent(path)
        settings.put("lastDir", os.path.dirname(path))
        self._after_load()
        return True

    def _error_text(self, err) -> str:
        E = QPdfDocument.Error
        table = {
            getattr(E, "FileNotFound", None): "The file could not be found.",
            getattr(E, "InvalidFileFormat", None):
                "This is not a valid PDF file, or it is damaged.",
            getattr(E, "IncorrectPassword", None): "The password was not accepted.",
            getattr(E, "UnsupportedSecurityScheme", None):
                "The file uses a security scheme Papyra cannot open.",
            getattr(E, "DataNotYetAvailable", None): "The file is still loading.",
        }
        return table.get(err, "The file could not be opened.")

    def _after_load(self):
        pages = self.doc.pageCount()
        self._page_guard = True
        self.page_box.setRange(1, max(1, pages))
        self.page_box.setValue(1)
        self._page_guard = False
        self.lbl_pages.setText(f" of {pages} ")
        try:
            size_mb = os.path.getsize(self.path) / (1024 * 1024)
            self.lbl_file.setText(f"{os.path.basename(self.path)}   "
                                  f"{pages} page{'s' if pages != 1 else ''}   "
                                  f"{size_mb:.2f} MB")
        except OSError:
            self.lbl_file.setText(os.path.basename(self.path))
        self.lbl_info.setText(self._title_meta())
        self._build_thumb_items()
        self.outline.expandToDepth(1)
        if _row_count(self.bookmarks) == 0:
            self.tabs.setTabEnabled(1, False)
            if self.tabs.currentIndex() == 1:
                self.tabs.setCurrentIndex(0)
        else:
            self.tabs.setTabEnabled(1, True)
        self._update_title()
        self._on_zoom_changed(self.view.zoom_percent())

    def _title_meta(self) -> str:
        try:
            meta = self.doc.metaData
            title = meta(QPdfDocument.MetaDataField.Title) or ""
            author = meta(QPdfDocument.MetaDataField.Author) or ""
        except Exception:
            return ""
        bits = [b for b in (str(title).strip(), str(author).strip()) if b]
        return "   —   ".join(bits)

    def _on_status_changed(self, status):
        if status == QPdfDocument.Status.Ready and self.path:
            self._thumb_timer.start()

    def open_file(self):
        self.ctx.open_dialog(self)

    def open_pdf_file(self):
        self.ctx.open_pdf_dialog(self)

    def _start_dir(self):
        return os.path.dirname(self.path) if self.path else \
            settings.get("lastDir", os.path.expanduser("~"))

    def _fill_recent(self):
        self.recent_menu.clear()
        files = settings.recent_files()
        if not files:
            self.recent_menu.addAction("(nothing yet)").setEnabled(False)
            return
        for f in files:
            act = self.recent_menu.addAction(os.path.basename(f))
            act.setToolTip(f)
            act.triggered.connect(lambda _=False, p=f: self.ctx.open_path(p))
        self.recent_menu.addSeparator()
        self.recent_menu.addAction("Clear list").triggered.connect(
            settings.clear_recent)

    # ------------------------------------------------------------------
    # navigation
    # ------------------------------------------------------------------
    def current_page(self) -> int:
        return self.nav.currentPage()

    def jump_to(self, page: int, location: QPointF | None = None):
        page = max(0, min(self.doc.pageCount() - 1, int(page)))
        self.nav.jump(page, location or QPointF(), self.nav.currentZoom())

    def first_page(self):
        self.jump_to(0)

    def last_page(self):
        self.jump_to(self.doc.pageCount() - 1)

    def next_page(self):
        self.jump_to(self.current_page() + 1)

    def prev_page(self):
        self.jump_to(self.current_page() - 1)

    def goto_page_dialog(self):
        if self.doc.pageCount() < 1:
            return
        page, ok = QInputDialog.getInt(
            self, "Go to Page", f"Page (1–{self.doc.pageCount()}):",
            self.current_page() + 1, 1, self.doc.pageCount())
        if ok:
            self.jump_to(page - 1)

    def _page_box_changed(self, value: int):
        if self._page_guard:
            return
        if value - 1 != self.current_page():
            self.jump_to(value - 1)

    def _on_page_changed(self, page: int):
        self._page_guard = True
        self.page_box.setValue(page + 1)
        if 0 <= page < self.thumbs.count() and self.thumbs.currentRow() != page:
            self.thumbs.setCurrentRow(page)
            self.thumbs.scrollToItem(self.thumbs.item(page))
        self._page_guard = False
        self.a_prev.setEnabled(page > 0)
        self.a_next.setEnabled(page < self.doc.pageCount() - 1)
        self._thumb_timer.start()

    # ------------------------------------------------------------------
    # zoom / layout
    # ------------------------------------------------------------------
    def set_zoom(self, percent: int):
        self.view.set_zoom_percent(percent)
        self.a_fit_width.setChecked(False)
        self.a_fit_page.setChecked(False)
        settings.put("pdf/zoomMode", str(int(percent)))

    def zoom_in(self):
        cur = self.view.zoom_percent()
        nxt = next((z for z in ZOOM_STEPS if z > cur), min(1600, int(cur * 1.25)))
        self.set_zoom(nxt)

    def zoom_out(self):
        cur = self.view.zoom_percent()
        nxt = next((z for z in reversed(ZOOM_STEPS) if z < cur),
                   max(10, int(cur / 1.25)))
        self.set_zoom(nxt)

    def fit_width(self):
        self.view.setZoomMode(QPdfView.ZoomMode.FitToWidth)
        self.a_fit_width.setChecked(True)
        self.zoom_box.setCurrentText(FIT_WIDTH)
        settings.put("pdf/zoomMode", FIT_WIDTH)

    def fit_page(self):
        self.view.setZoomMode(QPdfView.ZoomMode.FitInView)
        self.a_fit_page.setChecked(True)
        self.zoom_box.setCurrentText(FIT_PAGE)
        settings.put("pdf/zoomMode", FIT_PAGE)

    def _zoom_box_activated(self, _index):
        text = self.zoom_box.currentText().strip()
        if text == FIT_WIDTH:
            self.fit_width()
            return
        if text == FIT_PAGE:
            self.fit_page()
            return
        digits = "".join(c for c in text if c.isdigit())
        if digits:
            self.set_zoom(int(digits))

    def _on_zoom_changed(self, percent: int):
        self.lbl_zoom.setText(f"{percent}%")
        if self.view.zoomMode() == QPdfView.ZoomMode.Custom:
            self.zoom_box.setCurrentText(f"{percent}%")

    def toggle_continuous(self, on: bool):
        self.view.setPageMode(QPdfView.PageMode.MultiPage if on
                              else QPdfView.PageMode.SinglePage)
        settings.put("pdf/continuous", bool(on))

    def toggle_sidebar(self, on: bool):
        self.dock.setVisible(on)
        settings.put("pdf/sidebar", bool(on))

    def toggle_fullscreen(self, on: bool):
        self.showFullScreen() if on else self.showNormal()

    def toggle_dark(self, on: bool):
        settings.put("ui/dark", bool(on))
        self._apply_theme()

    # ------------------------------------------------------------------
    # thumbnails
    # ------------------------------------------------------------------
    def _build_thumb_items(self):
        self.thumbs.clear()
        self._thumb_done.clear()
        placeholder = QPixmap(120, 160)
        placeholder.fill(Qt.GlobalColor.white)
        blank = QIcon(placeholder)
        for i in range(self.doc.pageCount()):
            item = QListWidgetItem(str(i + 1))
            item.setIcon(blank)
            item.setTextAlignment(Qt.AlignmentFlag.AlignHCenter)
            self.thumbs.addItem(item)
        self._thumb_timer.start()

    def _render_visible_thumbs(self):
        """Render only the thumbnails currently on screen, a few per tick."""
        if not self.thumbs.count() or self.doc.pageCount() < 1:
            return
        rect = self.thumbs.viewport().rect()
        first = self.thumbs.indexAt(rect.topLeft()).row()
        last = self.thumbs.indexAt(rect.bottomLeft()).row()
        if first < 0:
            first = 0
        if last < 0:
            last = min(self.thumbs.count() - 1, first + 12)
        rendered = 0
        for row in range(max(0, first - 2), min(self.thumbs.count(), last + 3)):
            if row in self._thumb_done:
                continue
            img = self._render_page(row, 120)
            if not img.isNull():
                self.thumbs.item(row).setIcon(QIcon(QPixmap.fromImage(img)))
            self._thumb_done.add(row)
            rendered += 1
            if rendered >= 6:
                self._thumb_timer.start()
                return

    def _render_page(self, page: int, width: int) -> QImage:
        size = self.doc.pagePointSize(page)
        if size.width() <= 0 or size.height() <= 0:
            return QImage()
        height = max(1, int(round(width * size.height() / size.width())))
        try:
            return self.doc.render(page, QSize(width, height),
                                   QPdfDocumentRenderOptions())
        except Exception:
            return QImage()

    def _thumb_selected(self, row: int):
        if self._page_guard or row < 0:
            return
        if row != self.current_page():
            self.jump_to(row)

    def _bookmark_activated(self, index):
        if not index.isValid():
            return
        page = index.data(_enum_value(QPdfBookmarkModel.Role.Page))
        location = index.data(_enum_value(QPdfBookmarkModel.Role.Location))
        if page is None:
            return
        self.jump_to(int(page), location if isinstance(location, QPointF) else None)

    # ------------------------------------------------------------------
    # search
    # ------------------------------------------------------------------
    def show_find(self):
        self.dock.setVisible(True)
        self.a_sidebar.setChecked(True)
        self.tabs.setCurrentIndex(2)
        self.search_edit.setFocus()
        self.search_edit.selectAll()

    def _run_search(self):
        text = self.search_edit.text()
        self._search_index = -1
        self.search_model.setSearchString(text)
        if not text:
            self.results.clear()
            self.lbl_results.setText("Type to search.")

    def _refresh_results(self, *_):
        rows = _row_count(self.search_model)
        self.results.blockSignals(True)
        self.results.clear()
        for i in range(rows):
            idx = self.search_model.index(i, 0)
            page = idx.data(_enum_value(QPdfSearchModel.Role.Page))
            before = idx.data(_enum_value(QPdfSearchModel.Role.ContextBefore)) or ""
            after = idx.data(_enum_value(QPdfSearchModel.Role.ContextAfter)) or ""
            snippet = f"{before}{self.search_edit.text()}{after}".strip()
            item = QListWidgetItem(f"p.{int(page) + 1}   {snippet}")
            item.setData(Qt.ItemDataRole.UserRole, i)
            self.results.addItem(item)
        self.results.blockSignals(False)
        if not self.search_edit.text():
            self.lbl_results.setText("Type to search.")
        else:
            self.lbl_results.setText(
                f"{rows} match{'es' if rows != 1 else ''}" if rows
                else "No matches.")

    def _result_selected(self, row: int):
        if row >= 0:
            self._show_result(row)

    def step_result(self, delta: int):
        rows = _row_count(self.search_model)
        if rows == 0:
            return
        if self._search_index < 0:
            self._search_index = 0 if delta > 0 else rows - 1
        else:
            self._search_index = (self._search_index + delta) % rows
        self.results.blockSignals(True)
        self.results.setCurrentRow(self._search_index)
        self.results.blockSignals(False)
        self._show_result(self._search_index)

    def _show_result(self, row: int):
        self._search_index = row
        if hasattr(self.view, "setCurrentSearchResultIndex"):
            self.view.setCurrentSearchResultIndex(row)
            return
        idx = self.search_model.index(row, 0)
        page = idx.data(_enum_value(QPdfSearchModel.Role.Page))
        if page is not None:
            self.jump_to(int(page))

    # ------------------------------------------------------------------
    # text extraction
    # ------------------------------------------------------------------
    def page_text(self, page: int) -> str:
        try:
            sel = self.doc.getAllText(page)
        except Exception:
            return ""
        return sel.text() if sel is not None else ""

    def all_text(self) -> str:
        parts = []
        for i in range(self.doc.pageCount()):
            parts.append(self.page_text(i))
        return "\n\n".join(parts)

    def copy_page_text(self):
        text = self.page_text(self.current_page())
        if not text.strip():
            self.statusBar().showMessage(
                "No selectable text on this page - it is probably a scan.", 5000)
            return
        QApplication.clipboard().setText(text)
        self.statusBar().showMessage(
            f"Copied the text of page {self.current_page() + 1}.", 4000)

    def text_to_writer(self):
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            text = self.all_text()
        finally:
            QGuiApplication.restoreOverrideCursor()
        if not text.strip():
            QMessageBox.information(
                self, "No text found",
                "This PDF has no extractable text layer — it is most likely a "
                "scanned document, which would need OCR.")
            return
        win = self.ctx.new_document()
        win.editor.setPlainText(text)
        win.editor.document().setModified(True)
        base = os.path.splitext(os.path.basename(self.path or "Document"))[0]
        win.setWindowTitle(f"*{base}.docx — Papyra Writer")

    def save_text(self):
        default = os.path.splitext(self.path or "Document")[0] + ".txt"
        path, _ = QFileDialog.getSaveFileName(self, "Save Text As", default,
                                              "Plain Text (*.txt);;All Files (*)")
        if not path:
            return
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(self.all_text())
            self.statusBar().showMessage(f"Text saved to {path}", 4000)
        except OSError as exc:
            QMessageBox.critical(self, "Cannot save", str(exc))
        finally:
            QGuiApplication.restoreOverrideCursor()

    # ------------------------------------------------------------------
    # export / print
    # ------------------------------------------------------------------
    def save_copy(self):
        if not self.path:
            return
        default = os.path.join(self._start_dir(),
                               "Copy of " + os.path.basename(self.path))
        path, _ = QFileDialog.getSaveFileName(self, "Save a Copy", default,
                                              PDF_FILTER)
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        try:
            shutil.copy2(self.path, path)
            self.statusBar().showMessage(f"Copy saved to {path}", 4000)
        except OSError as exc:
            QMessageBox.critical(self, "Cannot save copy", str(exc))

    def save_page_image(self):
        page = self.current_page()
        default = os.path.join(
            self._start_dir(),
            f"{os.path.splitext(os.path.basename(self.path or 'page'))[0]}"
            f"-p{page + 1}.png")
        path, _ = QFileDialog.getSaveFileName(
            self, "Save Page as Image", default,
            "PNG Image (*.png);;JPEG Image (*.jpg)")
        if not path:
            return
        img = self._render_page(page, 1654)      # ~200 dpi on A4
        if img.isNull() or not img.save(path):
            QMessageBox.critical(self, "Cannot save image",
                                 "The page could not be rendered.")
            return
        self.statusBar().showMessage(f"Page {page + 1} saved to {path}", 4000)

    def print_doc(self):
        if self.doc.pageCount() < 1:
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        printer.setFromTo(1, self.doc.pageCount())
        dlg = QPrintDialog(printer, self)
        dlg.setWindowTitle("Print PDF")
        dlg.setOption(QAbstractPrintDialog.PrintDialogOption.PrintPageRange, True)
        if dlg.exec() == QPrintDialog.DialogCode.Accepted:
            self._paint_to_printer(printer)

    def print_preview(self):
        if self.doc.pageCount() < 1:
            return
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        dlg = QPrintPreviewDialog(printer, self)
        dlg.resize(950, 780)
        dlg.paintRequested.connect(self._paint_to_printer)
        dlg.exec()

    def _paint_to_printer(self, printer: QPrinter):
        first = max(1, printer.fromPage() or 1)
        last = printer.toPage() or self.doc.pageCount()
        last = min(last, self.doc.pageCount())

        painter = QPainter()
        if not painter.begin(printer):
            QMessageBox.warning(self, "Cannot print",
                                "The printer could not be opened.")
            return
        QGuiApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            target = printer.pageRect(QPrinter.Unit.DevicePixel)
            dpi = min(printer.resolution() or PRINT_RENDER_DPI, PRINT_RENDER_DPI)
            for n, page in enumerate(range(first - 1, last)):
                if n:
                    printer.newPage()
                size = self.doc.pagePointSize(page)   # points, 1/72 inch
                if size.width() <= 0 or size.height() <= 0:
                    continue
                # rasterise at a sane density...
                raster = QSize(max(1, int(size.width() / 72 * dpi)),
                               max(1, int(size.height() / 72 * dpi)))
                img = self.doc.render(page, raster, QPdfDocumentRenderOptions())
                if img.isNull():
                    continue
                # ...then let the painter scale it onto the real page rect
                scale = min(target.width() / size.width(),
                            target.height() / size.height())
                w = size.width() * scale
                h = size.height() * scale
                painter.drawImage(
                    QRectF(target.x() + (target.width() - w) / 2,
                           target.y() + (target.height() - h) / 2, w, h),
                    img)
        finally:
            painter.end()
            QGuiApplication.restoreOverrideCursor()

    # ------------------------------------------------------------------
    # misc
    # ------------------------------------------------------------------
    def show_properties(self):
        if not self.path:
            return
        F = QPdfDocument.MetaDataField
        fields = [("Title", F.Title), ("Author", F.Author),
                  ("Subject", F.Subject), ("Keywords", F.Keywords),
                  ("Creator", F.Creator), ("Producer", F.Producer),
                  ("Creation date", F.CreationDate),
                  ("Modification date", F.ModificationDate)]
        rows = ["<tr><td><b>File</b></td><td>%s</td></tr>"
                % html.escape(os.path.basename(self.path)),
                "<tr><td><b>Location</b></td><td>%s</td></tr>"
                % html.escape(os.path.dirname(self.path)),
                f"<tr><td><b>Pages</b></td><td>{self.doc.pageCount()}</td></tr>"]
        try:
            size_kb = os.path.getsize(self.path) / 1024
            rows.append(f"<tr><td><b>Size</b></td><td>{size_kb:,.0f} KB</td></tr>")
        except OSError:
            pass
        for label, field in fields:
            try:
                value = self.doc.metaData(field)
            except Exception:
                continue
            if isinstance(value, QDateTime):
                value = value.toString("d MMMM yyyy, HH:mm") if value.isValid() else ""
            else:
                value = str(value).strip() if value else ""
            if value:
                rows.append(f"<tr><td><b>{label}</b></td>"
                            f"<td>{html.escape(value)}</td></tr>")
        size = self.doc.pagePointSize(self.current_page())
        if size.width() > 0:
            rows.append("<tr><td><b>Page size</b></td><td>"
                        f"{size.width() / 72:.2f} × {size.height() / 72:.2f} in"
                        f"  ({size.width() / 72 * 25.4:.0f} × "
                        f"{size.height() / 72 * 25.4:.0f} mm)</td></tr>")
        QMessageBox.information(
            self, "Document Properties",
            "<table cellspacing='6'>" + "".join(rows) + "</table>")

    def open_folder(self):
        if self.path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(self.path)))

    def open_external(self):
        if self.path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.path))

    def _update_title(self):
        name = os.path.basename(self.path) if self.path else "No document"
        self.setWindowTitle(f"{name} — Papyra PDF Reader")

    def closeEvent(self, event):
        self.closed.emit(self)
        event.accept()
