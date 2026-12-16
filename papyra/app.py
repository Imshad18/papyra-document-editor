"""Application shell: window registry, file dispatch and the start screen."""
from __future__ import annotations

import os
import sys

from PySide6.QtCore import QRect, QSize, Qt, QUrl
from PySide6.QtGui import (QColor, QDesktopServices, QFont,
                           QGuiApplication, QPalette)
from PySide6.QtWidgets import (QApplication, QCheckBox, QDialog,
                               QDialogButtonBox, QFileDialog, QFrame,
                               QHBoxLayout, QLabel, QListWidget,
                               QListWidgetItem, QMainWindow, QMessageBox,
                               QPushButton, QSizePolicy, QStyle,
                               QStyledItemDelegate, QVBoxLayout, QWidget)

from . import docxio, icons, settings, winassoc, xlsxio

APP_VERSION = "1.0.0"

SHEET_EXTS = {".xlsx", ".xlsm", ".xls", ".xltx", ".xlt", ".csv", ".tsv"}
DOC_EXTS = set(docxio.ALL_DOC_EXT) - SHEET_EXTS
PDF_EXTS = {".pdf"}

OPEN_FILTER = (
    "All Supported Files (*.pdf *.docx *.docm *.dotx *.doc *.dot *.rtf *.odt "
    "*.ott *.txt *.md *.log *.html *.htm *.xlsx *.xlsm *.xls *.csv *.tsv);;"
    "PDF Documents (*.pdf);;"
    "Documents (*.docx *.docm *.dotx *.doc *.dot *.rtf *.odt *.ott);;"
    "Spreadsheets (*.xlsx *.xlsm *.xls);;"
    "Text and CSV (*.txt *.md *.log *.csv *.tsv);;"
    "Web Pages (*.html *.htm);;"
    "All Files (*)"
)


class AppContext:
    """Owns every open window and routes file-open requests."""

    def __init__(self, qapp: QApplication):
        self.qapp = qapp
        self.windows: list[QMainWindow] = []
        self.start_screen: StartScreen | None = None
        self.quitting = False

    # -- window management ------------------------------------------------
    def register(self, win):
        self.windows.append(win)
        win.closed.connect(self._forget)
        win.show()
        win.raise_()
        win.activateWindow()
        if self.start_screen is not None:
            self.start_screen.close()
            self.start_screen = None
        return win

    def _forget(self, win):
        if win in self.windows:
            self.windows.remove(win)
        if not self.windows and not self.quitting:
            # closing the last document closes the app, the way Windows apps
            # normally behave - the start screen only appears at launch
            if self.start_screen is not None and self.start_screen.isVisible():
                return
            self.qapp.quit()

    def new_document(self, *_):
        from .wordwin import WordWindow
        return self.register(WordWindow(self))

    def new_workbook(self, *_):
        from .sheetwin import SheetWindow
        return self.register(SheetWindow(self))

    def open_pdf_dialog(self, parent=None, prefer=None):
        """Open-file dialog filtered to PDFs."""
        from . import pdfwin
        if not self._require_pdf_backend(parent):
            return None
        path, _ = QFileDialog.getOpenFileName(
            parent, "Open PDF", settings.get("lastDir", os.path.expanduser("~")),
            pdfwin.PDF_FILTER)
        if not path:
            return None
        settings.put("lastDir", os.path.dirname(path))
        return self.open_path(path, prefer=prefer)

    def _require_pdf_backend(self, parent=None) -> bool:
        from . import pdfwin
        if pdfwin.PDF_AVAILABLE:
            return True
        QMessageBox.warning(parent, "PDF reader unavailable",
                            pdfwin.MISSING_BACKEND_MESSAGE)
        return False

    def open_path(self, path: str, prefer=None):
        path = os.path.abspath(path)
        if not os.path.exists(path):
            QMessageBox.warning(None, "File not found", f"No such file:\n{path}")
            return None
        ext = os.path.splitext(path)[1].lower()

        for win in self.windows:
            current = getattr(win, "path", "") or getattr(getattr(win, "wb", None), "path", "")
            if current and os.path.normcase(current) == os.path.normcase(path):
                win.raise_()
                win.activateWindow()
                return win

        if ext in SHEET_EXTS:
            from .sheetwin import SheetWindow
            # reuse an empty untitled sheet window if the user opened from one
            if isinstance(prefer, SheetWindow) and not prefer.wb.path \
                    and not prefer.wb.modified:
                prefer.load(path)
                return prefer
            return self.register(SheetWindow(self, path))
        if ext in PDF_EXTS:
            from . import pdfwin
            if not self._require_pdf_backend():
                QDesktopServices.openUrl(QUrl.fromLocalFile(path))
                return None
            win = pdfwin.PdfWindow(self)
            if not win.load(path):
                win.deleteLater()
                return None
            return self.register(win)
        if ext in DOC_EXTS:
            from .wordwin import WordWindow
            if isinstance(prefer, WordWindow) and not prefer.path \
                    and not prefer.editor.document().isModified():
                prefer.load(path)
                return prefer
            return self.register(WordWindow(self, path))

        QMessageBox.warning(
            None, "Unsupported file",
            f"Papyra does not know how to open “{os.path.basename(path)}”.\n\n"
            "Documents: .docx .docm .dotx .doc .dot .rtf .odt .txt .md .html\n"
            "Spreadsheets: .xlsx .xlsm .xls .csv .tsv\n"
            "Also: .pdf")
        return None

    def open_dialog(self, parent=None):
        paths, _ = QFileDialog.getOpenFileNames(
            parent, "Open", settings.get("lastDir", os.path.expanduser("~")),
            OPEN_FILTER)
        for p in paths:
            settings.put("lastDir", os.path.dirname(p))
            self.open_path(p)

    # -- misc -------------------------------------------------------------
    def show_start_screen(self):
        if self.start_screen is None:
            self.start_screen = StartScreen(self)
        self.start_screen.refresh()
        self.start_screen.show()
        self.start_screen.raise_()
        self.start_screen.activateWindow()

    def about(self, *_):
        from .comio import converter_name
        conv = converter_name()
        conv_line = ("Legacy .doc/.xls conversion via: <b>%s</b>" % conv
                     if conv != "none" else
                     "Legacy .doc/.xls conversion: <b>not available</b> "
                     "(install LibreOffice for full support)")
        QMessageBox.about(
            None, "About Papyra",
            f"<h2>Papyra {APP_VERSION}</h2>"
            "<p>A document and spreadsheet editor for Windows.</p>"
            "<p><b>Writer</b> — .docx, .doc, .rtf, .odt, .txt, .md, .html, "
            "with a true page layout, ruler and live page count<br>"
            "<b>Sheets</b> — .xlsx, .xlsm, .xls, .csv, .tsv<br>"
            "<b>PDF Reader</b> — .pdf, with search, outline and thumbnails<br>"
            "Writer and Sheets export to PDF and print directly.</p>"
            f"<p>{conv_line}</p>"
            "<p>Word, OpenDocument, Rich Text and Word 97-2003 files are read "
            "and written by Papyra itself — no other office suite needed.</p>"
            "<p>Built by <b>Shadab</b></p>"
            "<p style='color:#666'>Free and open source under the MIT Licence.<br>"
            "Built with Python and Qt (PySide6, used under the LGPL).</p>")

    def file_associations(self, *_):
        dlg = AssociationDialog()
        dlg.exec()

    def quit(self, *_):
        self.quitting = True
        for win in list(self.windows):
            if not win.close():
                self.quitting = False
                return
        if self.start_screen is not None:
            self.start_screen.close()
        self.qapp.quit()


class RecentDelegate(QStyledItemDelegate):
    """Draws a recent file as its name with the folder underneath.

    The default list item crams the name and the whole path into one
    string, which is unreadable once paths get long.
    """

    PADDING = 10

    def sizeHint(self, option, index):
        return QSize(0, 46)

    def paint(self, painter, option, index):
        painter.save()
        palette = option.palette
        rect = option.rect
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)

        # a translucent wash, not the raw Highlight colour - that paints a
        # solid navy block over the row and buries the text
        if selected or hovered:
            wash = QColor(palette.color(QPalette.ColorRole.Highlight))
            wash.setAlpha(70 if selected else 34)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(wash)
            painter.drawRoundedRect(rect.adjusted(4, 2, -4, -2), 6, 6)

        icon = index.data(Qt.ItemDataRole.DecorationRole)
        left = rect.left() + self.PADDING
        if icon is not None:
            size = 22
            icon.paint(painter, left, rect.top() + (rect.height() - size) // 2,
                       size, size)
            left += size + 12

        name = index.data(Qt.ItemDataRole.DisplayRole) or ""
        folder = index.data(Qt.ItemDataRole.UserRole + 1) or ""
        text_colour = palette.color(QPalette.ColorRole.Text)
        dim = QColor(text_colour)
        dim.setAlpha(140)

        width = rect.right() - left - self.PADDING
        metrics = painter.fontMetrics()

        font = painter.font()
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(text_colour)
        painter.drawText(
            QRect(left, rect.top() + 5, width, metrics.height()),
            int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter),
            metrics.elidedText(name, Qt.TextElideMode.ElideMiddle, width))

        font.setBold(False)
        font.setPointSizeF(max(7.0, font.pointSizeF() - 1))
        painter.setFont(font)
        small = painter.fontMetrics()
        painter.setPen(dim)
        painter.drawText(
            QRect(left, rect.top() + 5 + metrics.height() - 2, width,
                  small.height()),
            int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter),
            small.elidedText(folder, Qt.TextElideMode.ElideMiddle, width))
        painter.restore()


class StartCard(QPushButton):
    """One of the big choices at the top of the start screen."""

    def __init__(self, title, subtitle, icon, parent=None):
        super().__init__(parent)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setMinimumHeight(96)
        self.setSizePolicy(QSizePolicy.Policy.Expanding,
                           QSizePolicy.Policy.Fixed)

        glyph = QLabel()
        glyph.setPixmap(icon.pixmap(36, 36))
        glyph.setFixedWidth(44)
        glyph.setAlignment(Qt.AlignmentFlag.AlignCenter)

        name = QLabel(title)
        font = name.font()
        font.setPointSizeF(font.pointSizeF() + 1.5)
        font.setBold(True)
        name.setFont(font)

        detail = QLabel(subtitle)
        detail.setWordWrap(False)
        colour = self.palette().color(QPalette.ColorRole.Text)
        colour.setAlpha(150)
        detail.setStyleSheet(f"color:rgba({colour.red()},{colour.green()},"
                             f"{colour.blue()},{colour.alpha()})")

        text = QVBoxLayout()
        text.setContentsMargins(0, 0, 0, 0)
        text.setSpacing(1)
        text.addWidget(name)
        text.addWidget(detail)

        row = QHBoxLayout(self)
        row.setContentsMargins(14, 12, 14, 12)
        row.setSpacing(10)
        row.addWidget(glyph)
        row.addLayout(text, 1)

        for child in (glyph, name, detail):
            child.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)


class StartScreen(QWidget):
    """Shown when the app starts with no file - new/open/recent."""

    def __init__(self, ctx: AppContext):
        super().__init__()
        self.ctx = ctx
        self.setWindowTitle("Papyra")
        self.setWindowIcon(icons.app_icon())
        self.setMinimumSize(820, 600)
        self.resize(940, 680)

        title = QLabel("Papyra")
        font = QFont("Segoe UI", 24)
        font.setWeight(QFont.Weight.DemiBold)
        title.setFont(font)

        subtitle = QLabel("Documents, spreadsheets and PDFs")
        faded = self.palette().color(QPalette.ColorRole.Text)
        faded.setAlpha(150)
        self._dim_css = (f"color:rgba({faded.red()},{faded.green()},"
                         f"{faded.blue()},{faded.alpha()})")
        subtitle.setStyleSheet(self._dim_css)

        cards = QHBoxLayout()
        cards.setSpacing(12)
        for text, detail, icon, slot in (
            ("New Document", "Word-style pages",
             icons.doc_icon(size=36, letter="W"), self.ctx.new_document),
            ("New Workbook", "Sheets and formulas",
             icons.grid_icon(size=36), self.ctx.new_workbook),
            ("Open PDF…", "Read and search",
             icons.pdf_icon(size=36), lambda: self.ctx.open_pdf_dialog(self)),
            ("Open File…", "Any supported file",
             icons.tool_icon("open", size=36),
             lambda: self.ctx.open_dialog(self)),
        ):
            card = StartCard(text, detail, icon, self)
            card.clicked.connect(lambda _=False, fn=slot: fn())
            cards.addWidget(card)

        heading = QLabel("Recent files")
        heading_font = heading.font()
        heading_font.setBold(True)
        heading.setFont(heading_font)

        self.recent = QListWidget()
        self.recent.setItemDelegate(RecentDelegate(self.recent))
        self.recent.setAlternatingRowColors(False)
        self.recent.setMouseTracking(True)
        self.recent.setUniformItemSizes(True)
        self.recent.setFrameShape(QListWidget.Shape.NoFrame)
        self.recent.setVerticalScrollMode(
            QListWidget.ScrollMode.ScrollPerPixel)
        self.recent.itemActivated.connect(self._open_recent)
        self.recent.itemClicked.connect(self._open_recent)

        assoc = QPushButton("Set up “Open with”…")
        assoc.clicked.connect(self.ctx.file_associations)
        about = QPushButton("About")
        about.clicked.connect(self.ctx.about)
        for button in (assoc, about):
            button.setCursor(Qt.CursorShape.PointingHandCursor)
            button.setMinimumHeight(30)

        bottom = QHBoxLayout()
        bottom.addWidget(assoc)
        bottom.addStretch(1)
        bottom.addWidget(about)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(30, 26, 30, 20)
        lay.setSpacing(0)
        lay.addWidget(title)
        lay.addWidget(subtitle)
        lay.addSpacing(20)
        lay.addLayout(cards)
        lay.addSpacing(22)
        lay.addWidget(heading)
        lay.addSpacing(6)
        lay.addWidget(self.recent, 1)
        lay.addSpacing(12)
        lay.addLayout(bottom)

        self._apply_style()
        self.refresh()

    def _apply_style(self):
        palette = self.palette()
        text = palette.color(QPalette.ColorRole.Text)
        base = palette.color(QPalette.ColorRole.Base)
        window = palette.color(QPalette.ColorRole.Window)
        dark = window.lightness() < 128

        card_bg = base.lighter(112) if dark else base
        hover = base.lighter(130) if dark else QColor("#f3f5fb")
        border = QColor(text)
        border.setAlpha(45 if dark else 35)

        self.setStyleSheet(f"""
            StartCard {{
                background: {card_bg.name()};
                border: 1px solid rgba({border.red()},{border.green()},
                                       {border.blue()},{border.alpha()});
                border-radius: 10px;
                text-align: left;
            }}
            StartCard:hover {{ background: {hover.name()}; }}
            StartCard:pressed {{ background: {base.darker(108).name()}; }}
            QListWidget {{ background: transparent; }}
        """)

    def refresh(self):
        self.recent.clear()
        files = settings.recent_files()
        if not files:
            item = QListWidgetItem("No recent files yet")
            item.setData(Qt.ItemDataRole.UserRole + 1,
                         "Documents you open will appear here")
            item.setFlags(Qt.ItemFlag.NoItemFlags)
            self.recent.addItem(item)
            return
        for path in files:
            item = QListWidgetItem(os.path.basename(path))
            item.setData(Qt.ItemDataRole.UserRole, path)
            item.setData(Qt.ItemDataRole.UserRole + 1, os.path.dirname(path))
            item.setToolTip(path)
            ext = os.path.splitext(path)[1].lower()
            if ext in PDF_EXTS:
                item.setIcon(icons.pdf_icon())
            elif ext in SHEET_EXTS:
                item.setIcon(icons.grid_icon())
            else:
                item.setIcon(icons.doc_icon(letter="W"))
            if not os.path.exists(path):
                item.setData(Qt.ItemDataRole.UserRole + 1,
                             os.path.dirname(path) + "   (missing)")
            self.recent.addItem(item)
        self.recent.setCurrentRow(-1)       # nothing pre-selected

    def _open_recent(self, item):
        path = item.data(Qt.ItemDataRole.UserRole)
        if not path:
            return
        if not os.path.exists(path):
            QMessageBox.warning(self, "File moved",
                                f"This file is no longer at:\n{path}")
            return
        self.ctx.open_path(path)

    def closeEvent(self, event):
        event.accept()
        if not self.ctx.windows:
            self.ctx.qapp.quit()


class AssociationDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("File Associations")
        self.setWindowIcon(icons.app_icon())
        self.resize(520, 420)

        info = QLabel(
            "Register Papyra with Windows so it appears in the "
            "<b>Open with</b> menu for these file types. This writes only to "
            "your own user profile — no administrator rights needed, and it "
            "does not replace your current default apps."
        )
        info.setWordWrap(True)

        self.list = QListWidget()
        for ext, progid, label, kind in winassoc.SUPPORTED:
            item = QListWidgetItem(f"{ext}    {label}")
            item.setIcon(icons.pdf_icon() if kind == 2 else
                         icons.grid_icon() if kind == 1 else
                         icons.doc_icon(letter="W"))
            self.list.addItem(item)

        self.status = QLabel()
        self.status.setWordWrap(True)
        self._refresh_status()

        reg = QPushButton("Register file types")
        unreg = QPushButton("Remove registration")
        reg.clicked.connect(self.do_register)
        unreg.clicked.connect(self.do_unregister)
        defaults = QPushButton("Open Windows Default Apps settings")
        defaults.clicked.connect(
            lambda: QDesktopServices.openUrl(QUrl("ms-settings:defaultapps")))

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)

        row = QHBoxLayout()
        row.addWidget(reg)
        row.addWidget(unreg)

        lay = QVBoxLayout(self)
        lay.addWidget(info)
        lay.addWidget(self.list, 1)
        lay.addWidget(self.status)
        lay.addLayout(row)
        lay.addWidget(defaults)
        lay.addWidget(bb)

    def _refresh_status(self):
        if not winassoc.is_windows():
            self.status.setText("File associations are a Windows-only feature.")
            return
        if winassoc.is_registered():
            self.status.setText(
                "<b style='color:#217346'>Registered.</b> Right-click a file → "
                "Open with → Papyra Editor.")
        else:
            self.status.setText("<b style='color:#a05000'>Not registered yet.</b>")

    def do_register(self):
        try:
            msg = winassoc.register()
            QMessageBox.information(self, "File Associations", msg)
        except Exception as exc:
            QMessageBox.critical(self, "Registration failed", str(exc))
        self._refresh_status()

    def do_unregister(self):
        try:
            msg = winassoc.unregister()
            QMessageBox.information(self, "File Associations", msg)
        except Exception as exc:
            QMessageBox.critical(self, "Removal failed", str(exc))
        self._refresh_status()


def _claim_windows_identity():
    """Tell Windows this process is Papyra, not Python.

    Running from source means the host process is pythonw.exe, and the
    taskbar shows the host's icon and groups our windows under Python
    unless we declare our own Application User Model ID first.
    """
    if not sys.platform.startswith("win"):
        return
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "Shadab.Papyra.Editor.1")
    except Exception:
        pass


def build_application(argv) -> tuple[QApplication, AppContext]:
    _claim_windows_identity()
    QApplication.setAttribute(Qt.ApplicationAttribute.AA_DontShowIconsInMenus, False)
    qapp = QApplication(argv)
    qapp.setApplicationName("Papyra")
    qapp.setOrganizationName("Papyra")
    qapp.setApplicationVersion(APP_VERSION)
    qapp.setWindowIcon(icons.app_icon())
    qapp.setStyle("Fusion")
    qapp.setQuitOnLastWindowClosed(False)
    base = QFont("Segoe UI", 9)
    qapp.setFont(base)
    return qapp, AppContext(qapp)


def _handle_cli(argv) -> int | None:
    """Silent registry flags used by the installer/uninstaller."""
    from . import winassoc
    if "--register" in argv or "--unregister" in argv:
        try:
            if "--register" in argv:
                winassoc.register()
            else:
                winassoc.unregister()
            return 0
        except Exception as exc:
            print(f"Papyra: {exc}", file=sys.stderr)
            return 1
    return None


def main(argv=None):
    argv = list(sys.argv if argv is None else argv)
    rc = _handle_cli(argv)
    if rc is not None:
        return rc
    qapp, ctx = build_application(argv)

    files = [a for a in argv[1:] if not a.startswith("-")]
    opened = 0
    for f in files:
        if ctx.open_path(f) is not None:
            opened += 1
    if not opened:
        if "--new-sheet" in argv:
            ctx.new_workbook()
        elif "--new-doc" in argv:
            ctx.new_document()
        else:
            ctx.show_start_screen()

    qapp.aboutToQuit.connect(lambda: None)
    return qapp.exec()
