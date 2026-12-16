"""Application shell: window registry, file dispatch and the start screen."""
from __future__ import annotations

import os
import sys

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices, QFont, QGuiApplication
from PySide6.QtWidgets import (QApplication, QCheckBox, QDialog,
                               QDialogButtonBox, QFileDialog, QFrame,
                               QHBoxLayout, QLabel, QListWidget,
                               QListWidgetItem, QMainWindow, QMessageBox,
                               QPushButton, QVBoxLayout, QWidget)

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


class StartScreen(QWidget):
    """Shown when the app starts with no file - new/open/recent."""

    def __init__(self, ctx: AppContext):
        super().__init__()
        self.ctx = ctx
        self.setWindowTitle("Papyra")
        self.setWindowIcon(icons.app_icon())
        self.resize(760, 520)

        title = QLabel("Papyra")
        title.setFont(QFont("Segoe UI", 26, QFont.Weight.DemiBold))
        subtitle = QLabel("Open, read, edit and convert documents, "
                          "spreadsheets and PDFs — by Shadab")
        subtitle.setStyleSheet("color:#666")

        btn_doc = self._big_button("New Document", "Word-style page layout (.docx)",
                                   icons.doc_icon(size=40, letter="P"),
                                   self.ctx.new_document)
        btn_sheet = self._big_button("New Workbook", "Spreadsheet with formulas (.xlsx)",
                                     icons.grid_icon(size=40), self.ctx.new_workbook)
        btn_pdf = self._big_button("Open PDF…", "Read, search and print (.pdf)",
                                   icons.pdf_icon(size=40),
                                   lambda: self.ctx.open_pdf_dialog(self))
        btn_open = self._big_button("Open File…", "Any supported document",
                                    icons.tool_icon("open", size=40),
                                    lambda: self.ctx.open_dialog(self))

        row = QHBoxLayout()
        row.addWidget(btn_doc)
        row.addWidget(btn_sheet)
        row.addWidget(btn_pdf)
        row.addWidget(btn_open)

        self.recent = QListWidget()
        self.recent.setAlternatingRowColors(True)
        self.recent.itemActivated.connect(self._open_recent)
        self.recent.itemDoubleClicked.connect(self._open_recent)

        assoc = QPushButton("Set up “Open with” file associations…")
        assoc.clicked.connect(self.ctx.file_associations)
        about = QPushButton("About")
        about.clicked.connect(self.ctx.about)
        bottom = QHBoxLayout()
        bottom.addWidget(assoc)
        bottom.addStretch(1)
        bottom.addWidget(about)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(28, 24, 28, 20)
        lay.addWidget(title)
        lay.addWidget(subtitle)
        lay.addSpacing(14)
        lay.addLayout(row)
        lay.addSpacing(18)
        lay.addWidget(QLabel("Recent files"))
        lay.addWidget(self.recent, 1)
        lay.addLayout(bottom)
        self.refresh()

    def _big_button(self, title, subtitle, icon, slot):
        btn = QPushButton()
        btn.setIcon(icon)
        btn.setIconSize(icon.availableSizes()[0] if icon.availableSizes() else
                        btn.iconSize())
        btn.setText(f"  {title}\n  {subtitle}")
        btn.setMinimumHeight(84)
        btn.setStyleSheet("QPushButton{text-align:left;padding:10px;font-size:13px}")
        btn.clicked.connect(lambda: slot())
        return btn

    def refresh(self):
        self.recent.clear()
        files = settings.recent_files()
        if not files:
            item = QListWidgetItem("Nothing opened yet.")
            item.setFlags(Qt.ItemFlag.NoItemFlags)
            self.recent.addItem(item)
            return
        for f in files:
            item = QListWidgetItem(f"{os.path.basename(f)}      {os.path.dirname(f)}")
            item.setData(Qt.ItemDataRole.UserRole, f)
            ext = os.path.splitext(f)[1].lower()
            if ext in PDF_EXTS:
                item.setIcon(icons.pdf_icon())
            else:
                item.setIcon(icons.grid_icon() if ext in SHEET_EXTS
                             else icons.doc_icon(letter="W"))
            self.recent.addItem(item)

    def _open_recent(self, item):
        path = item.data(Qt.ItemDataRole.UserRole)
        if path:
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
