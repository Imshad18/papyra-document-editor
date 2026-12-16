"""Shared dialogs: find & replace, insert table, page setup, word count,
number format, chart builder and the function reference."""
from __future__ import annotations

from PySide6.QtCore import QRegularExpression, Qt, Signal
from PySide6.QtGui import QTextCursor, QTextDocument
from PySide6.QtWidgets import (QAbstractItemView, QCheckBox, QComboBox,
                               QDialog, QDialogButtonBox, QDoubleSpinBox,
                               QFormLayout, QGridLayout, QGroupBox, QHBoxLayout,
                               QLabel, QLineEdit, QListWidget, QMessageBox,
                               QPlainTextEdit, QPushButton, QRadioButton,
                               QSpinBox, QSplitter, QTextBrowser, QVBoxLayout,
                               QWidget)

from . import numfmt
from .pdfexport import PAGE_DIMENSIONS_IN, PageSetup


# ==========================================================================
class FindReplaceDialog(QDialog):
    """Works against a QTextEdit (Writer) or a sheet search callback (Sheets)."""

    def __init__(self, parent, editor=None, sheet_search=None, replace=True):
        super().__init__(parent)
        self.setWindowTitle("Find and Replace" if replace else "Find")
        self.editor = editor
        self.sheet_search = sheet_search
        self.setMinimumWidth(430)

        self.find_edit = QLineEdit()
        self.replace_edit = QLineEdit()
        self.case_box = QCheckBox("Match &case")
        self.whole_box = QCheckBox("&Whole words only")
        self.regex_box = QCheckBox("Regular e&xpression")
        self.back_box = QCheckBox("Search &up")

        form = QFormLayout()
        form.addRow("Find what:", self.find_edit)
        if replace:
            form.addRow("Replace with:", self.replace_edit)

        opts = QGridLayout()
        opts.addWidget(self.case_box, 0, 0)
        opts.addWidget(self.whole_box, 0, 1)
        opts.addWidget(self.regex_box, 1, 0)
        opts.addWidget(self.back_box, 1, 1)

        self.status = QLabel("")
        self.status.setStyleSheet("color:#666")

        btns = QVBoxLayout()
        self.find_btn = QPushButton("Find Next")
        self.find_btn.setDefault(True)
        btns.addWidget(self.find_btn)
        self.find_btn.clicked.connect(self.find_next)
        if replace:
            rep = QPushButton("Replace")
            rep_all = QPushButton("Replace All")
            rep.clicked.connect(self.replace_one)
            rep_all.clicked.connect(self.replace_all)
            btns.addWidget(rep)
            btns.addWidget(rep_all)
        close = QPushButton("Close")
        close.clicked.connect(self.close)
        btns.addWidget(close)
        btns.addStretch(1)

        left = QVBoxLayout()
        left.addLayout(form)
        left.addLayout(opts)
        left.addWidget(self.status)
        root = QHBoxLayout(self)
        root.addLayout(left, 1)
        root.addLayout(btns)

    # -- Writer ------------------------------------------------------------
    def _flags(self):
        f = QTextDocument.FindFlag(0)
        if self.case_box.isChecked():
            f |= QTextDocument.FindFlag.FindCaseSensitively
        if self.whole_box.isChecked():
            f |= QTextDocument.FindFlag.FindWholeWords
        if self.back_box.isChecked():
            f |= QTextDocument.FindFlag.FindBackward
        return f

    def find_next(self):
        needle = self.find_edit.text()
        if not needle:
            return False
        if self.sheet_search is not None:
            hit = self.sheet_search(needle, self.case_box.isChecked(), None)
            self.status.setText("" if hit else "No match found.")
            return hit
        ed = self.editor
        if self.regex_box.isChecked():
            rx = QRegularExpression(needle)
            if not self.case_box.isChecked():
                rx.setPatternOptions(QRegularExpression.PatternOption.CaseInsensitiveOption)
            found = ed.find(rx, self._flags())
        else:
            found = ed.find(needle, self._flags())
        if not found:  # wrap around
            cur = ed.textCursor()
            pos = cur.position()
            cur.movePosition(QTextCursor.MoveOperation.End
                             if self.back_box.isChecked()
                             else QTextCursor.MoveOperation.Start)
            ed.setTextCursor(cur)
            found = ed.find(needle, self._flags())
            if not found:
                cur.setPosition(pos)
                ed.setTextCursor(cur)
        self.status.setText("" if found else "No match found.")
        return found

    def replace_one(self):
        ed = self.editor
        if ed is None:
            if self.sheet_search is not None:
                self.sheet_search(self.find_edit.text(), self.case_box.isChecked(),
                                  self.replace_edit.text())
            return
        cur = ed.textCursor()
        if cur.hasSelection() and (
            cur.selectedText().lower() == self.find_edit.text().lower()
            if not self.case_box.isChecked()
            else cur.selectedText() == self.find_edit.text()
        ):
            cur.insertText(self.replace_edit.text())
        self.find_next()

    def replace_all(self):
        needle, repl = self.find_edit.text(), self.replace_edit.text()
        if not needle:
            return
        if self.sheet_search is not None:
            n = self.sheet_search(needle, self.case_box.isChecked(), repl, True)
            self.status.setText(f"{n} replacement(s) made.")
            return
        ed = self.editor
        cur = ed.textCursor()
        cur.beginEditBlock()
        saved = cur.position()
        move = ed.textCursor()
        move.movePosition(QTextCursor.MoveOperation.Start)
        ed.setTextCursor(move)
        count = 0
        flags = self._flags() & ~QTextDocument.FindFlag.FindBackward
        while ed.find(needle, flags):
            c = ed.textCursor()
            c.insertText(repl)
            count += 1
            if count > 100000:
                break
        cur.endEditBlock()
        back = ed.textCursor()
        back.setPosition(min(saved, len(ed.toPlainText())))
        ed.setTextCursor(back)
        self.status.setText(f"{count} replacement(s) made.")


# ==========================================================================
class InsertTableDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Insert Table")
        self.rows = QSpinBox()
        self.rows.setRange(1, 200)
        self.rows.setValue(3)
        self.cols = QSpinBox()
        self.cols.setRange(1, 63)
        self.cols.setValue(3)
        self.border = QSpinBox()
        self.border.setRange(0, 6)
        self.border.setValue(1)
        self.header = QCheckBox("First row is a header")
        self.header.setChecked(True)
        self.width = QSpinBox()
        self.width.setRange(10, 100)
        self.width.setValue(100)
        self.width.setSuffix(" %")

        form = QFormLayout()
        form.addRow("Rows:", self.rows)
        form.addRow("Columns:", self.cols)
        form.addRow("Border width:", self.border)
        form.addRow("Table width:", self.width)
        form.addRow("", self.header)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addWidget(bb)

    def values(self):
        return (self.rows.value(), self.cols.value(), self.border.value(),
                self.header.isChecked(), self.width.value())


# ==========================================================================
class PageSetupDialog(QDialog):
    def __init__(self, parent, page: PageSetup, for_sheet=False):
        super().__init__(parent)
        self.setWindowTitle("Page Setup")
        self.page = page

        self.size_box = QComboBox()
        self.size_box.addItems(list(PAGE_DIMENSIONS_IN.keys()))
        self.size_box.setCurrentText(page.size)
        self.portrait = QRadioButton("Portrait")
        self.landscape = QRadioButton("Landscape")
        (self.landscape if page.landscape else self.portrait).setChecked(True)

        self.margins = {}
        mgrid = QGridLayout()
        for i, (name, attr) in enumerate((("Left", "margin_left"), ("Right", "margin_right"),
                                          ("Top", "margin_top"), ("Bottom", "margin_bottom"))):
            sp = QDoubleSpinBox()
            sp.setRange(0.0, 5.0)
            sp.setSingleStep(0.1)
            sp.setSuffix(" in")
            sp.setValue(getattr(page, attr))
            self.margins[attr] = sp
            mgrid.addWidget(QLabel(name + ":"), i // 2, (i % 2) * 2)
            mgrid.addWidget(sp, i // 2, (i % 2) * 2 + 1)

        self.header_edit = QLineEdit(page.header)
        self.footer_edit = QLineEdit(page.footer)
        self.page_numbers = QCheckBox("Print page numbers")
        self.page_numbers.setChecked(page.show_page_numbers)
        self.fit_width = QCheckBox("Shrink to fit page width")
        self.fit_width.setChecked(page.fit_to_width)
        self.repeat_header = QCheckBox("Repeat header row on every page")
        self.repeat_header.setChecked(page.repeat_header_row)

        orient = QHBoxLayout()
        orient.addWidget(self.portrait)
        orient.addWidget(self.landscape)
        orient.addStretch(1)

        form = QFormLayout()
        form.addRow("Paper size:", self.size_box)
        form.addRow("Orientation:", orient)

        mbox = QGroupBox("Margins")
        mbox.setLayout(mgrid)

        hbox = QGroupBox("Header && footer")
        hform = QFormLayout(hbox)
        hform.addRow("Header text:", self.header_edit)
        hform.addRow("Footer text:", self.footer_edit)
        hform.addRow("", self.page_numbers)
        hint = QLabel("Placeholders: {page}, {pages}, {title}, {date}")
        hint.setStyleSheet("color:#666;font-size:11px")
        hform.addRow("", hint)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)

        lay = QVBoxLayout(self)
        lay.addLayout(form)
        lay.addWidget(mbox)
        lay.addWidget(hbox)
        if for_sheet:
            lay.addWidget(self.fit_width)
            lay.addWidget(self.repeat_header)
        lay.addWidget(bb)

    def apply(self) -> PageSetup:
        p = self.page
        p.size = self.size_box.currentText()
        p.landscape = self.landscape.isChecked()
        for attr, sp in self.margins.items():
            setattr(p, attr, sp.value())
        p.header = self.header_edit.text()
        p.footer = self.footer_edit.text()
        p.show_page_numbers = self.page_numbers.isChecked()
        p.fit_to_width = self.fit_width.isChecked()
        p.repeat_header_row = self.repeat_header.isChecked()
        return p


# ==========================================================================
class NumberFormatDialog(QDialog):
    def __init__(self, parent, current=numfmt.GENERAL):
        super().__init__(parent)
        self.setWindowTitle("Format Cells - Number")
        self.list = QListWidget()
        for label, code in numfmt.BUILTIN_FORMATS:
            self.list.addItem(label)
        self.codes = [c for _, c in numfmt.BUILTIN_FORMATS]
        if current in self.codes:
            self.list.setCurrentRow(self.codes.index(current))
        else:
            self.list.setCurrentRow(0)
        self.custom = QLineEdit(current)
        self.preview = QLabel()
        self.preview.setStyleSheet(
            "background:#fff;border:1px solid #ccc;padding:6px;font-family:Consolas")

        self.list.currentRowChanged.connect(self._pick)
        self.custom.textChanged.connect(self._update_preview)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok
                              | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)

        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Category:"))
        lay.addWidget(self.list)
        lay.addWidget(QLabel("Custom format code:"))
        lay.addWidget(self.custom)
        lay.addWidget(QLabel("Sample (1234.5678):"))
        lay.addWidget(self.preview)
        lay.addWidget(bb)
        self.resize(380, 470)
        self._update_preview()

    def _pick(self, row):
        if 0 <= row < len(self.codes):
            self.custom.setText(self.codes[row])

    def _update_preview(self):
        try:
            self.preview.setText(numfmt.format_value(1234.5678, self.custom.text()))
        except Exception:
            self.preview.setText("(invalid format)")

    def code(self) -> str:
        return self.custom.text() or numfmt.GENERAL


# ==========================================================================
class WordCountDialog(QDialog):
    def __init__(self, parent, stats: dict):
        super().__init__(parent)
        self.setWindowTitle("Word Count")
        form = QFormLayout(self)
        for k, v in stats.items():
            lab = QLabel(f"<b>{v}</b>")
            form.addRow(k + ":", lab)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        bb.accepted.connect(self.accept)
        bb.clicked.connect(lambda *_: self.accept())
        form.addRow(bb)


# ==========================================================================
class FunctionBrowser(QDialog):
    """Lists every supported worksheet function with a one-line description."""

    inserted = Signal(str)

    DOCS = {
        "SUM": "SUM(number1, [number2]...) - adds all numbers in a range.",
        "AVERAGE": "AVERAGE(range) - arithmetic mean of the numbers.",
        "COUNT": "COUNT(range) - how many cells contain numbers.",
        "COUNTA": "COUNTA(range) - how many cells are not empty.",
        "IF": "IF(test, value_if_true, [value_if_false]) - conditional result.",
        "IFERROR": "IFERROR(value, fallback) - fallback when value errors.",
        "VLOOKUP": "VLOOKUP(key, table, col_index, [approx]) - vertical lookup.",
        "XLOOKUP": "XLOOKUP(key, lookup_range, return_range, [if_not_found]).",
        "INDEX": "INDEX(array, row, [col]) - value at a position.",
        "MATCH": "MATCH(key, range, [type]) - position of a value.",
        "SUMIF": "SUMIF(range, criteria, [sum_range]) - conditional sum.",
        "SUMIFS": "SUMIFS(sum_range, range1, crit1, ...) - multi-criteria sum.",
        "COUNTIF": "COUNTIF(range, criteria) - conditional count.",
        "ROUND": "ROUND(number, digits) - round to a number of digits.",
        "TEXT": "TEXT(value, format) - format a value as text.",
        "CONCAT": "CONCAT(text1, text2, ...) - join text values.",
        "TODAY": "TODAY() - today's date.",
        "NOW": "NOW() - current date and time.",
        "PMT": "PMT(rate, nper, pv, [fv], [type]) - loan payment.",
    }

    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Functions")
        from .formula import function_names

        self.search = QLineEdit()
        self.search.setPlaceholderText("Search functions...")
        self.list = QListWidget()
        self.names = function_names()
        self.list.addItems(self.names)
        self.info = QTextBrowser()
        self.info.setMinimumHeight(90)

        self.search.textChanged.connect(self._filter)
        self.list.currentTextChanged.connect(self._show)
        self.list.itemDoubleClicked.connect(self._insert)

        bb = QDialogButtonBox()
        ins = bb.addButton("Insert", QDialogButtonBox.ButtonRole.AcceptRole)
        bb.addButton(QDialogButtonBox.StandardButton.Close)
        ins.clicked.connect(self._insert)
        bb.rejected.connect(self.reject)

        lay = QVBoxLayout(self)
        lay.addWidget(self.search)
        lay.addWidget(self.list, 1)
        lay.addWidget(self.info)
        lay.addWidget(bb)
        self.resize(420, 520)
        self.list.setCurrentRow(0)

    def _filter(self, text):
        text = text.upper()
        self.list.clear()
        self.list.addItems([n for n in self.names if text in n])
        if self.list.count():
            self.list.setCurrentRow(0)

    def _show(self, name):
        doc = self.DOCS.get(name, f"{name}(...) - worksheet function.")
        self.info.setHtml(f"<b>{name}</b><br><span style='color:#444'>{doc}</span>")

    def _insert(self, *_):
        item = self.list.currentItem()
        if item:
            self.inserted.emit(item.text())


# ==========================================================================
class ChartDialog(QDialog):
    """Builds a chart from the selected cells using Qt Charts."""

    def __init__(self, parent, headers, rows, title="Chart"):
        super().__init__(parent)
        self.setWindowTitle("Chart")
        self.headers = headers
        self.rows = rows

        self.kind = QComboBox()
        self.kind.addItems(["Column", "Bar", "Line", "Area", "Pie", "Scatter"])
        self.title_edit = QLineEdit(title)
        self.first_col_labels = QCheckBox("First column holds category labels")
        self.first_col_labels.setChecked(True)
        self.legend = QCheckBox("Show legend")
        self.legend.setChecked(True)

        top = QHBoxLayout()
        top.addWidget(QLabel("Type:"))
        top.addWidget(self.kind)
        top.addWidget(QLabel("Title:"))
        top.addWidget(self.title_edit, 1)
        top.addWidget(self.first_col_labels)
        top.addWidget(self.legend)

        self.holder = QVBoxLayout()
        self.view = None

        bb = QDialogButtonBox()
        save = bb.addButton("Save as Image…", QDialogButtonBox.ButtonRole.ActionRole)
        bb.addButton(QDialogButtonBox.StandardButton.Close)
        save.clicked.connect(self._save_image)
        bb.rejected.connect(self.reject)

        lay = QVBoxLayout(self)
        lay.addLayout(top)
        lay.addLayout(self.holder, 1)
        lay.addWidget(bb)
        self.resize(760, 520)

        for w in (self.kind,):
            w.currentTextChanged.connect(self.rebuild)
        self.title_edit.textChanged.connect(self.rebuild)
        self.first_col_labels.toggled.connect(self.rebuild)
        self.legend.toggled.connect(self.rebuild)
        self.rebuild()

    def rebuild(self, *_):
        from PySide6.QtCharts import (QAreaSeries, QBarCategoryAxis, QBarSeries,
                                      QBarSet, QChart, QChartView,
                                      QHorizontalBarSeries, QLineSeries,
                                      QPieSeries, QScatterSeries, QValueAxis)
        from PySide6.QtGui import QPainter

        if self.view is not None:
            self.holder.removeWidget(self.view)
            self.view.deleteLater()
            self.view = None

        kind = self.kind.currentText()
        labels, series_names, columns = self._data()
        chart = QChart()
        chart.setTitle(self.title_edit.text())
        chart.legend().setVisible(self.legend.isChecked())
        chart.legend().setAlignment(Qt.AlignmentFlag.AlignBottom)

        if kind == "Pie":
            pie = QPieSeries()
            values = columns[0] if columns else []
            for i, v in enumerate(values):
                pie.append(labels[i] if i < len(labels) else str(i + 1), v)
            pie.setLabelsVisible(True)
            chart.addSeries(pie)
        elif kind in ("Line", "Scatter", "Area"):
            for name, col in zip(series_names, columns):
                s = QLineSeries() if kind != "Scatter" else QScatterSeries()
                for i, v in enumerate(col):
                    s.append(i, v)
                s.setName(name)
                if kind == "Area":
                    area = QAreaSeries(s)
                    area.setName(name)
                    chart.addSeries(area)
                else:
                    chart.addSeries(s)
            chart.createDefaultAxes()
        else:
            series = QBarSeries() if kind == "Column" else QHorizontalBarSeries()
            for name, col in zip(series_names, columns):
                bs = QBarSet(name)
                for v in col:
                    bs.append(v)
                series.append(bs)
            chart.addSeries(series)
            axis = QBarCategoryAxis()
            axis.append(labels or [str(i + 1) for i in range(len(columns[0]) if columns else 0)])
            if kind == "Column":
                chart.addAxis(axis, Qt.AlignmentFlag.AlignBottom)
                value_axis = QValueAxis()
                chart.addAxis(value_axis, Qt.AlignmentFlag.AlignLeft)
            else:
                chart.addAxis(axis, Qt.AlignmentFlag.AlignLeft)
                value_axis = QValueAxis()
                chart.addAxis(value_axis, Qt.AlignmentFlag.AlignBottom)
            series.attachAxis(axis)
            series.attachAxis(value_axis)

        self.view = QChartView(chart)
        self.view.setRenderHint(QPainter.RenderHint.Antialiasing)
        self.holder.addWidget(self.view)

    def _data(self):
        rows = self.rows
        if not rows:
            return [], [], []
        start_col = 1 if self.first_col_labels.isChecked() and len(rows[0]) > 1 else 0
        labels = [str(r[0]) for r in rows] if start_col else []
        names = []
        if self.headers:
            names = [str(h) for h in self.headers[start_col:]]
        columns = []
        for c in range(start_col, len(rows[0])):
            col = []
            for r in rows:
                try:
                    col.append(float(r[c]) if r[c] not in (None, "") else 0.0)
                except (TypeError, ValueError):
                    col.append(0.0)
            columns.append(col)
        if len(names) < len(columns):
            names += [f"Series {i + 1}" for i in range(len(names), len(columns))]
        return labels, names, columns

    def _save_image(self):
        from PySide6.QtWidgets import QFileDialog
        if self.view is None:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save Chart", "chart.png",
                                              "PNG image (*.png);;JPEG image (*.jpg)")
        if not path:
            return
        pm = self.view.grab()
        if pm.save(path):
            QMessageBox.information(self, "Chart", f"Saved to:\n{path}")


# ==========================================================================
class ShortcutsDialog(QDialog):
    ROWS = [
        ("Ctrl+N / Ctrl+Shift+N", "New document / new workbook"),
        ("Ctrl+O", "Open a file"),
        ("Ctrl+S / Ctrl+Shift+S", "Save / Save As"),
        ("Ctrl+P", "Print"),
        ("Ctrl+Shift+P", "Export as PDF"),
        ("Ctrl+Z / Ctrl+Y", "Undo / Redo"),
        ("Ctrl+X / C / V", "Cut / Copy / Paste"),
        ("Ctrl+F / Ctrl+H", "Find / Find and Replace"),
        ("Ctrl+B / I / U", "Bold / Italic / Underline"),
        ("Ctrl+L / E / R / J", "Align left / centre / right / justify"),
        ("Ctrl+= / Ctrl+Shift+=", "Subscript / superscript (Writer)"),
        ("Ctrl+Space", "Clear character formatting (Writer)"),
        ("F2", "Edit the active cell (Sheet)"),
        ("Alt+=", "AutoSum (Sheet)"),
        ("Ctrl+Enter", "Fill the selection with the typed value (Sheet)"),
        ("Ctrl+D / Ctrl+R", "Fill down / fill right (Sheet)"),
        ("Ctrl+; / Ctrl+Shift+;", "Insert today's date / time"),
        ("Ctrl+Arrow", "Jump to the edge of the data (Sheet)"),
        ("Ctrl+Home / Ctrl+End", "Go to the start / end"),
        ("Ctrl+ +/-", "Zoom in / out"),
        ("Ctrl+1 / Ctrl+2", "Fit width / fit page (PDF)"),
        ("Ctrl+PgUp / Ctrl+PgDn", "Previous / next page (PDF)"),
        ("Ctrl+G", "Go to page (PDF)"),
        ("F3 / Shift+F3", "Next / previous search match (PDF)"),
        ("F9", "Show or hide the sidebar (PDF)"),
        ("F11", "Full screen"),
    ]

    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Keyboard Shortcuts")
        body = "<table cellspacing='6'>" + "".join(
            f"<tr><td><b><code>{k}</code></b></td><td>{v}</td></tr>"
            for k, v in self.ROWS) + "</table>"
        view = QTextBrowser()
        view.setHtml(body)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        lay = QVBoxLayout(self)
        lay.addWidget(view)
        lay.addWidget(bb)
        self.resize(520, 560)
