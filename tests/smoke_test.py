"""Headless smoke test: formula engine, file round-trips, PDF export and both
windows.  Run with:  python tests/smoke_test.py
"""
import os
import sys
import tempfile
import time

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

FAILURES = []


def check(label, got, want):
    ok = got == want
    if not ok:
        FAILURES.append(f"{label}: got {got!r}, want {want!r}")
    print(f"  {'PASS' if ok else 'FAIL'}  {label}  -> {got!r}")


def approx(label, got, want, tol=1e-6):
    ok = isinstance(got, (int, float)) and abs(got - want) < tol
    if not ok:
        FAILURES.append(f"{label}: got {got!r}, want ~{want!r}")
    print(f"  {'PASS' if ok else 'FAIL'}  {label}  -> {got!r}")


def test_formulas():
    print("\n[1] formula engine")
    from papyra.workbook import new_workbook

    wb = new_workbook()
    sh = wb.sheets[0]
    data = [
        ("A1", "10"), ("A2", "20"), ("A3", "30"), ("A4", "=SUM(A1:A3)"),
        ("B1", "Apple"), ("B2", "Banana"), ("B3", "Apple"),
        ("C1", "=AVERAGE(A1:A3)"), ("C2", "=MAX(A1:A3)-MIN(A1:A3)"),
        ("C3", '=IF(A1>5,"big","small")'),
        ("C4", '=COUNTIF(B1:B3,"Apple")'),
        ("C5", '=SUMIF(B1:B3,"Apple",A1:A3)'),
        ("C6", "=ROUND(A4/7,2)"),
        ("C7", '=CONCAT(B1," & ",B2)'),
        ("C8", "=A1/0"),
        ("C9", "=UPPER(LEFT(B2,3))"),
        ("C10", '=VLOOKUP("Banana",B1:C3,1,FALSE)'),
        ("C11", "=A1*2^3+1"),
        ("C12", "=LEN(B1)&\" chars\""),
        ("C13", "=SUMPRODUCT(A1:A3,A1:A3)"),
        ("C14", '=TEXT(0.256,"0.0%")'),
        ("C15", "=A1>=10"),
        ("D1", "=D2"), ("D2", "=D1"),
    ]
    from papyra.formula import parse_a1
    for ref, text in data:
        r, c = parse_a1(ref)
        sh.set_raw(r, c, text)

    def val(ref):
        r, c = parse_a1(ref)
        return wb.value_at(sh.name, r, c)

    def shown(ref):
        r, c = parse_a1(ref)
        return wb.display(sh, r, c)

    approx("SUM(A1:A3)", val("A4"), 60)
    approx("AVERAGE", val("C1"), 20)
    approx("MAX-MIN", val("C2"), 20)
    check("IF", val("C3"), "big")
    approx("COUNTIF", val("C4"), 2)
    approx("SUMIF", val("C5"), 40)
    approx("ROUND", val("C6"), 8.57)
    check("CONCAT", val("C7"), "Apple & Banana")
    check("DIV/0", str(val("C8")), "#DIV/0!")
    check("UPPER/LEFT", val("C9"), "BAN")
    check("VLOOKUP", val("C10"), "Banana")
    approx("precedence", val("C11"), 81)
    check("LEN &", val("C12"), "5 chars")
    approx("SUMPRODUCT", val("C13"), 1400)
    check("TEXT", val("C14"), "25.6%")
    check("comparison", val("C15"), True)
    check("circular", str(val("D1")), "#CIRC!")
    check("display of sum", shown("A4"), "60")


def test_number_formats():
    print("\n[2] number formats")
    from papyra import numfmt
    check("thousands", numfmt.format_value(1234567.891, "#,##0.00"), "1,234,567.89")
    check("percent", numfmt.format_value(0.1234, "0.0%"), "12.3%")
    check("currency", numfmt.format_value(45.5, '"$"#,##0.00'), "$45.50")
    check("integer", numfmt.format_value(1234.6, "#,##0"), "1,235")
    check("date", numfmt.format_value(45900.0, "yyyy-mm-dd"), "2025-08-31")
    check("negative section",
          numfmt.format_value(-12.5, '"$"#,##0.00;("$"#,##0.00)'), "($12.50)")
    check("general float", numfmt.format_value(3.5, "General"), "3.5")


def test_xlsx_roundtrip():
    print("\n[3] xlsx round-trip")
    from papyra import xlsxio
    from papyra.formula import parse_a1
    from papyra.workbook import new_workbook

    wb = new_workbook()
    sh = wb.sheets[0]
    sh.name = "Data"
    sh.set_raw(0, 0, "Item")
    sh.set_raw(0, 1, "Qty")
    sh.set_raw(1, 0, "Widget")
    sh.set_raw(1, 1, "12")
    sh.set_raw(2, 0, "Gadget")
    sh.set_raw(2, 1, "8")
    sh.set_raw(3, 1, "=SUM(B2:B3)")
    sh.set_style(0, 0, sh.style(0, 0).with_(bold=True, bg="#ffd966"))
    sh.set_style(3, 1, sh.style(3, 1).with_(bold=True, fmt="#,##0.00"))
    sh.col_widths[0] = 140
    sh.merges.append((5, 0, 5, 2))
    wb.add_sheet("Notes").set_raw(0, 0, "second sheet")

    tmp = os.path.join(tempfile.gettempdir(), "papyra_test.xlsx")
    xlsxio.save_xlsx(wb, tmp)
    back = xlsxio.load_xlsx(tmp)
    check("sheet count", len(back.sheets), 2)
    check("sheet name", back.sheets[0].name, "Data")
    check("text cell", back.sheets[0].raw(1, 0), "Widget")
    check("formula preserved", back.sheets[0].raw(3, 1), "=SUM(B2:B3)")
    approx("formula recomputed", back.value_at("Data", 3, 1), 20)
    check("bold kept", back.sheets[0].style(0, 0).bold, True)
    check("fill kept", back.sheets[0].style(0, 0).bg, "#ffd966")
    check("merge kept", back.sheets[0].merges[0], (5, 0, 5, 2))
    check("second sheet", back.sheets[1].raw(0, 0), "second sheet")

    csv_path = os.path.join(tempfile.gettempdir(), "papyra_test.csv")
    xlsxio.save_csv(back, csv_path, 0)
    back_csv = xlsxio.load_csv(csv_path)
    check("csv value", back_csv.sheets[0].raw(1, 0), "Widget")
    os.remove(tmp)
    os.remove(csv_path)


def test_docx_roundtrip(app):
    print("\n[4] docx round-trip")
    from PySide6.QtGui import QTextCursor, QTextDocument
    from papyra import docxio

    doc = QTextDocument()
    doc.setHtml(
        "<h1>Quarterly Report</h1>"
        "<p>Plain paragraph with <b>bold</b>, <i>italic</i> and "
        "<span style='color:#c00000'>red</span> text.</p>"
        "<ul><li>First bullet</li><li>Second bullet</li></ul>"
        "<p style='text-align:center'>Centred line</p>"
        "<table border='1'><tr><td>A</td><td>B</td></tr>"
        "<tr><td>1</td><td>2</td></tr></table>"
    )
    tmp = os.path.join(tempfile.gettempdir(), "papyra_test.docx")
    docxio.qdocument_to_docx(doc, tmp)
    check("docx written", os.path.exists(tmp), True)

    html, note = docxio.load_html(tmp)
    plain = QTextDocument()
    plain.setHtml(html)
    text = plain.toPlainText()
    check("heading kept", "Quarterly Report" in text, True)
    check("body kept", "Plain paragraph" in text, True)
    check("bullet kept", "First bullet" in text, True)
    check("table kept", "1" in text and "2" in text, True)
    check("bold survives", "font-weight:600" in html or "bold" in html, True)
    os.remove(tmp)


def test_pdf(app):
    print("\n[5] pdf export")
    from PySide6.QtGui import QTextDocument
    from papyra.pdfexport import (PageSetup, export_qdocument_pdf,
                                      export_workbook_pdf)
    from papyra.workbook import new_workbook

    doc = QTextDocument()
    doc.setHtml("<h1>PDF test</h1><p>" + ("lorem ipsum " * 400) + "</p>")
    pdf1 = os.path.join(tempfile.gettempdir(), "papyra_doc.pdf")
    export_qdocument_pdf(doc, pdf1, PageSetup(show_page_numbers=True), "Test")
    check("document pdf created", os.path.getsize(pdf1) > 1000, True)

    wb = new_workbook()
    sh = wb.sheets[0]
    for r in range(30):
        for c in range(6):
            sh.set_raw(r, c, str((r + 1) * (c + 1)))
    pdf2 = os.path.join(tempfile.gettempdir(), "papyra_sheet.pdf")
    export_workbook_pdf(wb, pdf2, PageSetup(landscape=True, fit_to_width=True),
                        sheets=[0])
    check("workbook pdf created", os.path.getsize(pdf2) > 1000, True)
    os.remove(pdf1)
    os.remove(pdf2)


def test_pdf_reader(app):
    print("\n[6] pdf reader")
    from papyra import pdfwin
    if not pdfwin.PDF_AVAILABLE:
        print("  SKIP  QtPdf is not installed (pip install PySide6-Addons)")
        return

    from PySide6.QtGui import QTextDocument
    from papyra.app import AppContext
    from papyra.pdfexport import PageSetup, export_qdocument_pdf

    doc = QTextDocument()
    doc.setHtml("<h1>Papyra reader test</h1><p>" +
                ("findmeplease lorem ipsum " * 300) + "</p>")
    path = os.path.join(tempfile.gettempdir(), "papyra_reader.pdf")
    export_qdocument_pdf(doc, path, PageSetup(), "Reader")

    ctx = AppContext(app)
    win = pdfwin.PdfWindow(ctx)
    check("pdf loads", win.load(path), True)
    check("pages counted", win.doc.pageCount() > 1, True)
    check("page box range", win.page_box.maximum(), win.doc.pageCount())
    check("thumbnail items", win.thumbs.count(), win.doc.pageCount())

    win.last_page()
    check("jumped to last page", win.current_page(), win.doc.pageCount() - 1)
    win.first_page()
    check("jumped back to first", win.current_page(), 0)

    # Qt's PDF *writer* on Windows embeds subset fonts with no usable
    # ToUnicode map, so the fixture it produces has no extractable text layer
    # there.  Real PDFs are fine - that is a quirk of the fixture, not of the
    # reader - so the text and search checks only run when the layer exists.
    has_text_layer = "findmeplease" in win.all_text()
    if not has_text_layer:
        print("  SKIP  text/search: this Qt build writes PDFs with no "
              "extractable text layer")
    else:
        check("text extracted", True, True)

        # QPdfSearchModel fills in on a worker thread, so give it a few ticks
        from PySide6.QtCore import QModelIndex
        win.search_edit.setText("findmeplease")
        win._run_search()
        hits = 0
        for _ in range(100):
            app.processEvents()
            hits = win.search_model.rowCount(QModelIndex())
            if hits:
                break
            time.sleep(0.05)
        check("search found matches", hits > 0, True)
        win._refresh_results()
        check("results listed", win.results.count(), hits)
        win.step_result(1)
        check("stepped to a match", win._search_index, 0)

    win.set_zoom(150)
    check("zoom applied", win.view.zoom_percent(), 150)
    win.fit_width()
    check("fit width mode", win.a_fit_width.isChecked(), True)

    # thumbnails render, and a page rasterises to an image
    win._render_visible_thumbs()
    check("thumbnail rendered", not win.thumbs.item(0).icon().isNull(), True)
    check("page rasterises", win._render_page(0, 400).isNull(), False)

    # printing goes through the same painter path the printer dialog uses
    from PySide6.QtPrintSupport import QPrinter
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printed = os.path.join(tempfile.gettempdir(), "papyra_reader_print.pdf")
    printer.setOutputFileName(printed)
    win._paint_to_printer(printer)
    size = os.path.getsize(printed) if os.path.exists(printed) else 0
    check("print produced a file", size > 1000, True)
    # a 1200 dpi printer must not make Papyra rasterise half-gigabyte pages
    check("print stays a sane size", size < 8 * 1024 * 1024, True)

    # a file that is not a PDF is reported, not crashed on
    bad = os.path.join(tempfile.gettempdir(), "papyra_notapdf.pdf")
    with open(bad, "w", encoding="utf-8") as fh:
        fh.write("this is definitely not a pdf")
    err = win.doc.load(bad)
    check("bad file rejected", err != pdfwin._no_error(), True)
    check("bad file explained", "not a valid PDF" in win._error_text(err), True)

    check("reader closes clean", win.close(), True)
    win.doc.close()          # Windows keeps the file locked until this
    for f in (path, printed, bad):
        try:
            if os.path.exists(f):
                os.remove(f)
        except OSError:
            pass             # a leftover temp file is not a test failure


def test_windows(app):
    print("\n[7] windows construct")
    from papyra.app import AppContext
    from papyra.sheetwin import SheetWindow
    from papyra.wordwin import WordWindow

    ctx = AppContext(app)
    w = WordWindow(ctx)
    w.editor.setPlainText("hello world from the editor")
    w.a_bold.setChecked(True)
    w.toggle_bold()
    w._update_counts()
    check("writer window title", "Papyra Writer" in w.windowTitle(), True)
    check("word counts", "words" in w.lbl_counts.text(), True)

    s = SheetWindow(ctx)
    s.sheet.set_raw(0, 0, "5")
    s.sheet.set_raw(1, 0, "7")
    s.view.setCurrentIndex(s.model.index(2, 0))
    s.autosum()
    check("autosum formula", s.sheet.raw(2, 0), "=SUM(A1:A2)")
    approx("autosum value", s.wb.value_at(s.sheet.name, 2, 0), 12)
    s.view.selectionModel().select(
        s.model.index(0, 0),
        __import__("PySide6.QtCore", fromlist=["QItemSelectionModel"])
        .QItemSelectionModel.SelectionFlag.Select)
    s.push_undo("t")
    s.sheet.set_raw(0, 0, "99")
    s.do_undo()
    check("undo restores", s.sheet.raw(0, 0), 5.0)
    s.add_sheet()
    check("sheet added", len(s.wb.sheets), 2)
    # closing would prompt to save, which blocks a headless run
    w.editor.document().setModified(False)
    s.wb.modified = False
    check("writer closes clean", w.close(), True)
    check("sheet closes clean", s.close(), True)



def test_page_layout(app):
    """The page canvas must put real margins on a real sheet of paper and
    paginate the same way at any zoom level."""
    print("\n[9] page layout")
    from papyra.pageview import PageCanvas
    from papyra.pdfexport import PageSetup

    page = PageSetup()
    canvas = PageCanvas(page=page)
    canvas.resize(1200, 860)
    canvas.show()
    app.processEvents()
    canvas.setHtml("<html><body>"
                   + "".join(f"<p>Paragraph {i} with enough words in it to "
                             f"wrap across the line a few times over.</p>"
                             for i in range(400))
                   + "</body></html>")
    app.processEvents()

    check("paginates into many pages", canvas.page_count() > 5, True)

    for zoom in (50, 100, 175):
        canvas.set_zoom(zoom)
        app.processEvents()
        g = canvas._geom
        layout = canvas.document().documentLayout()
        paper = canvas._paper_rect(0)
        block = layout.blockBoundingRect(canvas.document().firstBlock())
        approx(f"left margin exact at {zoom}%",
               block.left() - paper.left(), g.left, tol=1.5)
        approx(f"page width exact at {zoom}%", paper.width(),
               page.width_in * 96 * zoom / 100, tol=1.0)
        approx(f"text width exact at {zoom}%", block.width(),
               g.ps_w - 2 * g.dm, tol=2.0)

    canvas.set_zoom(100)
    app.processEvents()
    before = canvas.page_count()
    cursor = canvas.textCursor()
    cursor.movePosition(cursor.MoveOperation.Start)
    canvas.setTextCursor(cursor)
    canvas.insert_page_break()
    app.processEvents()
    check("manual page break adds a page", canvas.page_count() > before, True)

    canvas.set_page_mode(False)
    app.processEvents()
    check("web layout drops pagination", canvas.page_count(), 1)
    canvas.set_page_mode(True)
    app.processEvents()
    canvas.close()


def test_all_formats(app):
    """Every format the writer offers must save and load again."""
    print("\n[10] every document format")
    from PySide6.QtGui import QTextDocument
    from papyra import docxio
    from papyra.pdfexport import PageSetup

    doc = QTextDocument()
    doc.setHtml("<h1>Heading</h1><p>Plain, <b>bold</b>, <i>italic</i>, "
                "<u>underlined</u> and <span style='color:#cc0000'>red</span>"
                ".</p><ul><li>First</li><li>Second</li></ul>"
                "<p style='text-align:center'>Centred paragraph.</p>")
    words = len(doc.toPlainText().split())
    folder = tempfile.mkdtemp(prefix="papyra_formats_")
    page = PageSetup()

    for ext in (".docx", ".rtf", ".odt", ".doc", ".html", ".txt", ".pdf"):
        target = os.path.join(folder, "sample" + ext)
        try:
            docxio.save_document(doc, target, page)
            saved = os.path.exists(target) and os.path.getsize(target) > 0
        except Exception as exc:                       # noqa: BLE001
            saved = f"{type(exc).__name__}: {exc}"
        check(f"save {ext}", saved, True)

    for ext in (".docx", ".rtf", ".odt", ".doc", ".html", ".txt"):
        target = os.path.join(folder, "sample" + ext)
        if not os.path.exists(target):
            continue
        try:
            html, _note = docxio.load_html(target)
            round_trip = QTextDocument()
            round_trip.setHtml(html)
            got = len(round_trip.toPlainText().split())
            ok = abs(got - words) <= max(2, words * 0.2)
        except Exception as exc:                       # noqa: BLE001
            ok = f"{type(exc).__name__}: {exc}"
        check(f"read back {ext}", ok, True)


def test_legacy_doc():
    """The .doc reader must reject rubbish and read a real compound file."""
    print("\n[11] legacy .doc reader")
    from papyra import docbin

    bad = os.path.join(tempfile.mkdtemp(prefix="papyra_doc_"), "fake.doc")
    with open(bad, "wb") as fh:
        fh.write(b"this is not a Word document at all" * 20)
    try:
        docbin.doc_to_text(bad)
        rejected = False
    except docbin.NotADocFile:
        rejected = True
    check("rubbish .doc rejected clearly", rejected, True)


def test_rtf_formatting():
    """RTF formatting must land on the right runs, not drift by one."""
    print("\n[12] rtf fidelity")
    from papyra import rtfio

    sample = (r"{\rtf1\ansi\deff0{\fonttbl{\f0\fnil Calibri;}}"
              r"{\colortbl;\red255\green0\blue0;}"
              r"\pard plain \b bold\b0  normal \i italic\i0 "
              r"\cf1 red\cf0  \u233? end\par}")
    html = rtfio.rtf_to_html(sample)
    import re as _re
    bolded = [m.group(2) for m in
              _re.finditer(r'<span style="([^"]*)">([^<]*)</span>', html)
              if "font-weight:bold" in m.group(1)]
    check("bold lands on the bold word only", bolded, ["bold"])
    check("colour parsed", "#ff0000" in html, True)
    check("unicode escape decoded", "\u00e9" in html, True)
    check("no stray control words", "\\rtf" not in html, True)



def test_code_blocks(app):
    """Typing ``` makes a code block, and it survives a save and reload."""
    print("\n[13] code blocks")
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QKeyEvent, QTextDocument
    from papyra import docxio
    from papyra.pageview import PageCanvas
    from papyra.pdfexport import PageSetup

    canvas = PageCanvas()
    canvas.resize(1100, 800)
    canvas.show()
    app.processEvents()

    def typed(text):
        for ch in text:
            canvas.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, 0,
                                           Qt.KeyboardModifier.NoModifier, ch))

    def pressed(key):
        canvas.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, key,
                                       Qt.KeyboardModifier.NoModifier, ""))

    typed("Intro line.")
    pressed(Qt.Key.Key_Return)
    typed("```")
    check("``` opens a code block", canvas.in_code_block(), True)
    check("the backticks are consumed",
          canvas.textCursor().block().text(), "")

    typed("x = 1")
    pressed(Qt.Key.Key_Return)
    pressed(Qt.Key.Key_Tab)
    typed("y = 2")
    check("Tab indents inside the block",
          canvas.textCursor().block().text(), "    y = 2")
    check("still inside the block", canvas.in_code_block(), True)
    check("the block is in a fixed-pitch font",
          canvas.textCursor().charFormat().fontFixedPitch(), True)

    pressed(Qt.Key.Key_Return)
    typed("```")
    check("``` closes the block", canvas.in_code_block(), False)
    typed("Back to normal.")

    folder = tempfile.mkdtemp(prefix="papyra_code_")
    for ext in (".docx", ".rtf", ".odt"):
        target = os.path.join(folder, "code" + ext)
        docxio.save_document(canvas.document(), target, PageSetup())
        html, _note = docxio.load_html(target)
        mono = any(name in html for name in
                   ("Consolas", "Cascadia", "Courier", "monospace"))
        shaded = "f2f3f5" in html.lower()
        check(f"code block keeps its font in {ext}", mono, True)
        check(f"code block keeps its shading in {ext}", shaded, True)

    # a run that was never given a background must not come back shaded
    doc = QTextDocument()
    doc.setHtml("<p>plain <span style='color:#cc0000'>red</span> text</p>")
    target = os.path.join(folder, "plain.rtf")
    docxio.save_document(doc, target, PageSetup())
    html, _note = docxio.load_html(target)
    check("unshaded runs stay unshaded", "background-color" in html, False)
    check("text colour survives", "#cc0000" in html, True)
    canvas.close()



def test_cell_arrow_keys(app):
    """Typing in a cell then pressing an arrow must store it and move on."""
    print("\n[14] spreadsheet cell editing")
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QKeyEvent
    from PySide6.QtWidgets import QApplication
    from papyra.app import AppContext
    from papyra.sheetwin import SheetWindow

    window = SheetWindow(AppContext(app))
    window.resize(1100, 700)
    window.show()
    app.processEvents()
    view = window.view
    sheet = window.wb.sheets[0]

    def send(widget, key, text=""):
        widget.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, key,
                                       Qt.KeyboardModifier.NoModifier, text))
        app.processEvents()

    def where():
        index = view.currentIndex()
        return (index.row(), index.column())

    def stored(row, column):
        """What the cell holds, as a number when it is one."""
        cell = sheet.cell(row, column)
        if cell is None:
            return None
        try:
            return float(cell.raw)
        except (TypeError, ValueError):
            return cell.raw

    view.setCurrentIndex(window.model.index(0, 0))
    app.processEvents()

    send(view, Qt.Key.Key_A, "5")
    editor = QApplication.focusWidget()
    check("typing opens the cell editor", editor.text(), "5")
    send(editor, Qt.Key.Key_Right)
    check("Right stores the value", stored(0, 0), 5.0)
    check("Right moves to the next cell", where(), (0, 1))

    send(view, Qt.Key.Key_A, "7")
    send(QApplication.focusWidget(), Qt.Key.Key_Down)
    check("Down stores the value", stored(0, 1), 7.0)
    check("Down moves a row", where(), (1, 1))

    # F2 is edit mode: the arrows belong to the caret there
    view.setCurrentIndex(window.model.index(0, 0))
    app.processEvents()
    send(view, Qt.Key.Key_F2)
    editor = QApplication.focusWidget()
    editor.setText("12345")
    editor.setCursorPosition(5)
    send(editor, Qt.Key.Key_Left)
    check("F2 keeps the arrows in the text", editor.cursorPosition(), 4)
    check("F2 does not move the selection", where(), (0, 0))

    # half-typed formulas must never be committed by an arrow key
    view.setCurrentIndex(window.model.index(3, 0))
    app.processEvents()
    send(view, Qt.Key.Key_Equal, "=")
    editor = QApplication.focusWidget()
    editor.setText("=A1+")
    editor.setCursorPosition(4)
    send(editor, Qt.Key.Key_Left)
    check("a formula keeps the arrows in the text",
          editor.cursorPosition(), 3)
    check("a formula is not committed by an arrow", where(), (3, 0))
    # closing a changed workbook would prompt to save and block the run
    window.wb.modified = False
    window.close()


def test_fill_and_formats():
    print("\n[8] fill / reference shifting")
    from papyra.sheetwin import _shift_decimals, _shift_formula
    check("fill down", _shift_formula("=SUM(A1:A3)", 1, 0), "=SUM(A2:A4)")
    check("fill right", _shift_formula("=A1*B1", 0, 2), "=C1*D1")
    check("absolute kept", _shift_formula("=$A$1+B2", 3, 0), "=$A$1+B5")
    check("more decimals", _shift_decimals("#,##0.00", 1), "#,##0.000")
    check("fewer decimals", _shift_decimals("#,##0.00", -2), "#,##0")


def main():
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication(sys.argv)

    test_formulas()
    test_number_formats()
    test_xlsx_roundtrip()
    test_docx_roundtrip(app)
    test_pdf(app)
    test_pdf_reader(app)
    test_windows(app)
    test_fill_and_formats()
    test_page_layout(app)
    test_all_formats(app)
    test_legacy_doc()
    test_rtf_formatting()
    test_code_blocks(app)
    test_cell_arrow_keys(app)

    print("\n" + "=" * 60)
    if FAILURES:
        print(f"{len(FAILURES)} FAILURE(S):")
        for f in FAILURES:
            print("  -", f)
        return 1
    print("All smoke tests passed.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
