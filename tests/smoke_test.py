"""Headless smoke test: formula engine, file round-trips, PDF export and both
windows.  Run with:  python tests/smoke_test.py
"""
import os
import sys
import tempfile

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


def test_windows(app):
    print("\n[6] windows construct")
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


def test_fill_and_formats():
    print("\n[7] fill / reference shifting")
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
    test_windows(app)
    test_fill_and_formats()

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
