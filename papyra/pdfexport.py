"""PDF export and printing, built on Qt's own PDF writer.

No external converter is needed - text documents print their QTextDocument
directly, and workbooks are rendered to an HTML table first.
"""
from __future__ import annotations

import os
from dataclasses import dataclass

from PySide6.QtCore import QMarginsF, QSizeF, Qt
from PySide6.QtGui import QPageLayout, QPageSize, QTextDocument
from PySide6.QtPrintSupport import QPrinter

PAGE_SIZES = {
    "A4": QPageSize.PageSizeId.A4,
    "Letter": QPageSize.PageSizeId.Letter,
    "Legal": QPageSize.PageSizeId.Legal,
    "A3": QPageSize.PageSizeId.A3,
    "A5": QPageSize.PageSizeId.A5,
    "Tabloid": QPageSize.PageSizeId.Tabloid,
    "Executive": QPageSize.PageSizeId.Executive,
}

PAGE_DIMENSIONS_IN = {
    "A4": (8.27, 11.69), "Letter": (8.5, 11.0), "Legal": (8.5, 14.0),
    "A3": (11.69, 16.54), "A5": (5.83, 8.27), "Tabloid": (11.0, 17.0),
    "Executive": (7.25, 10.5),
}


@dataclass
class PageSetup:
    size: str = "A4"
    landscape: bool = False
    margin_left: float = 1.0
    margin_right: float = 1.0
    margin_top: float = 1.0
    margin_bottom: float = 1.0
    header: str = ""
    footer: str = ""
    show_page_numbers: bool = False
    fit_to_width: bool = False
    repeat_header_row: bool = False

    @property
    def width_in(self):
        w, h = PAGE_DIMENSIONS_IN.get(self.size, (8.27, 11.69))
        return h if self.landscape else w

    @property
    def height_in(self):
        w, h = PAGE_DIMENSIONS_IN.get(self.size, (8.27, 11.69))
        return w if self.landscape else h

    @property
    def content_width_in(self):
        return max(1.0, self.width_in - self.margin_left - self.margin_right)


def configure_printer(printer: QPrinter, page: PageSetup):
    layout = QPageLayout()
    layout.setPageSize(QPageSize(PAGE_SIZES.get(page.size, QPageSize.PageSizeId.A4)))
    layout.setOrientation(QPageLayout.Orientation.Landscape if page.landscape
                          else QPageLayout.Orientation.Portrait)
    layout.setUnits(QPageLayout.Unit.Inch)
    layout.setMargins(QMarginsF(page.margin_left, page.margin_top,
                                page.margin_right, page.margin_bottom))
    printer.setPageLayout(layout)


def make_pdf_printer(path: str, page: PageSetup) -> QPrinter:
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(os.path.abspath(path))
    configure_printer(printer, page)
    return printer


def export_qdocument_pdf(qdoc: QTextDocument, path: str, page: PageSetup,
                         title: str = ""):
    printer = make_pdf_printer(path, page)
    doc = qdoc.clone()
    _apply_page_geometry(doc, printer, page)
    if page.header or page.footer or page.show_page_numbers:
        _print_with_decorations(doc, printer, page, title)
    else:
        doc.print_(printer)
    return path


def print_qdocument(qdoc: QTextDocument, printer: QPrinter, page: PageSetup,
                    title: str = ""):
    doc = qdoc.clone()
    _apply_page_geometry(doc, printer, page)
    if page.header or page.footer or page.show_page_numbers:
        _print_with_decorations(doc, printer, page, title)
    else:
        doc.print_(printer)


def _apply_page_geometry(doc: QTextDocument, printer: QPrinter, page: PageSetup):
    rect = printer.pageRect(QPrinter.Unit.Point)
    doc.setPageSize(QSizeF(rect.width(), rect.height()))
    doc.setDocumentMargin(0)


def _print_with_decorations(doc: QTextDocument, printer: QPrinter,
                            page: PageSetup, title: str):
    """Paint the document page by page so headers/footers can be drawn."""
    from PySide6.QtGui import QFont, QPainter

    painter = QPainter()
    if not painter.begin(printer):
        doc.print_(printer)
        return
    try:
        page_rect = printer.pageRect(QPrinter.Unit.DevicePixel)
        dpi = printer.resolution()
        band = dpi * 0.35            # space reserved for header/footer text
        header_h = band if (page.header or title and False) else 0
        footer_h = band if (page.footer or page.show_page_numbers) else 0
        body_h = page_rect.height() - header_h - footer_h

        doc.setPageSize(QSizeF(page_rect.width(), body_h))
        total = doc.pageCount()
        small = QFont("Calibri", 8)

        for i in range(total):
            if i:
                printer.newPage()
            painter.save()
            painter.translate(0, header_h)
            painter.setClipRect(0, 0, page_rect.width(), body_h)
            painter.translate(0, -i * body_h)
            doc.drawContents(painter)
            painter.restore()

            painter.setFont(small)
            if page.header:
                painter.drawText(0, 0, int(page_rect.width()), int(band),
                                 int(Qt.AlignmentFlag.AlignCenter),
                                 _expand(page.header, i + 1, total, title))
            if page.footer or page.show_page_numbers:
                text = _expand(page.footer, i + 1, total, title)
                if page.show_page_numbers and "{page}" not in page.footer:
                    text = (text + "   " if text else "") + f"Page {i + 1} of {total}"
                painter.drawText(0, int(page_rect.height() - band),
                                 int(page_rect.width()), int(band),
                                 int(Qt.AlignmentFlag.AlignCenter), text)
    finally:
        painter.end()


def _expand(template: str, page_no: int, total: int, title: str) -> str:
    import datetime
    return (template.replace("{page}", str(page_no))
            .replace("{pages}", str(total))
            .replace("{title}", title)
            .replace("{date}", datetime.date.today().isoformat()))


def export_workbook_pdf(wb, path: str, page: PageSetup, sheets=None,
                        selection=None, with_headers=False):
    """Render one or more sheets to a PDF."""
    from .xlsxio import sheet_to_html

    targets = sheets if sheets is not None else [wb.active]
    blocks = []
    for idx in targets:
        sh = wb.sheets[idx]
        if selection and len(targets) == 1:
            r1, c1, r2, c2 = selection
        else:
            ur = sh.used_range()
            r1, c1, r2, c2 = 0, 0, ur[2], ur[3]
        title = f'<h3 style="font-family:Calibri">{sh.name}</h3>' if len(targets) > 1 else ""
        blocks.append(title + sheet_to_html(wb, sh, r1, c1, r2, c2, with_headers))
    body = '<div style="page-break-after:always">' + \
           '</div><div style="page-break-after:always">'.join(blocks) + "</div>"

    doc = QTextDocument()
    doc.setDefaultStyleSheet("table{border-collapse:collapse}")
    doc.setHtml(f"<html><body>{body}</body></html>")

    printer = make_pdf_printer(path, page)
    if page.fit_to_width:
        _fit_document(doc, printer)
    export_from_document(doc, printer, page, os.path.basename(path))
    return path


def export_from_document(doc: QTextDocument, printer: QPrinter,
                         page: PageSetup, title: str):
    _apply_page_geometry(doc, printer, page)
    if page.header or page.footer or page.show_page_numbers:
        _print_with_decorations(doc, printer, page, title)
    else:
        doc.print_(printer)


def _fit_document(doc: QTextDocument, printer: QPrinter):
    """Shrink the base font until the widest line fits the printable width."""
    rect = printer.pageRect(QPrinter.Unit.Point)
    font = doc.defaultFont()
    for _ in range(12):
        doc.setPageSize(QSizeF(rect.width(), rect.height()))
        if doc.idealWidth() <= rect.width() or font.pointSizeF() <= 5:
            break
        font.setPointSizeF(max(5.0, font.pointSizeF() - 0.5))
        doc.setDefaultFont(font)
