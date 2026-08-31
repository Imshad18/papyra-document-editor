"""Document I/O: .docx <-> HTML (for QTextDocument), plus .doc, .rtf,
.odt, .txt and .html entry points."""
from __future__ import annotations

import base64
import html
import os
import re
import tempfile

DOCX_EXT = {".docx", ".docm", ".dotx"}
DOC_EXT = {".doc", ".dot", ".rtf", ".odt"}
TEXT_EXT = {".txt", ".md", ".log"}
HTML_EXT = {".htm", ".html"}
ALL_DOC_EXT = DOCX_EXT | DOC_EXT | TEXT_EXT | HTML_EXT

EMU_PER_INCH = 914400
_HEADING_SIZES = {1: 20, 2: 16, 3: 14, 4: 12, 5: 11, 6: 11}


# ==========================================================================
# docx -> html
# ==========================================================================
def docx_to_html(path: str) -> str:
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    document = docx.Document(path)
    media_dir = tempfile.mkdtemp(prefix="papyra_img_")
    body = []
    for block in _iter_block_items(document, Paragraph, Table):
        if isinstance(block, Paragraph):
            body.append(_para_to_html(block, document, media_dir))
        else:
            body.append(_table_to_html(block, document, media_dir))
    sec = document.sections[0] if document.sections else None
    margin = "1in"
    if sec is not None and sec.left_margin is not None:
        margin = f"{sec.left_margin / EMU_PER_INCH:.2f}in"
    return (
        "<html><head><meta charset='utf-8'></head>"
        f"<body style=\"font-family:Calibri;font-size:11pt;margin:{margin}\">"
        + "".join(body) + "</body></html>"
    )


def _iter_block_items(document, Paragraph, Table):
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    parent = document.element.body
    for child in parent.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, document)
        elif isinstance(child, CT_Tbl):
            yield Table(child, document)


_ALIGN_MAP = {0: "left", 1: "center", 2: "right", 3: "justify"}


def _para_to_html(para, document, media_dir) -> str:
    pf = para.paragraph_format
    style_name = (para.style.name or "") if para.style is not None else ""
    heading = 0
    m = re.match(r"Heading (\d)", style_name)
    if m:
        heading = int(m.group(1))
    elif style_name == "Title":
        heading = 1

    css = []
    align = _ALIGN_MAP.get(int(pf.alignment) if pf.alignment is not None else -1)
    if align:
        css.append(f"text-align:{align}")
    if pf.left_indent:
        css.append(f"margin-left:{pf.left_indent / EMU_PER_INCH:.2f}in")
    if pf.first_line_indent and pf.first_line_indent > 0:
        css.append(f"text-indent:{pf.first_line_indent / EMU_PER_INCH:.2f}in")
    if pf.space_before:
        css.append(f"margin-top:{pf.space_before.pt:.0f}pt")
    if pf.space_after:
        css.append(f"margin-bottom:{pf.space_after.pt:.0f}pt")
    if pf.line_spacing and isinstance(pf.line_spacing, float):
        css.append(f"line-height:{pf.line_spacing * 100:.0f}%")

    inner = _para_inner_html(para, document, media_dir)
    if not inner.strip():
        inner = "<br>"

    list_kind = _list_kind(para, style_name)
    style_attr = f' style="{";".join(css)}"' if css else ""
    if heading:
        size = _HEADING_SIZES.get(heading, 11)
        return (f'<h{heading}{style_attr or ""}>'
                f'<span style="font-size:{size}pt">{inner}</span></h{heading}>')
    if list_kind:
        tag = "ul" if list_kind == "bullet" else "ol"
        return f"<{tag}><li{style_attr}>{inner}</li></{tag}>"
    return f"<p{style_attr}>{inner}</p>"


def _list_kind(para, style_name):
    try:
        numpr = para._p.pPr.numPr if para._p.pPr is not None else None
    except AttributeError:
        numpr = None
    if numpr is None and "List" not in style_name:
        return None
    lowered = style_name.lower()
    if "number" in lowered:
        return "number"
    if "bullet" in lowered or numpr is not None:
        return "bullet"
    return "bullet"


def _run_to_html(run, document, media_dir) -> str:
    img = _run_image_html(run, document, media_dir)
    if img:
        return img
    text = html.escape(run.text or "").replace("\n", "<br>").replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
    if not text:
        return ""
    css = []
    f = run.font
    if run.bold:
        css.append("font-weight:bold")
    if run.italic:
        css.append("font-style:italic")
    deco = []
    if run.underline:
        deco.append("underline")
    if f.strike:
        deco.append("line-through")
    if deco:
        css.append("text-decoration:" + " ".join(deco))
    if f.name:
        css.append(f"font-family:'{f.name}'")
    if f.size:
        css.append(f"font-size:{f.size.pt:.0f}pt")
    try:
        if f.color is not None and f.color.rgb is not None:
            css.append(f"color:#{f.color.rgb}")
    except (AttributeError, ValueError):
        pass
    try:
        if f.highlight_color is not None:
            css.append(f"background-color:{_highlight_hex(str(f.highlight_color))}")
    except AttributeError:
        pass
    if f.subscript:
        text = f"<sub>{text}</sub>"
    if f.superscript:
        text = f"<sup>{text}</sup>"
    return f'<span style="{";".join(css)}">{text}</span>' if css else text


_HIGHLIGHTS = {
    "YELLOW": "#ffff00", "BRIGHT_GREEN": "#00ff00", "TURQUOISE": "#00ffff",
    "PINK": "#ff00ff", "BLUE": "#0000ff", "RED": "#ff0000", "DARK_BLUE": "#000080",
    "TEAL": "#008080", "GREEN": "#008000", "VIOLET": "#800080", "DARK_RED": "#800000",
    "DARK_YELLOW": "#808000", "GRAY_25": "#c0c0c0", "GRAY_50": "#808080",
}


def _highlight_hex(name: str) -> str:
    key = name.split(".")[-1].split(" ")[0].upper()
    return _HIGHLIGHTS.get(key, "#ffff00")


def _run_image_html(run, document, media_dir) -> str:
    blips = run._element.findall(
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")
    if not blips:
        return ""
    out = []
    for blip in blips:
        rid = blip.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if not rid:
            continue
        try:
            part = document.part.related_parts[rid]
        except KeyError:
            continue
        ext = os.path.splitext(part.partname)[1] or ".png"
        fname = os.path.join(media_dir, f"img_{abs(hash(rid))}{ext}")
        if not os.path.exists(fname):
            with open(fname, "wb") as fh:
                fh.write(part.blob)
        width = ""
        ext_el = run._element.find(
            ".//{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
        if ext_el is not None:
            cx = ext_el.get("cx")
            if cx:
                width = f' width="{int(int(cx) / EMU_PER_INCH * 96)}"'
        out.append(f'<img src="{_file_url(fname)}"{width}>')
    return "".join(out)


def _file_url(path: str) -> str:
    return "file:///" + os.path.abspath(path).replace("\\", "/").lstrip("/")


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def _para_inner_html(para, document, media_dir) -> str:
    """Walk the paragraph's children in document order so hyperlinks stay in
    place relative to the surrounding runs."""
    from docx.text.run import Run

    out = []
    for child in para._p.iterchildren():
        tag = child.tag
        if tag == f"{W_NS}r":
            out.append(_run_to_html(Run(child, para), document, media_dir))
        elif tag == f"{W_NS}hyperlink":
            rid = child.get(f"{R_NS}id")
            target = ""
            if rid:
                try:
                    target = document.part.rels[rid].target_ref
                except KeyError:
                    target = ""
            inner = "".join(
                _run_to_html(Run(r, para), document, media_dir)
                for r in child.findall(f"{W_NS}r"))
            if inner:
                if target:
                    out.append(f'<a href="{html.escape(target)}">{inner}</a>')
                else:
                    out.append(inner)
        elif tag == f"{W_NS}br":
            out.append("<br>")
    return "".join(out)


def _hyperlinks_html(para, document, media_dir) -> str:
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    rns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    out = []
    for link in para._p.findall(f"{ns}hyperlink"):
        rid = link.get(f"{rns}id")
        target = ""
        if rid:
            try:
                target = document.part.rels[rid].target_ref
            except KeyError:
                target = ""
        text = "".join(t.text or "" for t in link.iter(f"{ns}t"))
        if text:
            out.append(f'<a href="{html.escape(target)}">{html.escape(text)}</a>')
    return "".join(out)


def _table_to_html(table, document, media_dir) -> str:
    from docx.text.paragraph import Paragraph
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            inner = "".join(
                _para_to_html(Paragraph(p._p, cell), document, media_dir)
                for p in cell.paragraphs) or "<p></p>"
            shade = _cell_shading(cell)
            style = "border:1px solid #999;padding:4px;vertical-align:top"
            if shade:
                style += f";background-color:{shade}"
            cells.append(f'<td style="{style}">{inner}</td>')
        rows.append("<tr>" + "".join(cells) + "</tr>")
    return ('<table border="1" cellspacing="0" cellpadding="4" '
            'style="border-collapse:collapse;width:100%">'
            + "".join(rows) + "</table><p></p>")


def _cell_shading(cell) -> str:
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    tcpr = cell._tc.find(f"{ns}tcPr")
    if tcpr is None:
        return ""
    shd = tcpr.find(f"{ns}shd")
    if shd is None:
        return ""
    fill = shd.get(f"{ns}fill")
    if fill and re.fullmatch(r"[0-9A-Fa-f]{6}", fill):
        return f"#{fill}"
    return ""


# ==========================================================================
# html (QTextDocument) -> docx
# ==========================================================================
def qdocument_to_docx(qdoc, path: str, page=None):
    """Write a QTextDocument to a .docx file, preserving the formatting the
    editor exposes: runs, paragraph alignment/indent, lists, tables, images."""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Inches, Pt, RGBColor
    from PySide6.QtGui import QTextBlock, QTextTable

    out = docx.Document()
    if page is not None:
        sec = out.sections[0]
        sec.page_width = Inches(page.width_in)
        sec.page_height = Inches(page.height_in)
        sec.left_margin = Inches(page.margin_left)
        sec.right_margin = Inches(page.margin_right)
        sec.top_margin = Inches(page.margin_top)
        sec.bottom_margin = Inches(page.margin_bottom)

    align_map = {
        1: WD_ALIGN_PARAGRAPH.LEFT, 2: WD_ALIGN_PARAGRAPH.RIGHT,
        4: WD_ALIGN_PARAGRAPH.CENTER, 8: WD_ALIGN_PARAGRAPH.JUSTIFY,
    }

    def emit_block(block, container):
        bf = block.blockFormat()
        level = bf.headingLevel() if hasattr(bf, "headingLevel") else 0
        lst = block.textList()
        style = None
        if level:
            style = f"Heading {min(level, 9)}"
        elif lst is not None:
            fmt_style = lst.format().style()
            style = "List Number" if fmt_style in (-4, -5, -6, -7) else "List Bullet"
        para = container.add_paragraph(style=style) if style else container.add_paragraph()
        a = int(bf.alignment()) & 0x0F
        if a in align_map:
            para.alignment = align_map[a]
        if bf.indent():
            para.paragraph_format.left_indent = Inches(0.5 * bf.indent())
        elif bf.leftMargin():
            para.paragraph_format.left_indent = Pt(bf.leftMargin() * 0.75)
        if bf.textIndent():
            para.paragraph_format.first_line_indent = Pt(bf.textIndent() * 0.75)
        if bf.topMargin():
            para.paragraph_format.space_before = Pt(bf.topMargin() * 0.75)
        if bf.bottomMargin():
            para.paragraph_format.space_after = Pt(bf.bottomMargin() * 0.75)
        if bf.lineHeightType() == 1 and bf.lineHeight():
            para.paragraph_format.line_spacing = bf.lineHeight() / 100.0

        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                cf = frag.charFormat()
                if cf.isImageFormat():
                    _add_image(out, para, cf.toImageFormat(), qdoc)
                else:
                    _add_run(para, frag.text(), cf, Pt, RGBColor)
            it += 1
        if not block.text() and block.begin().atEnd() and style is None:
            pass
        return para

    def walk(frame, container):
        it = frame.begin()
        while not it.atEnd():
            child = it.currentFrame()
            block = it.currentBlock()
            if isinstance(child, QTextTable):
                _emit_table(out, child, container, emit_block)
            elif child is not None:
                walk(child, container)
            elif block.isValid():
                emit_block(block, container)
            it += 1

    walk(qdoc.rootFrame(), out)
    out.save(path)


def _add_run(para, text, cf, Pt, RGBColor):
    if not text:
        return
    parts = text.replace("\u2029", "").split("\u2028")
    run = para.add_run(parts[0])
    for extra in parts[1:]:
        run.add_break()
        run.add_text(extra)
    f = run.font
    if cf.fontWeight() >= 700:
        run.bold = True
    if cf.fontItalic():
        run.italic = True
    if cf.fontUnderline():
        run.underline = True
    if cf.fontStrikeOut():
        f.strike = True
    name = _family_of(cf)
    if name:
        f.name = name
    if cf.fontPointSize():
        f.size = Pt(cf.fontPointSize())
    col = cf.foreground().color()
    if col.isValid() and col.name() != "#000000" and cf.foreground().style() != 0:
        f.color.rgb = RGBColor(col.red(), col.green(), col.blue())
    va = cf.verticalAlignment()
    if va == 1:
        f.superscript = True
    elif va == 2:
        f.subscript = True
    bg = cf.background().color()
    if cf.background().style() != 0 and bg.isValid() and bg.name().lower() not in ("#ffffff",):
        _shade_run(run, bg.name().lstrip("#").upper())


def _family_of(cf) -> str:
    """QTextCharFormat.fontFamily() is deprecated and unsafe in Qt 6, so read
    the families list and fall back to the resolved font."""
    fam = cf.fontFamilies()
    if isinstance(fam, (list, tuple)) and fam:
        return str(fam[0])
    if isinstance(fam, str) and fam:
        return fam
    try:
        return cf.font().family()
    except Exception:
        return ""


def _shade_run(run, hexcolor):
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    rpr = run._element.get_or_add_rPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    rpr.append(shd)




def _add_image(out_doc, para, img_fmt, qdoc):
    """Insert an image fragment into the docx, resolving the QTextDocument
    resource back to bytes."""
    import io
    from docx.shared import Inches
    from PySide6.QtCore import QUrl
    from PySide6.QtGui import QImage, QTextDocument

    name = img_fmt.name()
    data = None
    if name.startswith("file:///") or os.path.exists(name.replace("file:///", "")):
        path = name.replace("file:///", "")
        if os.path.exists(path):
            with open(path, "rb") as fh:
                data = fh.read()
    if data is None:
        res = qdoc.resource(QTextDocument.ImageResource, QUrl(name))
        img = QImage(res) if not isinstance(res, QImage) else res
        if isinstance(res, (bytes, bytearray)):
            data = bytes(res)
        elif img is not None and not img.isNull():
            buf = io.BytesIO()
            tmp = tempfile.mktemp(suffix=".png")
            img.save(tmp, "PNG")
            with open(tmp, "rb") as fh:
                data = fh.read()
            try:
                os.remove(tmp)
            except OSError:
                pass
    if not data:
        return
    stream = __import__("io").BytesIO(data)
    width = img_fmt.width()
    try:
        if width:
            para.add_run().add_picture(stream, width=Inches(width / 96.0))
        else:
            para.add_run().add_picture(stream)
    except Exception:
        pass


def _emit_table(out_doc, qtable, container, emit_block):
    rows = qtable.rows()
    cols = qtable.columns()
    table = container.add_table(rows=rows, cols=cols)
    table.style = "Table Grid"
    for r in range(rows):
        for c in range(cols):
            qcell = qtable.cellAt(r, c)
            docx_cell = table.cell(r, c)
            # add_table() seeds each cell with one empty paragraph
            first = True
            it = qcell.begin()
            while not it.atEnd():
                blk = it.currentBlock()
                if blk.isValid():
                    para = emit_block(blk, docx_cell)
                    if first:
                        empty = docx_cell.paragraphs[0]
                        if empty is not para and not empty.text:
                            empty._p.getparent().remove(empty._p)
                        first = False
                it += 1
            bg = qcell.format().background().color()
            if qcell.format().background().style() != 0 and bg.isValid():
                _shade_cell(docx_cell, bg.name().lstrip("#").upper())


def _shade_cell(cell, hexcolor):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexcolor)
    tcpr.append(shd)


# ==========================================================================
# entry points
# ==========================================================================
def load_html(path: str) -> tuple[str, str]:
    """Return (html, note) for any supported document format."""
    ext = os.path.splitext(path)[1].lower()
    if ext in DOCX_EXT:
        return docx_to_html(path), ""
    if ext in TEXT_EXT:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            text = fh.read()
        body = "".join(f"<p>{html.escape(line) or '<br>'}</p>"
                       for line in text.splitlines()) or "<p></p>"
        return ("<html><body style=\"font-family:Consolas;font-size:11pt\">"
                + body + "</body></html>", "")
    if ext in HTML_EXT:
        with open(path, "r", encoding="utf-8", errors="replace") as fh:
            return fh.read(), ""
    if ext in DOC_EXT:
        from .comio import ConversionUnavailable, convert_legacy
        try:
            tmp = convert_legacy(path, ".docx")
            try:
                return docx_to_html(tmp), ""
            finally:
                try:
                    os.remove(tmp)
                except OSError:
                    pass
        except ConversionUnavailable:
            from .comio import extract_doc_text
            text = extract_doc_text(path)
            if not text.strip():
                raise
            body = "".join(f"<p>{html.escape(line) or '<br>'}</p>"
                           for line in text.splitlines())
            return ("<html><body>" + body + "</body></html>",
                    "Opened in recovery mode: only plain text could be read from "
                    "this legacy .doc file. Install LibreOffice (free) "
                    "for full fidelity, or save this file as .docx.")
    raise ValueError(f"Unsupported document format: {ext}")


def save_document(qdoc, path: str, page=None):
    ext = os.path.splitext(path)[1].lower()
    if ext in DOCX_EXT:
        qdocument_to_docx(qdoc, path, page)
    elif ext in TEXT_EXT:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(qdoc.toPlainText())
    elif ext in HTML_EXT:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(qdoc.toHtml())
    elif ext in DOC_EXT:
        from .comio import _temp_path, convert_legacy
        import shutil
        tmp = _temp_path(".docx")
        qdocument_to_docx(qdoc, tmp, page)
        try:
            produced = convert_legacy(tmp, ext)
            shutil.move(produced, path)
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
    else:
        raise ValueError(f"Unsupported document format: {ext}")
