"""Document I/O: .docx <-> HTML (for QTextDocument), plus .doc, .rtf,
.odt, .txt and .html entry points."""
from __future__ import annotations

import base64
import html
import os
import re
import tempfile

DOCX_EXT = {".docx", ".docm", ".dotx", ".dotm"}
LEGACY_EXT = {".doc", ".dot", ".wps"}
RTF_EXT = {".rtf"}
ODT_EXT = {".odt", ".ott", ".fodt"}
TEXT_EXT = {".txt", ".md", ".markdown", ".log", ".csv", ".json", ".xml",
            ".ini", ".cfg", ".yml", ".yaml", ".py", ".js", ".c", ".h",
            ".cpp", ".java", ".sql", ".sh", ".bat", ".ps1"}
HTML_EXT = {".htm", ".html", ".xhtml", ".mht", ".mhtml"}
DOC_EXT = LEGACY_EXT | RTF_EXT | ODT_EXT          # kept for older callers
ALL_DOC_EXT = (DOCX_EXT | LEGACY_EXT | RTF_EXT | ODT_EXT | TEXT_EXT
               | HTML_EXT)

#: every format the writer can open, for file dialogs and associations
READ_EXT = sorted(ALL_DOC_EXT)
#: every format the writer can save to
WRITE_EXT = sorted(DOCX_EXT | RTF_EXT | ODT_EXT | TEXT_EXT | HTML_EXT
                   | LEGACY_EXT)

EMU_PER_INCH = 914400
LIST_MARK = "\x00LIST:"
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
    body = _merge_lists(body)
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
        kind, level = list_kind
        tag = "ul" if kind == "bullet" else "ol"
        # marked up so neighbouring items can be merged into a single list
        return f"{LIST_MARK}{tag}:{level}\x00<li{style_attr}>{inner}</li>"
    return f"<p{style_attr}>{inner}</p>"


def _merge_lists(blocks: list[str]) -> list[str]:
    """Join runs of list items so a bulleted list is one <ul>, not one per
    item - Word numbers a broken-up list from 1 again, which looked wrong."""
    out: list[str] = []
    open_stack: list[tuple[str, int]] = []

    def close_to(depth: int):
        while len(open_stack) > depth:
            tag, _ = open_stack.pop()
            out.append(f"</{tag}>")

    for block in blocks:
        if not block.startswith(LIST_MARK):
            close_to(0)
            out.append(block)
            continue
        header, item = block[len(LIST_MARK):].split("\x00", 1)
        tag, level = header.split(":", 1)
        level = int(level)
        # leaving a deeper level closes the lists we opened for it
        while len(open_stack) > level + 1:
            close_to(len(open_stack) - 1)
        # a bulleted list after a numbered one at the same depth starts anew
        if len(open_stack) == level + 1 and open_stack[-1][0] != tag:
            close_to(level)
        while len(open_stack) < level + 1:
            open_stack.append((tag, level))
            out.append(f"<{tag}>")
        out.append(item)
    close_to(0)
    return out


def _list_kind(para, style_name):
    """Return (kind, level) for a list paragraph, else None."""
    numpr = None
    try:
        if para._p.pPr is not None:
            numpr = para._p.pPr.numPr
    except AttributeError:
        numpr = None
    if numpr is None and "List" not in style_name:
        return None

    level = 0
    if numpr is not None:
        ilvl = numpr.find(f"{W_NS}ilvl")
        if ilvl is not None:
            try:
                level = max(0, min(8, int(ilvl.get(f"{W_NS}val") or 0)))
            except (TypeError, ValueError):
                level = 0

    lowered = style_name.lower()
    kind = "bullet"
    if "number" in lowered:
        kind = "number"
    elif numpr is not None:
        kind = _numbering_kind(para, numpr, kind)
    return kind, level


def _numbering_kind(para, numpr, default="bullet"):
    """Look the list's format up in numbering.xml so numbered lists that use
    the plain "List Paragraph" style still come out numbered."""
    try:
        num_id_el = numpr.find(f"{W_NS}numId")
        ilvl_el = numpr.find(f"{W_NS}ilvl")
        if num_id_el is None:
            return default
        num_id = int(num_id_el.get(f"{W_NS}val"))
        level = int(ilvl_el.get(f"{W_NS}val")) if ilvl_el is not None else 0
        numbering = para.part.numbering_part.element
        for num in numbering.findall(f"{W_NS}num"):
            if int(num.get(f"{W_NS}numId")) != num_id:
                continue
            abstract = num.find(f"{W_NS}abstractNumId")
            if abstract is None:
                break
            aid = abstract.get(f"{W_NS}val")
            for anum in numbering.findall(f"{W_NS}abstractNum"):
                if anum.get(f"{W_NS}abstractNumId") != aid:
                    continue
                for lvl in anum.findall(f"{W_NS}lvl"):
                    if int(lvl.get(f"{W_NS}ilvl") or 0) != level:
                        continue
                    fmt = lvl.find(f"{W_NS}numFmt")
                    value = fmt.get(f"{W_NS}val") if fmt is not None else ""
                    if value in ("bullet", "none"):
                        return "bullet"
                    if value:
                        return "number"
    except Exception:
        return default
    return default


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
    shade = _run_shading(run)
    if shade:
        css.append(f"background-color:{shade}")
    if f.subscript:
        text = f"<sub>{text}</sub>"
    if f.superscript:
        text = f"<sup>{text}</sup>"
    return f'<span style="{";".join(css)}">{text}</span>' if css else text


def _run_shading(run) -> str:
    """The run's w:shd fill, which is how Word stores a shaded run.

    python-docx exposes highlight_color but not shading, and shading is
    what a code block or any coloured run actually uses.
    """
    rpr = run._element.find(f"{W_NS}rPr")
    if rpr is None:
        return ""
    shd = rpr.find(f"{W_NS}shd")
    if shd is None:
        return ""
    fill = shd.get(f"{W_NS}fill") or ""
    if re.fullmatch(r"[0-9A-Fa-f]{6}", fill) and fill.lower() != "ffffff":
        return f"#{fill}"
    return ""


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
    from .rtfio import _has_background
    if _has_background(cf):
        _shade_run(run, cf.background().color().name().lstrip("#").upper())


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

    from PySide6.QtCore import QBuffer, QByteArray
    from PySide6.QtGui import QPixmap

    name = img_fmt.name()
    data = None
    local = name[8:] if name.startswith("file:///") else name
    if local and os.path.exists(local):
        with open(local, "rb") as fh:
            data = fh.read()

    if data is None:
        res = qdoc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
        image = None
        if isinstance(res, QImage):
            image = res
        elif isinstance(res, QPixmap):
            # Qt hands pixmaps back for pasted pictures; QImage(QPixmap)
            # is not a valid constructor and used to crash the save
            image = res.toImage()
        elif isinstance(res, (bytes, bytearray)):
            data = bytes(res)
        elif isinstance(res, QByteArray):
            data = bytes(res.data())
        elif res is not None:
            try:
                image = QImage(res)
            except TypeError:
                image = None
        if data is None and image is not None and not image.isNull():
            buffer = QBuffer()
            buffer.open(QBuffer.OpenModeFlag.ReadWrite)
            image.save(buffer, "PNG")
            data = bytes(buffer.data())
    if not data:
        return
    stream = io.BytesIO(data)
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
    """Return (html, note) for any supported document format.

    *note* is a short, user-facing remark about anything that could not be
    carried over - empty when the file came through intact.
    """
    ext = os.path.splitext(path)[1].lower()
    if not os.path.exists(path):
        raise FileNotFoundError(f"There is no file at {path}")
    if os.path.getsize(path) == 0:
        return _wrap_body("<p><br></p>"), "This file is empty."

    if ext in DOCX_EXT:
        return _load_docx(path)
    if ext in RTF_EXT:
        from . import rtfio
        with open(path, "rb") as fh:
            return rtfio.rtf_to_html(fh.read()), ""
    if ext in ODT_EXT:
        from . import odtio
        return odtio.odt_to_html(path), ""
    if ext in LEGACY_EXT:
        return _load_legacy(path)
    if ext in HTML_EXT:
        return _load_text_file(path, as_html=True), ""
    if ext in TEXT_EXT:
        return _load_text_file(path), ""

    # unknown extension: sniff the content rather than refuse outright
    return _load_by_content(path, ext)


def _wrap_body(body: str, font="Calibri", size="11pt") -> str:
    return ("<html><head><meta charset='utf-8'></head>"
            f"<body style=\"font-family:{font};font-size:{size}\">"
            + body + "</body></html>")


def _text_to_html(text: str, mono=False) -> str:
    body = "".join(f"<p>{html.escape(line) or '<br>'}</p>"
                   for line in text.splitlines()) or "<p><br></p>"
    return _wrap_body(body, "Consolas" if mono else "Calibri")


def _read_text(path: str) -> str:
    with open(path, "rb") as fh:
        raw = fh.read()
    for encoding in ("utf-8-sig", "utf-8", "utf-16", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", "replace")


def _load_text_file(path: str, as_html=False) -> str:
    text = _read_text(path)
    if as_html:
        return text
    mono = os.path.splitext(path)[1].lower() not in (".txt", ".md", ".log")
    return _text_to_html(text, mono=mono)


def _load_docx(path: str) -> tuple[str, str]:
    """Open a .docx.

    A file named .docx is not always a .docx. People rename text files,
    download half a file, or hand over a Word 97 document with the wrong
    extension. Work out what the bytes actually are and open that, rather
    than throwing python-docx's "Package not found" at the user.
    """
    import zipfile

    if not zipfile.is_zipfile(path):
        return _load_mislabelled(path)
    try:
        return docx_to_html(path), ""
    except Exception as exc:
        try:
            return _salvage_docx(path)
        except Exception:
            raise _friendly_docx_error(path, exc) from exc


def _load_mislabelled(path: str) -> tuple[str, str]:
    """A .docx that is not a zip: open whatever it really is."""
    name = os.path.basename(path)
    with open(path, "rb") as fh:
        head = fh.read(512)

    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        html_text, _note = _load_legacy(path)
        return (html_text,
                f"“{name}” is really a Word 97-2003 document with a "
                ".docx name. Opened it anyway - save it to store it properly.")
    if head[:5] == b"{\\rtf":
        from . import rtfio
        with open(path, "rb") as fh:
            return (rtfio.rtf_to_html(fh.read()),
                    f"“{name}” is really a Rich Text file with a "
                    ".docx name. Opened it anyway.")
    if head.lstrip()[:5].lower() in (b"<html", b"<!doc"):
        return (_load_text_file(path, as_html=True),
                f"“{name}” is really a web page with a .docx name. "
                "Opened it anyway.")
    if b"\x00" not in head:
        # plain text under a .docx name - just open it
        return (_load_text_file(path),
                f"“{name}” is a plain text file with a .docx name. "
                "Opened as text - use Save As to make it a real Word file.")

    raise ValueError(
        f"“{name}” is not a Word document.\n\n"
        "A .docx file is a zip archive, and this file is not one. It may "
        "have been renamed from another format, or only partly downloaded.")


def _salvage_docx(path: str) -> tuple[str, str]:
    """Pull the text straight out of word/document.xml.

    python-docx refuses files with unexpected parts or broken relationships;
    the body text is usually perfectly fine, so read it ourselves rather
    than tell the user their document cannot be opened.
    """
    import zipfile
    from xml.etree import ElementTree as ET

    with zipfile.ZipFile(path) as zf:
        name = "word/document.xml"
        if name not in zf.namelist():
            candidates = [n for n in zf.namelist()
                          if n.endswith("document.xml")]
            if not candidates:
                raise ValueError("no document part")
            name = candidates[0]
        xml = zf.read(name)

    root = ET.fromstring(xml)
    blocks = []
    for para in root.iter(f"{W_NS}p"):
        runs = []
        for node in para.iter():
            if node.tag == f"{W_NS}t":
                runs.append(html.escape(node.text or ""))
            elif node.tag == f"{W_NS}tab":
                runs.append("&nbsp;&nbsp;&nbsp;&nbsp;")
            elif node.tag in (f"{W_NS}br", f"{W_NS}cr"):
                runs.append("<br>")
        text = "".join(runs)
        style = para.find(f"{W_NS}pPr/{W_NS}pStyle")
        name_attr = style.get(f"{W_NS}val") if style is not None else ""
        m = re.match(r"Heading(\d)", name_attr or "")
        if m:
            blocks.append(f"<h{m.group(1)}>{text or '<br>'}</h{m.group(1)}>")
        else:
            blocks.append(f"<p>{text or '<br>'}</p>")
    if not blocks:
        raise ValueError("no paragraphs found")
    return (_wrap_body("".join(blocks)),
            "Recovered mode: this file's structure is damaged, so Papyra "
            "read the text directly. Pictures and formatting were not "
            "recovered - save it under a new name to repair it.")


def _load_legacy(path: str) -> tuple[str, str]:
    """Word 97-2003. Read it ourselves; only use a converter if one is
    genuinely installed and our own reader could not cope."""
    from . import docbin

    # a .doc is not always an OLE2 file: Word, WordPad and Papyra itself
    # all write Rich Text under the .doc name, so check before parsing
    with open(path, "rb") as fh:
        head = fh.read(8)
    if head[:5] == b"{\\rtf":
        from . import rtfio
        with open(path, "rb") as fh:
            return rtfio.rtf_to_html(fh.read()), ""
    if head[:4] == b"PK\x03\x04":
        return _load_docx(path)

    try:
        return (docbin.doc_to_html(path),
                "Opened a Word 97-2003 document. Text, paragraphs and layout "
                "are read directly; the original's character styling is not "
                "stored in a readable form. Save as .docx to keep edits.")
    except Exception as exc:
        from .comio import ConversionUnavailable, convert_legacy
        try:
            tmp = convert_legacy(path, ".docx")
        except ConversionUnavailable:
            raise ValueError(
                f"“{os.path.basename(path)}” could not be read: {exc}") from exc
        try:
            return docx_to_html(tmp), ""
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass


def _load_by_content(path: str, ext: str) -> tuple[str, str]:
    """Last resort for an unknown extension: work out what it really is."""
    import zipfile
    with open(path, "rb") as fh:
        head = fh.read(512)

    if head[:4] == b"PK\x03\x04" and zipfile.is_zipfile(path):
        names = set(zipfile.ZipFile(path).namelist())
        if "word/document.xml" in names:
            return _load_docx(path)
        if "content.xml" in names:
            from . import odtio
            return odtio.odt_to_html(path), ""
    if head[:5] == b"{\\rtf":
        from . import rtfio
        with open(path, "rb") as fh:
            return rtfio.rtf_to_html(fh.read()), ""
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return _load_legacy(path)
    if head.lstrip()[:5].lower() in (b"<html", b"<!doc"):
        return _load_text_file(path, as_html=True), ""
    if b"\x00" not in head:
        return (_load_text_file(path),
                f"Opened as plain text - Papyra does not know the "
                f"“{ext or 'missing'}” format.")
    raise ValueError(
        f"Papyra cannot open “{os.path.basename(path)}”.\n\n"
        "It is not a document, a spreadsheet or a PDF. Supported document "
        "formats: .docx .doc .rtf .odt .txt .md .html")


def save_document(qdoc, path: str, page=None):
    """Save the editor's document in whichever format *path* names."""
    ext = os.path.splitext(path)[1].lower()
    if ext in DOCX_EXT:
        qdocument_to_docx(qdoc, path, page)
    elif ext in RTF_EXT:
        from . import rtfio
        rtfio.save_rtf(qdoc, path, page)
    elif ext in ODT_EXT:
        from . import odtio
        odtio.save_odt(qdoc, path, page)
    elif ext in LEGACY_EXT:
        _save_legacy(qdoc, path, page)
    elif ext in HTML_EXT:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(qdoc.toHtml())
    elif ext == ".pdf":
        from .pdfexport import PageSetup, export_qdocument_pdf
        export_qdocument_pdf(qdoc, path, page or PageSetup(),
                             os.path.basename(path))
    elif ext in TEXT_EXT or ext == "":
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(qdoc.toPlainText())
    else:
        raise ValueError(
            f"Papyra cannot save as “{ext}”.\n\nChoose one of: "
            ".docx .rtf .odt .doc .html .txt .pdf")


def _save_legacy(qdoc, path: str, page=None) -> None:
    """Write a .doc.

    A real converter is used when one is installed. Otherwise Papyra writes
    Rich Text under the .doc name: Word, WordPad and LibreOffice all open
    that correctly, which beats refusing to save the user's work.
    """
    from . import comio, rtfio
    if comio.converter_available():
        tmp = comio._temp_path(".docx")
        try:
            qdocument_to_docx(qdoc, tmp, page)
            produced = comio.convert_legacy(tmp, os.path.splitext(path)[1].lower())
            import shutil
            shutil.move(produced, path)
            return
        except Exception:
            pass
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
    rtfio.save_rtf(qdoc, path, page)
