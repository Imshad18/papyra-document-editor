"""Native OpenDocument Text (.odt / .ott / .fodt) reading and writing.

An .odt file is a zip holding content.xml plus its styles, so Papyra reads
and writes it directly - no LibreOffice needed.
"""
from __future__ import annotations

import html as _html
import os
import tempfile
import zipfile
from xml.etree import ElementTree as ET

OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
STYLE = "{urn:oasis:names:tc:opendocument:xmlns:style:1.0}"
FO = "{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
XLINK = "{http://www.w3.org/1999/xlink}"
SVG = "{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}"


def odt_to_html(path: str) -> str:
    with zipfile.ZipFile(path) as zf:
        content = zf.read("content.xml")
        try:
            styles_xml = zf.read("styles.xml")
        except KeyError:
            styles_xml = b""
        media = _extract_media(zf)

    styles = {}
    for blob in (styles_xml, content):
        if blob:
            _collect_styles(ET.fromstring(blob), styles)

    root = ET.fromstring(content)
    body = root.find(f"{OFFICE}body")
    text = body.find(f"{OFFICE}text") if body is not None else None
    if text is None:
        raise ValueError("This .odt file has no text body.")

    out = []
    for child in text:
        out.append(_block(child, styles, media))
    return ("<html><head><meta charset='utf-8'></head>"
            "<body style=\"font-family:Calibri;font-size:11pt\">"
            + "".join(out) + "</body></html>")


def _extract_media(zf) -> dict:
    media = {}
    names = [n for n in zf.namelist()
             if n.startswith("Pictures/") and not n.endswith("/")]
    if not names:
        return media
    folder = tempfile.mkdtemp(prefix="papyra_odt_")
    for name in names:
        target = os.path.join(folder, os.path.basename(name))
        try:
            with open(target, "wb") as fh:
                fh.write(zf.read(name))
            media[name] = target
        except OSError:
            continue
    return media


def _collect_styles(root, styles: dict):
    for node in root.iter(f"{STYLE}style"):
        name = node.get(f"{STYLE}name")
        if not name:
            continue
        info = dict(styles.get(name, {}))
        parent = node.get(f"{STYLE}parent-style-name")
        if parent:
            info["parent"] = parent
        para = node.find(f"{STYLE}paragraph-properties")
        if para is not None:
            for key, attr in (("align", f"{FO}text-align"),
                              ("left", f"{FO}margin-left"),
                              ("right", f"{FO}margin-right"),
                              ("indent", f"{FO}text-indent"),
                              ("top", f"{FO}margin-top"),
                              ("bottom", f"{FO}margin-bottom")):
                value = para.get(attr)
                if value:
                    info[key] = value
        txt = node.find(f"{STYLE}text-properties")
        if txt is not None:
            for key, attr in (("weight", f"{FO}font-weight"),
                              ("style", f"{FO}font-style"),
                              ("underline", f"{STYLE}text-underline-style"),
                              ("strike", f"{STYLE}text-line-through-style"),
                              ("size", f"{FO}font-size"),
                              ("color", f"{FO}color"),
                              ("background", f"{FO}background-color"),
                              ("family", f"{STYLE}font-name"),
                              ("position", f"{STYLE}text-position")):
                value = txt.get(attr)
                if value:
                    info[key] = value
        styles[name] = info


def _resolve(styles: dict, name: str | None) -> dict:
    out: dict = {}
    seen = set()
    chain = []
    while name and name in styles and name not in seen:
        seen.add(name)
        chain.append(styles[name])
        name = styles[name].get("parent")
    for info in reversed(chain):
        out.update(info)
    return out


def _para_css(info: dict) -> str:
    css = []
    align = {"start": "left", "end": "right", "center": "center",
             "justify": "justify", "left": "left", "right": "right"}.get(
                 info.get("align", ""))
    if align and align != "left":
        css.append(f"text-align:{align}")
    for key, prop in (("left", "margin-left"), ("right", "margin-right"),
                      ("indent", "text-indent"), ("top", "margin-top"),
                      ("bottom", "margin-bottom")):
        value = info.get(key)
        if value and not value.startswith("0"):
            css.append(f"{prop}:{value}")
    return f' style="{";".join(css)}"' if css else ""


def _span_css(info: dict) -> str:
    css = []
    if info.get("weight") in ("bold", "600", "700", "800", "900"):
        css.append("font-weight:bold")
    if info.get("style") in ("italic", "oblique"):
        css.append("font-style:italic")
    deco = []
    if info.get("underline") and info["underline"] != "none":
        deco.append("underline")
    if info.get("strike") and info["strike"] != "none":
        deco.append("line-through")
    if deco:
        css.append("text-decoration:" + " ".join(deco))
    if info.get("size"):
        css.append(f"font-size:{info['size']}")
    if info.get("family"):
        css.append(f"font-family:'{info['family']}'")
    if info.get("color"):
        css.append(f"color:{info['color']}")
    if info.get("background") and info["background"] != "transparent":
        css.append(f"background-color:{info['background']}")
    return ";".join(css)


def _inline(node, styles, media, inherited: dict | None = None) -> str:
    inherited = inherited or {}
    out = []
    if node.text:
        out.append(_html.escape(node.text))
    for child in node:
        tag = child.tag
        if tag == f"{TEXT}span":
            info = dict(inherited)
            info.update(_resolve(styles, child.get(f"{TEXT}style-name")))
            inner = _inline(child, styles, media, info)
            css = _span_css(info)
            out.append(f'<span style="{css}">{inner}</span>' if css else inner)
        elif tag == f"{TEXT}a":
            href = child.get(f"{XLINK}href", "")
            inner = _inline(child, styles, media, inherited)
            out.append(f'<a href="{_html.escape(href)}">{inner}</a>')
        elif tag == f"{TEXT}s":
            count = int(child.get(f"{TEXT}c", "1") or 1)
            out.append("&nbsp;" * count)
        elif tag == f"{TEXT}tab":
            out.append("&nbsp;&nbsp;&nbsp;&nbsp;")
        elif tag in (f"{TEXT}line-break",):
            out.append("<br>")
        elif tag == f"{DRAW}frame":
            out.append(_image(child, media))
        elif tag == f"{TEXT}bookmark" or tag == f"{TEXT}bookmark-start":
            pass
        else:
            out.append(_inline(child, styles, media, inherited))
        if child.tail:
            out.append(_html.escape(child.tail))
    return "".join(out)


def _image(frame, media) -> str:
    img = frame.find(f"{DRAW}image")
    if img is None:
        return ""
    href = img.get(f"{XLINK}href", "").lstrip("./")
    local = media.get(href) or media.get("Pictures/" + os.path.basename(href))
    if not local:
        return ""
    width = frame.get(f"{SVG}width") or ""
    attr = ""
    if width.endswith("in"):
        try:
            attr = f' width="{int(float(width[:-2]) * 96)}"'
        except ValueError:
            attr = ""
    elif width.endswith("cm"):
        try:
            attr = f' width="{int(float(width[:-2]) / 2.54 * 96)}"'
        except ValueError:
            attr = ""
    url = "file:///" + os.path.abspath(local).replace("\\", "/").lstrip("/")
    return f'<img src="{url}"{attr}>'


def _block(node, styles, media) -> str:
    tag = node.tag
    if tag == f"{TEXT}p" or tag == f"{TEXT}h":
        info = _resolve(styles, node.get(f"{TEXT}style-name"))
        inner = _inline(node, styles, media, info) or "<br>"
        span_css = _span_css(info)
        if span_css:
            inner = f'<span style="{span_css}">{inner}</span>'
        if tag == f"{TEXT}h":
            level = node.get(f"{TEXT}outline-level", "1")
            try:
                level = max(1, min(6, int(level)))
            except ValueError:
                level = 1
            return f"<h{level}{_para_css(info)}>{inner}</h{level}>"
        return f"<p{_para_css(info)}>{inner}</p>"
    if tag == f"{TEXT}list":
        return _list(node, styles, media)
    if tag == f"{TABLE}table":
        return _table(node, styles, media)
    if tag in (f"{TEXT}section", f"{OFFICE}annotation"):
        return "".join(_block(c, styles, media) for c in node)
    return ""


def _list(node, styles, media, ordered=False) -> str:
    items = []
    for item in node.findall(f"{TEXT}list-item"):
        inner = "".join(_block(c, styles, media) for c in item)
        items.append(f"<li>{inner or '<br>'}</li>")
    tag = "ol" if ordered else "ul"
    return f"<{tag}>" + "".join(items) + f"</{tag}>"


def _table(node, styles, media) -> str:
    rows = []
    for row in node.iter(f"{TABLE}table-row"):
        cells = []
        for cell in row.findall(f"{TABLE}table-cell"):
            inner = "".join(_block(c, styles, media) for c in cell) or "<p></p>"
            repeat = int(cell.get(f"{TABLE}number-columns-repeated", "1") or 1)
            span = cell.get(f"{TABLE}number-columns-spanned")
            attr = f' colspan="{span}"' if span and span != "1" else ""
            for _ in range(min(repeat, 64)):
                cells.append(
                    f'<td style="border:1px solid #999;padding:4px;'
                    f'vertical-align:top"{attr}>{inner}</td>')
        if cells:
            rows.append("<tr>" + "".join(cells) + "</tr>")
    return ('<table border="1" cellspacing="0" cellpadding="4" '
            'style="border-collapse:collapse;width:100%">'
            + "".join(rows) + "</table><p></p>")


# ==========================================================================
# writing
# ==========================================================================
_MANIFEST = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""

_STYLES = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" office:version="1.3">
 <office:automatic-styles>
  <style:page-layout style:name="pm1">
   <style:page-layout-properties fo:page-width="{pw:.2f}in" fo:page-height="{ph:.2f}in" fo:margin-left="{ml:.2f}in" fo:margin-right="{mr:.2f}in" fo:margin-top="{mt:.2f}in" fo:margin-bottom="{mb:.2f}in" style:print-orientation="{orient}"/>
  </style:page-layout>
 </office:automatic-styles>
 <office:master-styles>
  <style:master-page style:name="Standard" style:page-layout-name="pm1"/>
 </office:master-styles>
</office:document-styles>"""


def save_odt(qdoc, path: str, page=None):
    """Write the editor's document out as a real OpenDocument file."""
    from PySide6.QtGui import QTextTable

    para_styles: list[str] = []
    text_styles: list[str] = []
    body: list[str] = []

    def esc(text: str) -> str:
        return (text.replace("&", "&amp;").replace("<", "&lt;")
                .replace(">", "&gt;"))

    def para_style(bf) -> str:
        css = []
        align = {2: "end", 4: "center", 8: "justify"}.get(
            int(bf.alignment()) & 0x0F)
        if align:
            css.append(f'fo:text-align="{align}"')
        left = bf.leftMargin() + bf.indent() * 48
        if left:
            css.append(f'fo:margin-left="{left / 96:.2f}in"')
        if bf.rightMargin():
            css.append(f'fo:margin-right="{bf.rightMargin() / 96:.2f}in"')
        if bf.textIndent():
            css.append(f'fo:text-indent="{bf.textIndent() / 96:.2f}in"')
        if bf.topMargin():
            css.append(f'fo:margin-top="{bf.topMargin() * 0.75:.0f}pt"')
        if bf.bottomMargin():
            css.append(f'fo:margin-bottom="{bf.bottomMargin() * 0.75:.0f}pt"')
        if not css:
            return "Standard"
        name = f"P{len(para_styles) + 1}"
        para_styles.append(
            f'<style:style style:name="{name}" style:family="paragraph" '
            f'style:parent-style-name="Standard">'
            f'<style:paragraph-properties {" ".join(css)}/></style:style>')
        return name

    def text_style(cf) -> str:
        css = []
        if cf.fontWeight() >= 700:
            css.append('fo:font-weight="bold"')
        if cf.fontItalic():
            css.append('fo:font-style="italic"')
        if cf.fontUnderline():
            css.append('style:text-underline-style="solid"')
        if cf.fontStrikeOut():
            css.append('style:text-line-through-style="solid"')
        if cf.fontPointSize():
            css.append(f'fo:font-size="{cf.fontPointSize():.0f}pt"')
        fams = cf.fontFamilies()
        name = (str(fams[0]) if isinstance(fams, (list, tuple)) and fams
                else (fams if isinstance(fams, str) else ""))
        if name:
            css.append(f'style:font-name="{esc(name)}"')
        col = cf.foreground().color()
        if cf.foreground().style() != 0 and col.isValid():
            css.append(f'fo:color="{col.name()}"')
        from .rtfio import _has_background
        if _has_background(cf):
            css.append(f'fo:background-color="{cf.background().color().name()}"')
        if not css:
            return ""
        style_name = f"T{len(text_styles) + 1}"
        text_styles.append(
            f'<style:style style:name="{style_name}" style:family="text">'
            f'<style:text-properties {" ".join(css)}/></style:style>')
        return style_name

    def emit_block(block, out):
        bf = block.blockFormat()
        level = bf.headingLevel() if hasattr(bf, "headingLevel") else 0
        style = para_style(bf)
        tag = "text:h" if level else "text:p"
        extra = f' text:outline-level="{min(level, 6)}"' if level else ""
        parts = [f'<{tag} text:style-name="{style}"{extra}>']
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid() and not frag.charFormat().isImageFormat():
                content = esc(frag.text().replace(" ", "")) \
                    .replace(" ", "<text:line-break/>") \
                    .replace("\t", "<text:tab/>")
                name = text_style(frag.charFormat())
                parts.append(f'<text:span text:style-name="{name}">{content}'
                             f'</text:span>' if name else content)
            it += 1
        parts.append(f"</{tag}>")
        out.append("".join(parts))

    def walk(frame, out):
        it = frame.begin()
        while not it.atEnd():
            child = it.currentFrame()
            block = it.currentBlock()
            if isinstance(child, QTextTable):
                _write_table(child, out, emit_block)
            elif child is not None:
                walk(child, out)
            elif block.isValid():
                emit_block(block, out)
            it += 1

    walk(qdoc.rootFrame(), body)

    content = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<office:document-content '
        'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
        'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
        'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
        'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
        'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
        'office:version="1.3">'
        "<office:automatic-styles>"
        + "".join(para_styles) + "".join(text_styles) +
        "</office:automatic-styles>"
        "<office:body><office:text>" + "".join(body) +
        "</office:text></office:body></office:document-content>")

    from .pdfexport import PageSetup
    page = page or PageSetup()
    styles = _STYLES.format(
        pw=page.width_in, ph=page.height_in, ml=page.margin_left,
        mr=page.margin_right, mt=page.margin_top, mb=page.margin_bottom,
        orient="landscape" if page.landscape else "portrait")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        # the mimetype entry has to come first and be stored uncompressed
        zf.writestr(zipfile.ZipInfo("mimetype"),
                    "application/vnd.oasis.opendocument.text",
                    compress_type=zipfile.ZIP_STORED)
        zf.writestr("META-INF/manifest.xml", _MANIFEST)
        zf.writestr("styles.xml", styles)
        zf.writestr("content.xml", content)


def _write_table(qtable, out, emit_block):
    rows, cols = qtable.rows(), qtable.columns()
    out.append(f'<table:table table:name="Table{id(qtable) % 1000}">')
    out.append(f'<table:table-column table:number-columns-repeated="{cols}"/>')
    for r in range(rows):
        out.append("<table:table-row>")
        for c in range(cols):
            out.append('<table:table-cell office:value-type="string">')
            cell = qtable.cellAt(r, c)
            it = cell.begin()
            while not it.atEnd():
                blk = it.currentBlock()
                if blk.isValid():
                    emit_block(blk, out)
                it += 1
            out.append("</table:table-cell>")
        out.append("</table:table-row>")
    out.append("</table:table>")
