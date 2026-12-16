"""Native RTF reading and writing.

Papyra never needs Word or LibreOffice to handle .rtf: this module turns
RTF into the HTML the editor uses, and turns the editor's document back
into RTF.  Rich Text is also the interchange format Papyra writes when the
user asks for a legacy .doc, because every version of Word and WordPad
opens it.
"""
from __future__ import annotations

import html
import re

# destinations whose contents must never be shown as body text
SKIP_DESTINATIONS = {
    "fonttbl", "colortbl", "stylesheet", "info", "pict", "object", "header",
    "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf",
    "footnote", "comment", "atnid", "atnauthor", "annotation", "xmlns",
    "themedata", "colorschememapping", "latentstyles", "datastore",
    "listtable", "listoverridetable", "revtbl", "generator", "filetbl",
    "fldinst", "rsidtbl", "mmathPr", "panose", "falt", "pntext", "pntxta",
    "pntxtb", "upr", "bkmkstart", "bkmkend", "nesttableprops", "shppict",
}

SPECIAL = {
    "par": "\n", "line": "\u2028", "tab": "\t", "emdash": "\u2014",
    "endash": "\u2013", "lquote": "\u2018", "rquote": "\u2019",
    "ldblquote": "\u201c", "rdblquote": "\u201d", "bullet": "\u2022",
    "enspace": "\u2002", "emspace": "\u2003", "nbsp": "\u00a0",
    "~": "\u00a0", "_": "\u2011", "-": "", "page": "\f", "sect": "\n",
    "cell": "\t", "row": "\n", "softline": "\u2028",
}

_TOKEN = re.compile(r"""
    \\(?P<word>[a-zA-Z]+)(?P<num>-?\d+)?[ ]?
  | \\'(?P<hex>[0-9a-fA-F]{2})
  | \\(?P<sym>[^a-zA-Z])
  | (?P<brace>[{}])
  | (?P<text>[^\\{}]+)
""", re.VERBOSE)

ALIGN = {"ql": "left", "qc": "center", "qr": "right", "qj": "justify"}


class _State:
    __slots__ = ("bold", "italic", "underline", "strike", "size", "font",
                 "color", "back", "align", "left", "right", "first", "super",
                 "sub", "skip", "uc", "hidden", "space_before", "space_after")

    def __init__(self):
        self.bold = self.italic = self.underline = self.strike = False
        self.super = self.sub = self.hidden = False
        self.size = None
        self.font = None
        self.color = None
        self.back = None
        self.align = "left"
        self.left = self.right = self.first = 0
        self.space_before = self.space_after = 0
        self.skip = 0
        self.uc = 1

    def copy(self):
        s = _State()
        for name in self.__slots__:
            setattr(s, name, getattr(self, name))
        return s

    def char_key(self):
        return (self.bold, self.italic, self.underline, self.strike,
                self.size, self.font, self.color, self.back, self.super,
                self.sub)

    def para_key(self):
        return (self.align, self.left, self.right, self.first,
                self.space_before, self.space_after)


def rtf_to_html(data: bytes | str) -> str:
    if isinstance(data, bytes):
        text = data.decode("latin-1", "replace")
    else:
        text = data
    if "\\rtf" not in text[:1024]:
        raise ValueError("Not an RTF file (no \\rtf header found)")

    fonts, colors = _read_tables(text)
    state = _State()
    stack: list[_State] = []
    paragraphs: list[list[tuple[_State, str]]] = [[]]
    buf: list[str] = []

    def flush():
        # must run *before* any state change, so the pending text keeps the
        # formatting it was written with
        if buf:
            paragraphs[-1].append((state.copy(), "".join(buf)))
            buf.clear()

    skip_depth = None
    depth = 0
    for m in _TOKEN.finditer(text):
        kind = m.lastgroup
        if m.group("brace"):
            if m.group("brace") == "{":
                depth += 1
                stack.append(state.copy())
            else:
                flush()
                depth -= 1
                if skip_depth is not None and depth < skip_depth:
                    skip_depth = None
                if stack:
                    state = stack.pop()
            continue

        if skip_depth is not None:
            continue

        word = m.group("word")
        if word:
            num = int(m.group("num")) if m.group("num") else None
            if word in SKIP_DESTINATIONS:
                skip_depth = depth
                continue
            if word == "u" and num is not None:
                buf.append(chr(num if num >= 0 else 65536 + num))
                state.skip = state.uc
                continue
            if word in SPECIAL and word not in ("par", "sect"):
                buf.append(SPECIAL[word])
                continue
            flush()
            if _apply(state, word, num) == "par":
                paragraphs.append([])
            continue

        if m.group("hex") is not None:
            if state.skip > 0:
                state.skip -= 1
                continue
            buf.append(bytes([int(m.group("hex"), 16)]).decode("cp1252", "replace"))
            continue

        sym = m.group("sym")
        if sym is not None:
            if sym in ("{", "}", "\\"):
                buf.append(sym)
            elif sym in ("\n", "\r"):
                flush()
                paragraphs.append([])
            elif sym in SPECIAL:
                buf.append(SPECIAL[sym])
            continue

        chunk = m.group("text")
        if chunk:
            chunk = chunk.replace("\r", "").replace("\n", "")
            if state.skip > 0:
                drop = min(state.skip, len(chunk))
                state.skip -= drop
                chunk = chunk[drop:]
            if chunk:
                buf.append(chunk)
    flush()

    return _paragraphs_to_html(paragraphs, fonts, colors)


def _apply(state: _State, word: str, num) -> str:
    if word in ("par", "sect"):
        return "par"
    if word == "pard":
        state.align = "left"
        state.left = state.right = state.first = 0
        state.space_before = state.space_after = 0
        return "change"
    if word == "plain":
        state.bold = state.italic = state.underline = state.strike = False
        state.super = state.sub = False
        state.size = state.color = state.back = None
        return "change"
    if word == "b":
        state.bold = num != 0
    elif word == "i":
        state.italic = num != 0
    elif word in ("ul", "ulw", "uld", "uldb", "ulth", "ulwave"):
        state.underline = num != 0
    elif word == "ulnone":
        state.underline = False
    elif word in ("strike", "striked"):
        state.strike = num != 0
    elif word == "fs":
        state.size = (num or 24) / 2.0
    elif word == "f":
        state.font = num
    elif word == "cf":
        state.color = num
    elif word in ("chcbpat", "cb", "highlight"):
        state.back = num if num else None
    elif word == "super":
        state.super = num != 0
    elif word == "sub":
        state.sub = num != 0
    elif word == "nosupersub":
        state.super = state.sub = False
    elif word == "v":
        state.hidden = num != 0
    elif word in ALIGN:
        state.align = ALIGN[word]
    elif word == "li":
        state.left = num or 0
    elif word == "ri":
        state.right = num or 0
    elif word == "fi":
        state.first = num or 0
    elif word == "sb":
        state.space_before = num or 0
    elif word == "sa":
        state.space_after = num or 0
    elif word == "uc":
        state.uc = num if num is not None else 1
    elif word in SPECIAL:
        return "text"
    else:
        return ""
    return "change"


def _read_tables(text: str):
    fonts: dict[int, str] = {}
    block = _group_after(text, "\\fonttbl")
    if block:
        for m in re.finditer(r"\\f(\d+)[^;}]*?(?:\\fcharset\d+\s*)?([^;{}\\]*);",
                             block):
            name = m.group(2).strip()
            if name:
                fonts[int(m.group(1))] = name

    colors: dict[int, str] = {}
    block = _group_after(text, "\\colortbl")
    if block:
        idx = 0
        for entry in block.split(";")[:-1]:
            r = re.search(r"\\red(\d+)", entry)
            g = re.search(r"\\green(\d+)", entry)
            b = re.search(r"\\blue(\d+)", entry)
            if r and g and b:
                colors[idx] = "#%02x%02x%02x" % (int(r.group(1)),
                                                 int(g.group(1)),
                                                 int(b.group(1)))
            idx += 1
    return fonts, colors


def _group_after(text: str, marker: str) -> str:
    start = text.find(marker)
    if start < 0:
        return ""
    depth = 0
    i = text.rfind("{", 0, start)
    if i < 0:
        return ""
    for j in range(i, min(len(text), i + 400000)):
        if text[j] == "{":
            depth += 1
        elif text[j] == "}":
            depth -= 1
            if depth == 0:
                return text[i:j]
    return text[i:i + 400000]


def _paragraphs_to_html(paragraphs, fonts, colors) -> str:
    out = ["<html><head><meta charset='utf-8'></head>"
           "<body style=\"font-family:Calibri;font-size:11pt\">"]
    for runs in paragraphs:
        runs = [(s, t) for s, t in runs if t and not s.hidden]
        if not runs:
            out.append("<p><br></p>")
            continue
        state = runs[0][0]
        css = [f"text-align:{state.align}"] if state.align != "left" else []
        if state.left:
            css.append(f"margin-left:{state.left / 1440:.2f}in")
        if state.right:
            css.append(f"margin-right:{state.right / 1440:.2f}in")
        if state.first > 0:
            css.append(f"text-indent:{state.first / 1440:.2f}in")
        if state.space_before:
            css.append(f"margin-top:{state.space_before / 20:.0f}pt")
        if state.space_after:
            css.append(f"margin-bottom:{state.space_after / 20:.0f}pt")
        style = f' style="{";".join(css)}"' if css else ""
        body = "".join(_run_html(s, t, fonts, colors) for s, t in runs)
        out.append(f"<p{style}>{body or '<br>'}</p>")
    out.append("</body></html>")
    return "".join(out)


def _run_html(state: _State, text: str, fonts, colors) -> str:
    text = (html.escape(text).replace("\u2028", "<br>")
            .replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
            .replace("\f", "<br>"))
    if not text:
        return ""
    css = []
    if state.bold:
        css.append("font-weight:bold")
    if state.italic:
        css.append("font-style:italic")
    deco = []
    if state.underline:
        deco.append("underline")
    if state.strike:
        deco.append("line-through")
    if deco:
        css.append("text-decoration:" + " ".join(deco))
    if state.size:
        css.append(f"font-size:{state.size:.0f}pt")
    name = fonts.get(state.font)
    if name:
        css.append(f"font-family:'{name}'")
    colour = colors.get(state.color)
    if colour and colour != "#000000":
        css.append(f"color:{colour}")
    shade = colors.get(state.back)
    if shade and shade != "#ffffff":
        css.append(f"background-color:{shade}")
    if state.super:
        text = f"<sup>{text}</sup>"
    if state.sub:
        text = f"<sub>{text}</sub>"
    return f'<span style="{";".join(css)}">{text}</span>' if css else text


# ==========================================================================
# writing
# ==========================================================================
def _rtf_escape(text: str) -> str:
    out = []
    for ch in text:
        code = ord(ch)
        if ch in "\\{}":
            out.append("\\" + ch)
        elif ch == "\u2028":
            out.append("\\line ")
        elif ch == "\t":
            out.append("\\tab ")
        elif code < 128:
            out.append(ch)
        elif code <= 0xFFFF:
            out.append(f"\\u{code}?")
        else:                                  # astral plane -> surrogates
            code -= 0x10000
            out.append(f"\\u{0xD800 + (code >> 10)}?"
                       f"\\u{0xDC00 + (code & 0x3FF)}?")
    return "".join(out)


def _has_background(cf) -> bool:
    """True only when a background was really set on this run.

    Qt hands back a valid black brush for runs that were never given one,
    so testing the colour shades the whole document black. The format
    property is the only reliable answer.
    """
    from PySide6.QtGui import QTextFormat
    if not cf.hasProperty(QTextFormat.Property.BackgroundBrush):
        return False
    brush = cf.background()
    return (brush.style() != Qt_NoBrush and brush.color().isValid()
            and brush.color().alpha() > 0
            and brush.color().name().lower() != "#ffffff")


Qt_NoBrush = 0


def qdocument_to_rtf(qdoc, page=None) -> str:
    from PySide6.QtGui import QTextTable

    fonts: list[str] = ["Calibri"]
    colors: list[str] = ["#000000"]

    def font_index(name: str) -> int:
        name = name or "Calibri"
        if name not in fonts:
            fonts.append(name)
        return fonts.index(name)

    def color_index(name: str) -> int:
        """RTF colour number for *name*.

        The colour table is written as ``{\\colortbl;...}``: that leading
        semicolon is an empty "use the default" entry, so the first real
        colour is number 1, not 0.
        """
        if name not in colors:
            colors.append(name)
        return colors.index(name) + 1

    body: list[str] = []

    def emit_block(block):
        bf = block.blockFormat()
        parts = ["\\pard\\plain"]
        align = int(bf.alignment()) & 0x0F
        parts.append({2: "\\qr", 4: "\\qc", 8: "\\qj"}.get(align, "\\ql"))
        left = bf.leftMargin() + bf.indent() * 48
        if left:
            parts.append(f"\\li{int(left * 15)}")
        if bf.rightMargin():
            parts.append(f"\\ri{int(bf.rightMargin() * 15)}")
        if bf.textIndent():
            parts.append(f"\\fi{int(bf.textIndent() * 15)}")
        if bf.topMargin():
            parts.append(f"\\sb{int(bf.topMargin() * 15)}")
        if bf.bottomMargin():
            parts.append(f"\\sa{int(bf.bottomMargin() * 15)}")
        if block.textList() is not None:
            parts.append("\\li360\\fi-360 \\bullet\\tab")
        if bf.pageBreakPolicy():
            parts.insert(1, "\\page")

        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                cf = frag.charFormat()
                if not cf.isImageFormat():
                    run = ["{"]
                    fams = cf.fontFamilies()
                    name = (str(fams[0]) if isinstance(fams, (list, tuple)) and fams
                            else (fams if isinstance(fams, str) else cf.font().family()))
                    run.append(f"\\f{font_index(name)}")
                    size = cf.fontPointSize() or qdoc.defaultFont().pointSizeF() or 11
                    run.append(f"\\fs{int(round(size * 2))}")
                    if cf.fontWeight() >= 700:
                        run.append("\\b")
                    if cf.fontItalic():
                        run.append("\\i")
                    if cf.fontUnderline():
                        run.append("\\ul")
                    if cf.fontStrikeOut():
                        run.append("\\strike")
                    col = cf.foreground().color()
                    if cf.foreground().style() != 0 and col.isValid():
                        run.append(f"\\cf{color_index(col.name())}")
                    if _has_background(cf):
                        back = cf.background().color()
                        # \chshdng0\chcbpat is how RTF shades a run
                        run.append(
                            f"\\chshdng0\\chcbpat{color_index(back.name())}")
                    va = cf.verticalAlignment()
                    if va == 1:
                        run.append("\\super")
                    elif va == 2:
                        run.append("\\sub")
                    run.append(" " + _rtf_escape(frag.text().replace("\u2029", "")))
                    run.append("}")
                    parts.append("".join(run))
            it += 1
        parts.append("\\par")
        body.append("".join(parts))

    def walk(frame):
        it = frame.begin()
        while not it.atEnd():
            child = it.currentFrame()
            block = it.currentBlock()
            if isinstance(child, QTextTable):
                _emit_table_rtf(child, emit_block, body)
            elif child is not None:
                walk(child)
            elif block.isValid():
                emit_block(block)
            it += 1

    walk(qdoc.rootFrame())

    font_tbl = "".join(f"{{\\f{i}\\fnil\\fcharset0 {name};}}"
                       for i, name in enumerate(fonts))
    color_tbl = "".join(
        "\\red%d\\green%d\\blue%d;" % (int(c[1:3], 16), int(c[3:5], 16),
                                       int(c[5:7], 16)) for c in colors)
    head = ["{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1"]
    head.append(f"{{\\fonttbl{font_tbl}}}")
    head.append(f"{{\\colortbl;{color_tbl}}}")
    if page is not None:
        head.append(f"\\paperw{int(page.width_in * 1440)}"
                    f"\\paperh{int(page.height_in * 1440)}"
                    f"\\margl{int(page.margin_left * 1440)}"
                    f"\\margr{int(page.margin_right * 1440)}"
                    f"\\margt{int(page.margin_top * 1440)}"
                    f"\\margb{int(page.margin_bottom * 1440)}")
        if page.landscape:
            head.append("\\landscape")
    head.append("\\fs22\n")
    return "".join(head) + "\n".join(body) + "}"


def _emit_table_rtf(qtable, emit_block, body):
    """Tables are written row by row in the classic \\trowd form."""
    rows, cols = qtable.rows(), qtable.columns()
    width = int(9360 / max(1, cols))
    for r in range(rows):
        body.append("\\trowd\\trgaph80" + "".join(
            f"\\cellx{width * (c + 1)}" for c in range(cols)))
        for c in range(cols):
            cell = qtable.cellAt(r, c)
            texts = []
            it = cell.begin()
            while not it.atEnd():
                blk = it.currentBlock()
                if blk.isValid():
                    texts.append(blk.text())
                it += 1
            body.append("\\pard\\intbl " + _rtf_escape(" ".join(texts)) + "\\cell")
        body.append("\\row")


def save_rtf(qdoc, path: str, page=None):
    with open(path, "w", encoding="latin-1", errors="replace") as fh:
        fh.write(qdocument_to_rtf(qdoc, page))
