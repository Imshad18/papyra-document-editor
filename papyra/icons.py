"""Toolbar icons drawn at runtime with QPainter - no image assets to ship."""
from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (QBrush, QColor, QFont, QIcon, QPainter, QPainterPath,
                           QPalette, QPen, QPixmap, QPolygonF)

ACCENT = "#5b6ee1"       # Papyra Writer indigo
ACCENT_X = "#1fa97f"     # Papyra Sheets teal
INK = "#3c3c3c"          # line art colour; follows the desktop theme
_dark_chrome = False
_cache: dict[tuple, QIcon] = {}


def set_theme(dark: bool) -> None:
    """Match the line-art icons to the window theme.

    Dark grey strokes vanish on a dark toolbar, so the ink colour has to
    follow whatever Windows is doing. Call this once, before any window is
    built; every icon is drawn and cached with the colour in force.
    """
    global INK, ACCENT, ACCENT_X, _dark_chrome
    dark = bool(dark)
    if dark == _dark_chrome and _cache:
        return
    _dark_chrome = dark
    if dark:
        INK = "#e4e6eb"
        ACCENT = "#7d8cf0"
        ACCENT_X = "#3fcf9b"
    else:
        INK = "#3c3c3c"
        ACCENT = "#4c5fd7"
        ACCENT_X = "#1a936f"
    _cache.clear()


def theme_from_palette(palette) -> bool:
    """True when the desktop is using a dark window theme."""
    try:
        return palette.color(QPalette.ColorRole.Window).lightness() < 128
    except Exception:
        return False


def is_dark_chrome() -> bool:
    """Work out, right now, whether the window chrome is dark.

    Qt settles the application palette some time after the QApplication is
    built, so asking too early gives the light default and the icons come
    out invisible on a dark toolbar. Ask the style hints first, which know
    straight away, and fall back to the palette.
    """
    from PySide6.QtGui import QGuiApplication
    app = QGuiApplication.instance()
    if app is None:
        return _dark_chrome
    try:
        from PySide6.QtCore import Qt as _Qt
        scheme = app.styleHints().colorScheme()
        if scheme == _Qt.ColorScheme.Dark:
            return True
        if scheme == _Qt.ColorScheme.Light:
            return False
    except Exception:
        pass
    return theme_from_palette(app.palette())


def sync_theme() -> bool:
    """Match the icons to the chrome as it is at this moment."""
    dark = is_dark_chrome()
    set_theme(dark)
    return dark


def _pixmap(size=20):
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    return pm


def _painter(pm):
    p = QPainter(pm)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
    return p


def glyph(char: str, bold=False, italic=False, underline=False, strike=False,
          color=None, size=20, family="Georgia") -> QIcon:
    color = color or INK
    key = ("g", char, bold, italic, underline, strike, color, size, family)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    f = QFont(family, int(size * 0.62))
    f.setBold(bold)
    f.setItalic(italic)
    f.setUnderline(underline)
    f.setStrikeOut(strike)
    p.setFont(f)
    p.setPen(QColor(color))
    p.drawText(QRectF(0, 0, size, size), Qt.AlignmentFlag.AlignCenter, char)
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def lines_icon(align="left", size=20, color=None, bullets=None) -> QIcon:
    color = color or INK
    key = ("l", align, size, color, bullets)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    p.setPen(QPen(QColor(color), 1.6, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    widths = [1.0, 0.7, 1.0, 0.6]
    top, gap = size * 0.22, size * 0.17
    left_pad = size * 0.14
    usable = size - left_pad * 2
    for i, w in enumerate(widths):
        y = top + i * gap
        length = usable * w
        if bullets:
            bx = left_pad + 1
            if bullets == "bullet":
                p.setBrush(QBrush(QColor(color)))
                p.drawEllipse(QPointF(bx, y), 1.4, 1.4)
            else:
                f = QFont("Segoe UI", int(size * 0.28))
                p.setFont(f)
                p.drawText(QRectF(left_pad - 2, y - size * 0.2, size * 0.3, size * 0.4),
                           Qt.AlignmentFlag.AlignCenter, str(i + 1))
            p.drawLine(QPointF(left_pad + size * 0.28, y),
                       QPointF(left_pad + size * 0.28 + (usable - size * 0.28) * w, y))
            continue
        if align == "left":
            x0 = left_pad
        elif align == "right":
            x0 = left_pad + usable - length
        elif align == "center":
            x0 = left_pad + (usable - length) / 2
        else:  # justify
            x0, length = left_pad, usable
        p.drawLine(QPointF(x0, y), QPointF(x0 + length, y))
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def doc_icon(color=None, size=20, letter="W") -> QIcon:
    color = color or ACCENT
    key = ("d", color, size, letter)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    m = size * 0.14
    body = QRectF(m, m * 0.6, size - m * 2, size - m * 1.4)
    path = QPainterPath()
    fold = size * 0.28
    path.moveTo(body.left(), body.top())
    path.lineTo(body.right() - fold, body.top())
    path.lineTo(body.right(), body.top() + fold)
    path.lineTo(body.right(), body.bottom())
    path.lineTo(body.left(), body.bottom())
    path.closeSubpath()
    p.setBrush(QBrush(QColor(color)))
    p.setPen(QPen(QColor(color).darker(115), 1))
    p.drawPath(path)
    p.setPen(QPen(QColor("#ffffff")))
    f = QFont("Segoe UI", int(size * 0.42))
    f.setBold(True)
    p.setFont(f)
    p.drawText(body, Qt.AlignmentFlag.AlignCenter, letter)
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def grid_icon(size=20, color=None, cells=(3, 3)) -> QIcon:
    color = color or ACCENT_X
    key = ("gr", size, color, cells)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    m = size * 0.15
    w = (size - m * 2) / cells[1]
    h = (size - m * 2) / cells[0]
    p.setPen(QPen(QColor(color), 1.2))
    for r in range(cells[0]):
        for c in range(cells[1]):
            rect = QRectF(m + c * w, m + r * h, w, h)
            if r == 0:
                p.fillRect(rect, QColor(color))
            p.drawRect(rect)
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def arrow_icon(direction="left", size=20, color=None, circular=True) -> QIcon:
    color = color or INK
    key = ("a", direction, size, color, circular)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    p.setPen(QPen(QColor(color), 1.8, Qt.PenStyle.SolidLine,
                  Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin))
    c = size / 2
    r = size * 0.30
    if circular:
        start = 40 if direction == "left" else 140
        span = 260 if direction == "left" else -260
        p.drawArc(QRectF(c - r, c - r, r * 2, r * 2), int(start * 16), int(span * 16))
        tipx = c - r if direction == "left" else c + r
        tri = QPolygonF([QPointF(tipx, c - r * 0.75), QPointF(tipx - 4, c + r * 0.1),
                         QPointF(tipx + 4, c + r * 0.1)])
        p.setBrush(QBrush(QColor(color)))
        p.drawPolygon(tri)
    else:
        dx = -1 if direction == "left" else 1
        p.drawLine(QPointF(c - dx * r, c), QPointF(c + dx * r, c))
        p.drawLine(QPointF(c + dx * r, c), QPointF(c + dx * r * 0.2, c - r * 0.6))
        p.drawLine(QPointF(c + dx * r, c), QPointF(c + dx * r * 0.2, c + r * 0.6))
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def color_icon(char: str, color: str, size=20, bold=True) -> QIcon:
    """A letter with a colour swatch beneath it (font colour / highlight)."""
    key = ("c", char, color, size, bold)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    f = QFont("Georgia", int(size * 0.55))
    f.setBold(bold)
    p.setFont(f)
    p.setPen(QColor(INK))
    p.drawText(QRectF(0, -size * 0.12, size, size), Qt.AlignmentFlag.AlignCenter, char)
    p.fillRect(QRectF(size * 0.14, size * 0.76, size * 0.72, size * 0.18), QColor(color))
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def pdf_icon(size=20) -> QIcon:
    key = ("pdf", size)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    m = size * 0.13
    body = QRectF(m, m * 0.6, size - m * 2, size - m * 1.4)
    p.setBrush(QBrush(QColor("#ffffff")))
    p.setPen(QPen(QColor("#b0b0b0"), 1))
    p.drawRect(body)
    p.fillRect(QRectF(body.left(), body.center().y() - size * 0.02,
                      body.width(), size * 0.34), QColor("#c0392b"))
    f = QFont("Segoe UI", int(size * 0.26))
    f.setBold(True)
    p.setFont(f)
    p.setPen(QColor("#ffffff"))
    p.drawText(QRectF(body.left(), body.center().y() - size * 0.02,
                      body.width(), size * 0.34),
               Qt.AlignmentFlag.AlignCenter, "PDF")
    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon


def app_icon(size=64) -> QIcon:
    """The application icon: a written-on sheet of paper with a pen.

    Drawn at every size Windows asks for, and kept deliberately simple so
    it still reads as "an editor" at 16 pixels in the taskbar.
    """
    icon = QIcon()
    for s in (16, 20, 24, 32, 48, 64, 128, 256):
        icon.addPixmap(_app_pixmap(s))
    return icon


def _app_pixmap(s: int) -> QPixmap:
    """Draw the app icon at one size.

    The proportions change with the size on purpose: at 16 pixels a page
    with a folded corner, ruled lines and a slim pen turns into a smudge,
    so small sizes get a bigger page, fewer and thicker lines, and a
    chunkier pen with a dark outline to keep it separate from the paper.
    """
    import math

    pm = _pixmap(s)
    p = _painter(pm)
    small = s < 28
    tiny = s < 20

    # tile
    tile = QRectF(s * 0.02, s * 0.02, s * 0.96, s * 0.96)
    p.setPen(Qt.PenStyle.NoPen)
    p.setBrush(QBrush(QColor("#4455d4")))
    p.drawRoundedRect(tile, s * 0.23, s * 0.23)

    # page - larger and squarer when small, so it still reads as paper
    pw = s * (0.60 if small else 0.52)
    ph = s * (0.66 if small else 0.64)
    px = s * (0.13 if small else 0.17)
    py = s * (0.16 if small else 0.17)
    fold = 0.0 if tiny else s * (0.15 if small else 0.17)

    page = QPainterPath()
    page.moveTo(px, py)
    page.lineTo(px + pw - fold, py)
    if fold:
        page.lineTo(px + pw, py + fold)
    page.lineTo(px + pw, py + ph)
    page.lineTo(px, py + ph)
    page.closeSubpath()
    p.setBrush(QBrush(QColor("#ffffff")))
    p.drawPath(page)
    if fold:
        corner = QPainterPath()
        corner.moveTo(px + pw - fold, py)
        corner.lineTo(px + pw, py + fold)
        corner.lineTo(px + pw - fold, py + fold)
        corner.closeSubpath()
        p.setBrush(QBrush(QColor("#b9c2ee")))
        p.drawPath(corner)

    # ruled lines: two fat ones when small, three fine ones when large
    rows = (0.40, 0.66) if small else (0.36, 0.53, 0.70)
    widths = (0.74, 0.50) if small else (0.74, 0.74, 0.48)
    p.setPen(QPen(QColor("#7c86b4"), max(1.0, s * (0.075 if small else 0.045)),
                  Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    lx = px + pw * 0.16
    for y_frac, w_frac in zip(rows, widths):
        y = py + ph * y_frac
        p.drawLine(QPointF(lx, y), QPointF(lx + pw * 0.70 * (w_frac / 0.74), y))

    # pen, thicker and outlined so it never merges into the page
    tip = QPointF(s * (0.40 if small else 0.44), s * 0.90)
    top = QPointF(s * 0.90, s * (0.34 if small else 0.38))
    width = s * (0.20 if small else 0.145)
    angle = math.atan2(top.y() - tip.y(), top.x() - tip.x())
    nx, ny = -math.sin(angle) * width / 2, math.cos(angle) * width / 2
    neck = 0.26 if small else 0.20
    sx = tip.x() + (top.x() - tip.x()) * neck
    sy = tip.y() + (top.y() - tip.y()) * neck

    body = QPainterPath()
    body.moveTo(tip)
    body.lineTo(sx + nx, sy + ny)
    body.lineTo(top.x() + nx, top.y() + ny)
    body.lineTo(top.x() - nx, top.y() - ny)
    body.lineTo(sx - nx, sy - ny)
    body.closeSubpath()
    p.setBrush(QBrush(QColor("#f5b921")))
    p.setPen(QPen(QColor("#2b2f45"), max(1.0, s * 0.045)))
    p.drawPath(body)

    # dark nib
    nib = QPainterPath()
    nib.moveTo(tip)
    nib.lineTo(sx + nx * 0.92, sy + ny * 0.92)
    nib.lineTo(sx - nx * 0.92, sy - ny * 0.92)
    nib.closeSubpath()
    p.setBrush(QBrush(QColor("#2b2f45")))
    p.setPen(Qt.PenStyle.NoPen)
    p.drawPath(nib)

    p.end()
    return pm


def save_ico(path: str):
    """Write the app icon to a multi-resolution .ico (used by the installer)."""
    icon = app_icon()
    images = []
    for s in (16, 20, 24, 32, 48, 64, 128, 256):
        images.append(_app_pixmap(s).toImage())
    _write_ico(path, images)


def _write_ico(path: str, images):
    """Minimal ICO writer: stores each size as an embedded PNG."""
    import struct

    from PySide6.QtCore import QBuffer, QByteArray

    blobs = []
    for img in images:
        ba = QByteArray()
        buf = QBuffer(ba)
        buf.open(QBuffer.OpenModeFlag.WriteOnly)
        img.save(buf, "PNG")
        buf.close()
        blobs.append((img.width(), img.height(), bytes(ba)))

    header = struct.pack("<HHH", 0, 1, len(blobs))
    offset = 6 + 16 * len(blobs)
    entries, data = b"", b""
    for w, h, blob in blobs:
        entries += struct.pack("<BBBBHHII", w % 256, h % 256, 0, 0, 1, 32,
                               len(blob), offset)
        data += blob
        offset += len(blob)
    with open(path, "wb") as fh:
        fh.write(header + entries + data)


# ==========================================================================
# toolbar line art
# ==========================================================================
def _stroke(p: QPainter, size: int, width=1.7, color=None):
    pen = QPen(QColor(color or INK), size * width / 20.0,
               Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap,
               Qt.PenJoinStyle.RoundJoin)
    p.setPen(pen)
    p.setBrush(Qt.BrushStyle.NoBrush)
    return pen


def tool_icon(kind: str, size=20, color=None) -> QIcon:
    """One consistent set of drawn toolbar icons.

    Emoji glyphs made the toolbar look like a mock-up and rendered
    differently on every machine, so every icon here is painted.
    """
    color = color or INK
    key = ("t", kind, size, color)
    if key in _cache:
        return _cache[key]
    pm = _pixmap(size)
    p = _painter(pm)
    s = size
    u = s / 20.0                       # one unit at the design size of 20

    if kind == "open":                 # folder, lid lifted
        _stroke(p, s)
        path = QPainterPath()
        path.moveTo(2.5 * u, 15.5 * u)
        path.lineTo(2.5 * u, 5 * u)
        path.lineTo(8 * u, 5 * u)
        path.lineTo(9.6 * u, 7 * u)
        path.lineTo(15.5 * u, 7 * u)
        p.drawPath(path)
        lid = QPainterPath()
        lid.moveTo(2.5 * u, 15.5 * u)
        lid.lineTo(5.6 * u, 9.3 * u)
        lid.lineTo(18 * u, 9.3 * u)
        lid.lineTo(15 * u, 15.5 * u)
        lid.closeSubpath()
        p.drawPath(lid)

    elif kind == "save":               # floppy
        _stroke(p, s)
        p.drawRoundedRect(QRectF(3 * u, 3.4 * u, 14 * u, 13.2 * u), 1.6 * u, 1.6 * u)
        p.drawRect(QRectF(6.6 * u, 3.4 * u, 6.8 * u, 4.6 * u))
        p.drawRect(QRectF(5.8 * u, 10.6 * u, 8.4 * u, 6 * u))

    elif kind == "print":
        _stroke(p, s)
        p.drawRect(QRectF(6 * u, 2.8 * u, 8 * u, 3.6 * u))
        p.drawRoundedRect(QRectF(3 * u, 6.4 * u, 14 * u, 7 * u), 1.4 * u, 1.4 * u)
        p.drawRect(QRectF(6 * u, 11.4 * u, 8 * u, 5.8 * u))
        p.drawPoint(QPointF(14.2 * u, 8.6 * u))

    elif kind == "cut":                # scissors
        _stroke(p, s)
        p.drawLine(QPointF(5.2 * u, 3 * u), QPointF(13.6 * u, 13.4 * u))
        p.drawLine(QPointF(14.8 * u, 3 * u), QPointF(6.4 * u, 13.4 * u))
        p.drawEllipse(QPointF(5.2 * u, 15.6 * u), 2.1 * u, 2.1 * u)
        p.drawEllipse(QPointF(14.8 * u, 15.6 * u), 2.1 * u, 2.1 * u)

    elif kind == "copy":
        _stroke(p, s)
        p.drawRoundedRect(QRectF(3 * u, 3 * u, 10 * u, 12 * u), 1.4 * u, 1.4 * u)
        p.drawRoundedRect(QRectF(7 * u, 6 * u, 10 * u, 12 * u), 1.4 * u, 1.4 * u)

    elif kind == "paste":              # clipboard
        _stroke(p, s)
        p.drawRoundedRect(QRectF(4 * u, 4 * u, 12 * u, 13.4 * u), 1.6 * u, 1.6 * u)
        p.drawRoundedRect(QRectF(7.4 * u, 2.2 * u, 5.2 * u, 3.4 * u), 0.8 * u, 0.8 * u)
        for i in range(3):
            y = (8.6 + i * 2.6) * u
            p.drawLine(QPointF(6.6 * u, y), QPointF(13.4 * u, y))

    elif kind == "find":               # magnifier
        _stroke(p, s)
        p.drawEllipse(QPointF(8.6 * u, 8.6 * u), 5.1 * u, 5.1 * u)
        p.drawLine(QPointF(12.6 * u, 12.6 * u), QPointF(17 * u, 17 * u))

    elif kind == "image":              # picture
        _stroke(p, s)
        p.drawRoundedRect(QRectF(2.6 * u, 4 * u, 14.8 * u, 12 * u), 1.4 * u, 1.4 * u)
        p.drawEllipse(QPointF(7 * u, 8.2 * u), 1.4 * u, 1.4 * u)
        hill = QPainterPath()
        hill.moveTo(3.4 * u, 15.2 * u)
        hill.lineTo(8.2 * u, 10.2 * u)
        hill.lineTo(11.6 * u, 13.4 * u)
        hill.lineTo(13.8 * u, 11.4 * u)
        hill.lineTo(16.6 * u, 15.2 * u)
        p.drawPath(hill)

    elif kind == "link":               # two chain links at 45 degrees
        p.save()
        p.translate(s / 2.0, s / 2.0)
        p.rotate(-45)
        _stroke(p, s)
        # two capsules that overlap in the middle, like a chain
        p.drawRoundedRect(QRectF(-7.4 * u, -2.9 * u, 9.2 * u, 5.8 * u),
                          2.9 * u, 2.9 * u)
        p.drawRoundedRect(QRectF(-1.8 * u, -2.9 * u, 9.2 * u, 5.8 * u),
                          2.9 * u, 2.9 * u)
        p.restore()

    elif kind == "symbol":             # omega
        f = QFont("Segoe UI", int(s * 0.62))
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor(color))
        p.drawText(QRectF(0, 0, s, s), Qt.AlignmentFlag.AlignCenter, "Ω")

    elif kind == "break":              # page break
        _stroke(p, s, width=1.5)
        p.drawLine(QPointF(4 * u, 4 * u), QPointF(16 * u, 4 * u))
        p.drawLine(QPointF(4 * u, 7 * u), QPointF(13 * u, 7 * u))
        p.drawLine(QPointF(4 * u, 16 * u), QPointF(16 * u, 16 * u))
        p.drawLine(QPointF(4 * u, 13 * u), QPointF(13 * u, 13 * u))
        pen = _stroke(p, s, width=1.5)
        pen.setStyle(Qt.PenStyle.CustomDashLine)
        pen.setDashPattern([2.2, 1.8])
        p.setPen(pen)
        p.drawLine(QPointF(2.2 * u, 10 * u), QPointF(17.8 * u, 10 * u))

    p.end()
    icon = QIcon(pm)
    _cache[key] = icon
    return icon
