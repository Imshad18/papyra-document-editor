"""Toolbar icons drawn at runtime with QPainter - no image assets to ship."""
from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (QBrush, QColor, QFont, QIcon, QPainter, QPainterPath,
                           QPen, QPixmap, QPolygonF)

ACCENT = "#4c5fd7"       # Papyra Writer indigo
ACCENT_X = "#1a936f"     # Papyra Sheets teal
INK = "#3c3c3c"
_cache: dict[tuple, QIcon] = {}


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
          color=INK, size=20, family="Georgia") -> QIcon:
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


def lines_icon(align="left", size=20, color=INK, bullets=None) -> QIcon:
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


def doc_icon(color=ACCENT, size=20, letter="W") -> QIcon:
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


def grid_icon(size=20, color=ACCENT_X, cells=(3, 3)) -> QIcon:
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


def arrow_icon(direction="left", size=20, color=INK, circular=True) -> QIcon:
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
    """Composite app icon: a blue document with a green sheet corner."""
    icon = QIcon()
    for s in (16, 24, 32, 48, 64, 128, 256):
        pm = _pixmap(s)
        p = _painter(pm)
        m = s * 0.10
        p.setBrush(QBrush(QColor(ACCENT)))
        p.setPen(Qt.PenStyle.NoPen)
        p.drawRoundedRect(QRectF(m, m, s - m * 2, s - m * 2), s * 0.12, s * 0.12)
        p.setBrush(QBrush(QColor(ACCENT_X)))
        path = QPainterPath()
        path.moveTo(s - m, s * 0.42)
        path.lineTo(s - m, s - m)
        path.lineTo(s * 0.42, s - m)
        path.closeSubpath()
        p.drawPath(path)
        f = QFont("Segoe UI", max(6, int(s * 0.34)))
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor("#ffffff"))
        p.drawText(QRectF(0, -s * 0.06, s, s), Qt.AlignmentFlag.AlignCenter, "O")
        p.end()
        icon.addPixmap(pm)
    return icon


def save_ico(path: str):
    """Write the app icon to a multi-resolution .ico (used by the installer)."""
    from PySide6.QtGui import QImage
    icon = app_icon()
    images = []
    for s in (16, 24, 32, 48, 64, 128, 256):
        images.append(icon.pixmap(s, s).toImage())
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
