"""A paginated, Word-style page canvas built on QTextEdit.

The editor shows real sheets of paper on a grey desk: correct paper size,
correct margins on all four sides, a gap between pages and a soft shadow -
and the text actually paginates, so what you see on screen is what the PDF
and the printer produce.

How it works
------------
QTextDocument can paginate on its own once ``setPageSize()`` is given a
finite height, but it only supports a single, uniform ``documentMargin``.
We still get exact per-side margins by choosing the page size and the
document margin so that the arithmetic works out, and then painting the
sheet of paper at the right offset underneath the text:

    gap  = space drawn between two sheets
    dm   = (top + bottom + gap) / 2           <- document margin
    PS_H = page_height + gap                  <- layout page height
    PS_W = page_width - left - right + 2 * dm <- layout page width

which gives, exactly:

    usable height per page = PS_H - 2*dm = page_height - top - bottom
    usable width           = PS_W - 2*dm = page_width  - left - right

The sheet for page *i* is then painted at ``i*PS_H + dm - top`` (vertically)
and ``dm - left`` (horizontally) in document coordinates, so every margin
lands exactly where the user asked for it and the gap between sheets stays
constant.

QTextEdit normally overwrites the document's page size with the width of
its viewport.  It only leaves ``pageSize`` alone in ``NoWrap`` mode, which
is why the widget runs in that mode and lets the page size do the wrapping.
"""
from __future__ import annotations

import os

from PySide6.QtCore import QPointF, QRectF, QSizeF, Qt, QUrl, Signal
from PySide6.QtGui import (QColor, QDesktopServices, QFont, QImage, QPainter,
                           QPalette, QPen, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextFormat,
                           QTextImageFormat, QTextOption)
from PySide6.QtWidgets import QApplication, QTextEdit, QWidget

from .pdfexport import PageSetup

BASE_DPI = 96.0           # logical pixels per inch at 100% zoom
GAP_IN = 0.30             # gap drawn between two sheets, in inches
MIN_ZOOM, MAX_ZOOM = 25, 500

#: marks a paragraph as a code block, so Enter and Backspace know where
#: they are. Qt user properties start at QTextFormat.UserProperty.
CODE_BLOCK_PROPERTY = QTextFormat.Property.UserProperty + 1


class PageCanvas(QTextEdit):
    """A QTextEdit that lays its document out on real, separate pages."""

    zoomChanged = Signal(int)
    pageChanged = Signal(int, int)       # current page, total pages

    def __init__(self, parent=None, page: PageSetup | None = None):
        super().__init__(parent)
        self.page = page or PageSetup()
        self._zoom = 100
        self._dpi_device = QImage(1, 1, QImage.Format.Format_ARGB32)
        self._geom = None
        self._page_mode = True
        self._last_page = -1

        self.setLineWrapMode(QTextEdit.LineWrapMode.NoWrap)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setFrameShape(QTextEdit.Shape.NoFrame)
        self.setAcceptRichText(True)
        self.setTabStopDistance(0.5 * BASE_DPI)

        # the sheets are painted by us, so the viewport must not be filled
        self.viewport().setAutoFillBackground(False)
        pal = self.palette()
        pal.setColor(QPalette.ColorRole.Base, Qt.GlobalColor.transparent)
        self.setPalette(pal)

        self.setAutoFillBackground(True)
        self.setMouseTracking(True)
        self.set_dark(False)
        self.document().setUseDesignMetrics(True)
        self.cursorPositionChanged.connect(self._emit_page)
        self.relayout()

    # ------------------------------------------------------------------
    # geometry
    # ------------------------------------------------------------------
    class _Geometry:
        __slots__ = ("scale", "page_w", "page_h", "left", "right", "top",
                     "bottom", "gap", "dm", "dm_set", "ps_w", "ps_h",
                     "paper_x", "paper_dy", "ratio")

    def _compute(self):
        g = self._Geometry()
        p = self.page
        g.scale = BASE_DPI * self._zoom / 100.0
        g.page_w = p.width_in * g.scale
        g.page_h = p.height_in * g.scale
        # keep at least a sliver of usable space even with silly margins
        max_h = max(0.0, (p.width_in - 0.4) / 2)
        max_v = max(0.0, (p.height_in - 0.4) / 2)
        g.left = min(p.margin_left, max_h) * g.scale
        g.right = min(p.margin_right, max_h) * g.scale
        g.top = min(p.margin_top, max_v) * g.scale
        g.bottom = min(p.margin_bottom, max_v) * g.scale
        g.gap = GAP_IN * g.scale
        g.dm = (g.top + g.bottom + g.gap) / 2.0
        g.ps_h = g.page_h + g.gap
        g.ps_w = g.page_w - g.left - g.right + 2 * g.dm
        g.paper_x = g.dm - g.left       # sheet left edge, document coords
        g.paper_dy = g.dm - g.top       # sheet top edge within its layout page

        # Qt multiplies documentMargin by the layout device's DPI ratio but
        # leaves pageSize alone, so at any zoom but 100% the margin would
        # come out wrong. Divide it back out, and the effective margin is
        # exactly g.dm again.
        g.ratio = self._zoom / 100.0
        g.dm_set = g.dm / g.ratio if g.ratio else g.dm
        return g

    def relayout(self):
        """Re-apply page geometry to the document (after zoom/page changes)."""
        doc = self.document()
        g = self._compute()
        self._geom = g

        # make point sizes scale with the zoom level: the text layout maps
        # points to pixels through its paint device's logical DPI
        dpm = int(round(BASE_DPI * self._zoom / 100.0 / 0.0254))
        self._dpi_device.setDotsPerMeterX(dpm)
        self._dpi_device.setDotsPerMeterY(dpm)

        # QTextEdit's NoWrap mode switches the *document's* wrap mode off as
        # well; put it back so the text still wraps at the page width
        opt = doc.defaultTextOption()
        if opt.wrapMode() != QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere:
            opt.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
            doc.setDefaultTextOption(opt)

        doc.blockSignals(True)
        try:
            doc.documentLayout().setPaintDevice(self._dpi_device)
            doc.setDocumentMargin(g.dm_set)
            if self._page_mode:
                doc.setPageSize(QSizeF(g.ps_w, g.ps_h))
            else:
                doc.setPageSize(QSizeF(g.ps_w, -1))
        finally:
            doc.blockSignals(False)
        doc.markContentsDirty(0, max(1, doc.characterCount()))
        self._update_padding()
        self._sync_scrollbars()
        self.viewport().update()
        self._emit_page()

    def _sync_scrollbars(self):
        """Keep the scrollbars matched to the laid-out document.

        We hide the document's size changes from QTextEdit to protect the
        page geometry, so the ranges it would normally work out are ours
        to maintain.
        """
        size = self.document().documentLayout().documentSize()
        view = self.viewport()
        vbar, hbar = self.verticalScrollBar(), self.horizontalScrollBar()
        height = int(max(0.0, size.height() - view.height()))
        width = int(max(0.0, size.width() - view.width()))
        if vbar.maximum() != height:
            vbar.setRange(0, height)
            vbar.setPageStep(view.height())
            vbar.setSingleStep(24)
        if hbar.maximum() != width:
            hbar.setRange(0, width)
            hbar.setPageStep(view.width())
            hbar.setSingleStep(24)

    def _update_padding(self):
        """Centre the sheet horizontally and leave a gap above page one."""
        g = self._geom
        if g is None:
            return
        avail = self.width() - 2 * self.frameWidth()
        if self.verticalScrollBar().isVisible():
            avail -= self.verticalScrollBar().sizeHint().width()
        pad = int(max(0.0, (avail - g.page_w) / 2.0 - g.paper_x))
        top = int(g.gap / 2.0)
        if (self.viewportMargins().left() != pad
                or self.viewportMargins().top() != top):
            self.setViewportMargins(pad, top, 0, 0)

    def _ensure_geometry(self):
        """Re-apply the page geometry if something has dropped it.

        Loading text into a QTextEdit makes it reset the document's text
        width, which wipes the page size and silently turns pagination off.
        Rather than hope every caller remembers to relayout, check cheaply
        and repair.
        """
        g = self._geom
        if g is None:
            self.relayout()
            return
        want_h = g.ps_h if self._page_mode else -1
        doc = self.document()
        size = doc.pageSize()
        if (abs(size.width() - g.ps_w) > 0.5
                or abs(size.height() - want_h) > 0.5):
            # Light repair: restore the page geometry only.
            #
            # The document's signals must stay blocked while we do it.
            # QTextEdit listens for documentSizeChanged and answers by
            # setting the text width itself, which wipes the page height
            # straight back to -1 - a loop that quietly turns pagination
            # off. With the signal blocked the geometry sticks, and we
            # keep the scrollbars right ourselves.
            doc.blockSignals(True)
            try:
                if abs(doc.documentMargin() - g.dm_set) > 0.5:
                    doc.setDocumentMargin(g.dm_set)
                doc.setPageSize(QSizeF(g.ps_w, want_h))
            finally:
                doc.blockSignals(False)
            self._sync_scrollbars()

    def setHtml(self, text):
        super().setHtml(text)
        self._ensure_geometry()

    def setPlainText(self, text):
        super().setPlainText(text)
        self._ensure_geometry()

    def setDocument(self, document):
        super().setDocument(document)
        self.cursorPositionChanged.connect(self._emit_page)
        self.relayout()

    def clear(self):
        super().clear()
        self._ensure_geometry()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._ensure_geometry()
        self._update_padding()

    # ------------------------------------------------------------------
    # zoom and mode
    # ------------------------------------------------------------------
    def zoom_percent(self) -> int:
        return self._zoom

    def set_zoom(self, percent: int):
        percent = max(MIN_ZOOM, min(MAX_ZOOM, int(round(percent))))
        if percent == self._zoom:
            return
        anchor = self.textCursor().position()
        self._zoom = percent
        self.relayout()
        cur = self.textCursor()
        cur.setPosition(min(anchor, self.document().characterCount() - 1))
        self.ensureCursorVisible()
        self.zoomChanged.emit(percent)

    def zoom_to_fit(self, whole_page=False):
        g = self._compute()
        avail = self.viewport().width() - 24
        scale = avail / max(1.0, g.page_w / (self._zoom / 100.0) * (100.0 / 100.0))
        per_100 = self.page.width_in * BASE_DPI
        if whole_page:
            vav = self.viewport().height() - 24
            per_100h = self.page.height_in * BASE_DPI
            self.set_zoom(min(avail / per_100, vav / per_100h) * 100)
        else:
            self.set_zoom(avail / per_100 * 100)

    def set_page_setup(self, page: PageSetup):
        self.page = page
        self.relayout()

    def page_mode(self) -> bool:
        return self._page_mode

    def set_page_mode(self, on: bool):
        """Page mode shows sheets; web mode is one continuous strip."""
        if on == self._page_mode:
            return
        self._page_mode = bool(on)
        self.relayout()

    # ------------------------------------------------------------------
    # page numbers
    # ------------------------------------------------------------------
    def page_count(self) -> int:
        if not self._page_mode:
            return 1
        self._ensure_geometry()
        return max(1, self.document().documentLayout().pageCount())

    def current_page(self) -> int:
        """The page the user is looking at.

        While editing that is the page holding the cursor; once the cursor
        has been scrolled out of sight it is the page filling the view,
        which is what Word shows and what people expect when they scroll.
        """
        if not self._page_mode:
            return 1
        self._ensure_geometry()
        g = self._geom
        if g is None:
            return 1
        scroll = self.verticalScrollBar().value()
        rect = self.cursorRect()
        if 0 <= rect.center().y() <= self.viewport().height():
            y = rect.center().y() + scroll
        else:
            y = scroll + self.viewport().height() / 3.0
        return max(1, min(self.page_count(), int(y // g.ps_h) + 1))

    def _emit_page(self):
        cur, total = self.current_page(), self.page_count()
        token = cur * 100000 + total
        if token != self._last_page:
            self._last_page = token
            self.pageChanged.emit(cur, total)

    # ------------------------------------------------------------------
    # painting
    # ------------------------------------------------------------------
    def _paper_rect(self, index: int) -> QRectF:
        """Sheet *index* in document coordinates."""
        g = self._geom
        return QRectF(g.paper_x, index * g.ps_h + g.paper_dy, g.page_w, g.page_h)

    def _doc_to_view(self, rect: QRectF) -> QRectF:
        return rect.translated(-self.horizontalScrollBar().value(),
                               -self.verticalScrollBar().value())

    def paintEvent(self, event):
        self._ensure_geometry()
        g = self._geom
        if g is None:
            super().paintEvent(event)
            return

        paper_dark = self._dark
        # the desk follows Windows, the paper follows the app's own dark
        # mode - a pale grey desk against a dark toolbar looks broken
        desk_dark = self._dark or self._chrome_dark()
        desk = QColor("#262629") if desk_dark else QColor("#8b8d91")
        paper = QColor("#1e1e1e") if paper_dark else QColor("#ffffff")
        edge = QColor("#3c3c3c") if paper_dark else QColor("#b8babd")
        margin_line = QColor("#4a4a4a") if paper_dark else QColor("#d4d6d9")

        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        if self._page_mode:
            painter.fillRect(self.viewport().rect(), desk)
            vis = QRectF(self.viewport().rect())
            for i in range(self.page_count()):
                r = self._doc_to_view(self._paper_rect(i))
                if r.bottom() < vis.top() - 8:
                    continue
                if r.top() > vis.bottom() + 8:
                    break
                # soft drop shadow
                for step in range(5, 0, -1):
                    painter.setPen(Qt.PenStyle.NoPen)
                    shade = QColor(0, 0, 0, 9 + step * 2)
                    painter.setBrush(shade)
                    painter.drawRoundedRect(
                        r.adjusted(step * 0.6, step * 0.9, step * 1.1, step * 1.4),
                        2, 2)
                painter.setBrush(paper)
                painter.setPen(QPen(edge, 1))
                painter.drawRect(r)
                if self._show_margin_guides:
                    painter.setPen(QPen(margin_line, 1, Qt.PenStyle.SolidLine))
                    inner = QRectF(r.left() + g.left, r.top() + g.top,
                                   max(1.0, r.width() - g.left - g.right),
                                   max(1.0, r.height() - g.top - g.bottom))
                    painter.drawRect(inner)
        else:
            painter.fillRect(self.viewport().rect(), paper)
        painter.end()
        super().paintEvent(event)

    _show_margin_guides = False

    def set_margin_guides(self, on: bool):
        self._show_margin_guides = bool(on)
        self.viewport().update()

    def _is_dark(self) -> bool:
        return self._dark

    def _chrome_dark(self) -> bool:
        """True when Windows itself is using a dark window theme."""
        app = QApplication.instance()
        palette = app.palette() if app is not None else self.palette()
        return palette.color(QPalette.ColorRole.Window).lightness() < 128

    _dark = False

    def set_dark(self, on: bool):
        """Switch the desk and paper colours (text colours stay with the doc)."""
        self._dark = bool(on)
        pal = self.palette()
        pal.setColor(QPalette.ColorRole.Base, Qt.GlobalColor.transparent)
        pal.setColor(QPalette.ColorRole.Window,
                     QColor("#262629") if (self._dark or self._chrome_dark())
                     else QColor("#8b8d91"))
        pal.setColor(QPalette.ColorRole.Text,
                     QColor("#e8e8e8") if self._dark else QColor("#1a1a1a"))
        self.setPalette(pal)
        self.viewport().update()

    # ------------------------------------------------------------------
    # editing helpers
    # ------------------------------------------------------------------
    def insert_page_break(self):
        cur = self.textCursor()
        cur.beginEditBlock()
        cur.insertBlock()
        fmt = cur.blockFormat()
        fmt.setPageBreakPolicy(
            QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        cur.setBlockFormat(fmt)
        cur.endEditBlock()
        self.setTextCursor(cur)

    def go_to_page(self, number: int):
        g = self._geom
        if g is None:
            return
        number = max(1, min(self.page_count(), int(number)))
        y = (number - 1) * g.ps_h + g.paper_dy
        self.verticalScrollBar().setValue(int(y - g.gap / 2))
        cur = self.cursorForPosition(QPointF(10, 10).toPoint())
        self.setTextCursor(cur)

    def wheelEvent(self, event):
        if event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.set_zoom(self._zoom + (10 if event.angleDelta().y() > 0 else -10))
            event.accept()
            return
        super().wheelEvent(event)
        self._emit_page()

    def scrollContentsBy(self, dx, dy):
        super().scrollContentsBy(dx, dy)
        self.viewport().update()
        self._emit_page()

    # ------------------------------------------------------------------
    # pictures and links
    # ------------------------------------------------------------------
    IMAGE_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif",
                 ".tiff")

    def canInsertFromMimeData(self, source):
        return (source.hasImage() or source.hasUrls()
                or super().canInsertFromMimeData(source))

    def insertFromMimeData(self, source):
        if source.hasImage():
            image = source.imageData()
            if isinstance(image, QImage) and not image.isNull():
                self.insert_image(image, f"pasted_{id(image)}")
                return
        if source.hasUrls():
            for url in source.urls():
                path = url.toLocalFile()
                if path and os.path.splitext(path)[1].lower() in self.IMAGE_EXT:
                    image = QImage(path)
                    if not image.isNull():
                        self.insert_image(image, path)
                        return
        super().insertFromMimeData(source)

    def insert_image(self, image: QImage, name: str):
        """Insert a picture, scaled down to fit inside the page margins."""
        g = self._geom or self._compute()
        usable = (g.ps_w - 2 * g.dm) * 100.0 / max(1, self._zoom)
        if image.width() > usable:
            image = image.scaledToWidth(
                int(usable), Qt.TransformationMode.SmoothTransformation)
        self.document().addResource(QTextDocument.ResourceType.ImageResource,
                                    QUrl(name), image)
        fmt = QTextImageFormat()
        fmt.setName(name)
        fmt.setWidth(image.width())
        fmt.setHeight(image.height())
        self.textCursor().insertImage(fmt)

    def mouseMoveEvent(self, event):
        anchor = self.anchorAt(event.position().toPoint())
        self.viewport().setCursor(Qt.CursorShape.PointingHandCursor if anchor
                                  else Qt.CursorShape.IBeamCursor)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        anchor = self.anchorAt(event.position().toPoint())
        if anchor and event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            QDesktopServices.openUrl(QUrl(anchor))
        super().mouseReleaseEvent(event)
        self._emit_page()


    # ------------------------------------------------------------------
    # autoformat
    # ------------------------------------------------------------------
    CODE_BACKGROUND_LIGHT = "#f2f3f5"
    CODE_BACKGROUND_DARK = "#2b2d31"
    CODE_FONTS = ["Consolas", "Cascadia Mono", "DejaVu Sans Mono",
                  "Courier New", "monospace"]

    def in_code_block(self) -> bool:
        return bool(self.textCursor().blockFormat().property(CODE_BLOCK_PROPERTY))

    def set_code_block(self, on: bool, cursor=None):
        """Turn the cursor's paragraph into a code block, or back again."""
        cursor = cursor or self.textCursor()
        cursor.beginEditBlock()
        block = QTextBlockFormat()
        char = QTextCharFormat()
        if on:
            block.setProperty(CODE_BLOCK_PROPERTY, True)
            block.setBackground(QColor(self.CODE_BACKGROUND_DARK if self._dark
                                       else self.CODE_BACKGROUND_LIGHT))
            block.setLeftMargin(14)
            block.setRightMargin(14)
            block.setTopMargin(6)
            block.setBottomMargin(6)
            block.setIndent(0)
            block.setTextIndent(0)
            char.setFontFamilies(self.CODE_FONTS)
            char.setFontFixedPitch(True)
            char.setFontPointSize(max(8.0, (self.document().defaultFont()
                                            .pointSizeF() or 11) - 1))
            char.setFontWeight(QFont.Weight.Normal)
            char.setFontItalic(False)
            # also shade the runs, so the block survives export to .docx,
            # .rtf and .odt, which carry run shading rather than paragraph
            char.setBackground(QColor(self.CODE_BACKGROUND_DARK if self._dark
                                      else self.CODE_BACKGROUND_LIGHT))
        else:
            block.setProperty(CODE_BLOCK_PROPERTY, False)
            block.setBackground(Qt.BrushStyle.NoBrush)
            block.setLeftMargin(0)
            block.setRightMargin(0)
            block.setTopMargin(0)
            block.setBottomMargin(6)
            base = self.document().defaultFont()
            char.setFontFamilies([base.family()])
            char.setFontFixedPitch(False)
            char.setFontPointSize(base.pointSizeF() or 11)
            char.setBackground(Qt.BrushStyle.NoBrush)
        cursor.mergeBlockFormat(block)
        # the whole paragraph changes, and so does anything typed next
        line = QTextCursor(cursor)
        line.select(QTextCursor.SelectionType.BlockUnderCursor)
        line.mergeCharFormat(char)
        cursor.mergeCharFormat(char)
        cursor.endEditBlock()
        self.setTextCursor(cursor)
        self.setCurrentCharFormat(char)

    def _autoformat(self, event) -> bool:
        """Markdown-style shortcuts while typing. True if the key was used."""
        cursor = self.textCursor()
        text = cursor.block().text()
        in_code = self.in_code_block()

        # ``` opens a code block, and closes one from inside
        if event.text() == "`" and not cursor.hasSelection():
            before = text[:cursor.positionInBlock()]
            if before == "``":
                cursor.beginEditBlock()
                cursor.movePosition(QTextCursor.MoveOperation.StartOfBlock,
                                    QTextCursor.MoveMode.KeepAnchor)
                cursor.removeSelectedText()
                cursor.endEditBlock()
                if in_code:
                    self._leave_code_block(cursor)
                else:
                    self.set_code_block(True, cursor)
                return True
            return False

        if not in_code:
            return False

        key = event.key()
        if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if event.modifiers() & (Qt.KeyboardModifier.ControlModifier
                                    | Qt.KeyboardModifier.ShiftModifier):
                self._leave_code_block(cursor)       # Ctrl/Shift+Enter: get out
                return True
            if not text.strip():
                # a second Enter on an empty line ends the block, as in chat
                # apps and editors people already know
                self._leave_code_block(cursor)
                return True
            return False

        if key == Qt.Key.Key_Tab:
            cursor.insertText("    ")
            return True

        if (key == Qt.Key.Key_Backspace and not cursor.hasSelection()
                and cursor.positionInBlock() == 0 and not text):
            self.set_code_block(False, cursor)
            return True
        return False

    def _leave_code_block(self, cursor):
        """Finish a code block and carry on in ordinary text below it."""
        cursor.beginEditBlock()
        if cursor.block().text().strip():
            cursor.movePosition(QTextCursor.MoveOperation.EndOfBlock)
            cursor.insertBlock()
        cursor.endEditBlock()
        self.set_code_block(False, cursor)

    def keyPressEvent(self, event):
        if self._autoformat(event):
            return
        super().keyPressEvent(event)


# ==========================================================================
# ruler
# ==========================================================================
class PageRuler(QWidget):
    """The horizontal ruler above the page: paper, margins and the indent
    markers for the current paragraph, which can be dragged like in Word."""

    HEIGHT = 24
    HANDLE = 9

    def __init__(self, canvas: PageCanvas, parent=None):
        super().__init__(parent)
        self.canvas = canvas
        self.setFixedHeight(self.HEIGHT)
        self.setMouseTracking(True)
        self._drag = None
        self._units = "in"
        canvas.cursorPositionChanged.connect(self.update)
        canvas.horizontalScrollBar().valueChanged.connect(self.update)
        canvas.zoomChanged.connect(lambda *_: self.update())

    def set_units(self, units: str):
        self._units = "cm" if units == "cm" else "in"
        self.update()

    # -- geometry ------------------------------------------------------
    def _metrics(self):
        g = canvas_geom = self.canvas._geom
        if g is None:
            return None
        origin = (self.canvas.viewportMargins().left()
                  - self.canvas.horizontalScrollBar().value()
                  + self.canvas.frameWidth())
        paper_left = origin + g.paper_x
        return g, paper_left

    def _indents(self):
        """(first-line, left, right) indents of the cursor's paragraph, px."""
        fmt = self.canvas.textCursor().blockFormat()
        scale = self.canvas._geom.scale / BASE_DPI
        left = (fmt.leftMargin() + fmt.indent() * 0.5 * BASE_DPI) * scale
        first = fmt.textIndent() * scale
        right = fmt.rightMargin() * scale
        return first, left, right

    # -- painting ------------------------------------------------------
    def paintEvent(self, _event):
        m = self._metrics()
        p = QPainter(self)
        chrome = self.canvas._chrome_dark() or self.canvas._is_dark()
        paper_dark = self.canvas._is_dark()
        p.fillRect(self.rect(), self.palette().color(QPalette.ColorRole.Window))
        if m is None:
            return
        g, paper_left = m
        content = QColor("#1e1e1e") if paper_dark else QColor("#ffffff")
        edge = QColor("#555") if chrome else QColor("#c9cbce")
        ink = QColor("#cfd2d6") if chrome else QColor("#5a5c60")

        band = QRectF(paper_left, 4, g.page_w, self.HEIGHT - 11)
        p.setPen(QPen(edge, 1))
        p.setBrush(QColor("#45454a") if chrome else QColor("#dcdee1"))
        p.drawRect(band)
        inner = QRectF(paper_left + g.left, 4,
                       max(1.0, g.page_w - g.left - g.right), self.HEIGHT - 11)
        p.setBrush(content)
        p.drawRect(inner)

        # ticks, numbered every whole unit, measured from the left margin
        step = g.scale if self._units == "in" else g.scale / 2.54
        p.setPen(QPen(ink, 1))
        font = p.font()
        font.setPointSizeF(6.5)
        p.setFont(font)
        zero = paper_left + g.left
        i = 0
        while True:
            for sign in (1, -1):
                if sign < 0 and i == 0:
                    continue
                x = zero + sign * i * step
                if x < paper_left - 2 or x > paper_left + g.page_w + 2:
                    continue
                if x < -20 or x > self.width() + 20:
                    continue
                if i:
                    p.drawText(QRectF(x - 12, 5, 24, self.HEIGHT - 12),
                               int(Qt.AlignmentFlag.AlignCenter), str(i))
                for q in (0.25, 0.5, 0.75):
                    tx = x + sign * q * step
                    h = 4 if q == 0.5 else 2
                    if paper_left < tx < paper_left + g.page_w:
                        p.drawLine(QPointF(tx, self.HEIGHT / 2 - h / 2),
                                   QPointF(tx, self.HEIGHT / 2 + h / 2))
            i += 1
            if zero + i * step > self.width() + 40 and zero - i * step < -40:
                break

        for name, x, on_top in self._handles():
            self._draw_marker(p, x, on_top, ink)

    def _draw_marker(self, p: QPainter, x: float, top: bool, ink: QColor):
        from PySide6.QtGui import QPolygonF
        s = 5.0
        y = 3.0 if top else self.HEIGHT - 3.0
        d = s if top else -s
        poly = QPolygonF([QPointF(x - s, y), QPointF(x + s, y),
                          QPointF(x, y + d)])
        p.setPen(QPen(ink.darker(130), 1))
        p.setBrush(QColor("#d0d0d0") if self.canvas._chrome_dark()
                   else QColor("#ffffff"))
        p.drawPolygon(poly)

    # -- dragging ------------------------------------------------------
    def _handles(self):
        """Each marker as (name, x, on_top).

        The first-line and left-indent markers sit at the same x whenever a
        paragraph has no first-line indent, so the half of the ruler the
        pointer is in decides which one is meant: the first-line marker is
        the one hanging from the top, the left-indent marker stands on the
        bottom.
        """
        m = self._metrics()
        if m is None:
            return []
        g, paper_left = m
        first, left, right = self._indents()
        zero = paper_left + g.left
        return [("first", zero + left + first, True),
                ("left", zero + left, False),
                ("right", paper_left + g.page_w - g.right - right, False)]

    def _margin_edges(self):
        """The two margin boundaries, where the shaded band meets the page."""
        m = self._metrics()
        if m is None:
            return []
        g, paper_left = m
        return [("margin-left", paper_left + g.left),
                ("margin-right", paper_left + g.page_w - g.right)]

    def _hit(self, x: float, y: float):
        """What is under the pointer.

        The indent triangles sit against the top and bottom edges of the
        ruler; the band between them belongs to the margin boundaries, so
        both can be grabbed even where they line up at the same x.
        """
        band = self.HEIGHT / 3.0
        if band <= y <= self.HEIGHT - band:
            for name, mx in self._margin_edges():
                if abs(mx - x) <= self.HANDLE - 2:
                    return name

        on_top = y < self.HEIGHT / 2
        best, best_dx = None, self.HANDLE + 1
        for name, hx, top in self._handles():
            dx = abs(hx - x)
            if dx > self.HANDLE:
                continue
            if top != on_top:
                dx += self.HANDLE * 0.75      # wrong half: only a fallback
            if dx < best_dx:
                best, best_dx = name, dx
        if best is None:
            for name, mx in self._margin_edges():
                if abs(mx - x) <= self.HANDLE - 2:
                    return name
        return best

    def mousePressEvent(self, event):
        pos = event.position()
        self._drag = self._hit(pos.x(), pos.y())
        if self._drag is not None:
            self.canvas.setFocus()
            event.accept()

    def mouseMoveEvent(self, event):
        pos = event.position()
        if self._drag is None:
            hit = self._hit(pos.x(), pos.y())
            if hit is None:
                self.setCursor(Qt.CursorShape.ArrowCursor)
                self.setToolTip("")
            else:
                self.setCursor(Qt.CursorShape.SplitHCursor
                               if hit.startswith("margin-")
                               else Qt.CursorShape.SizeHorCursor)
                self.setToolTip({
                    "margin-left": "Drag to change the left page margin",
                    "margin-right": "Drag to change the right page margin",
                    "first": "First-line indent",
                    "left": "Left indent",
                    "right": "Right indent",
                }.get(hit, ""))
            return
        self._apply_drag(pos.x())
        event.accept()

    def _apply_drag(self, x: float):
        m = self._metrics()
        if m is None:
            return
        g, paper_left = m
        if self._drag.startswith("margin-"):
            self._drag_margin(x, g, paper_left)
            return
        scale = g.scale / BASE_DPI          # ruler pixels -> document pixels
        snap = g.scale / 8.0                # eighth of an inch, like Word
        usable = g.page_w - g.left - g.right
        zero = paper_left + g.left
        first, left, right = self._indents()

        cursor = self.canvas.textCursor()
        fmt = QTextBlockFormat()
        if self._drag == "right":
            value = (paper_left + g.page_w - g.right) - x
            value = max(0.0, min(usable - left - 24, round(value / snap) * snap))
            fmt.setRightMargin(value / scale)
        elif self._drag == "left":
            value = max(0.0, min(usable - right - 24,
                                 round((x - zero) / snap) * snap))
            # keep the first line where it is relative to the paragraph
            fmt.setIndent(0)
            fmt.setLeftMargin(value / scale)
            fmt.setTextIndent(first / scale)
        else:                                # first-line indent
            value = round((x - zero - left) / snap) * snap
            value = max(-left, min(usable - left - right - 24, value))
            fmt.setTextIndent(value / scale)

        # apply to every paragraph the user has selected, not just one
        cursor.beginEditBlock()
        if cursor.hasSelection():
            start, end = cursor.selectionStart(), cursor.selectionEnd()
            walk = QTextCursor(self.canvas.document())
            walk.setPosition(start)
            while True:
                walk.mergeBlockFormat(fmt)
                block = walk.block().next()
                if not block.isValid() or block.position() > end:
                    break
                walk.setPosition(block.position())
        else:
            cursor.mergeBlockFormat(fmt)
        cursor.endEditBlock()
        self.canvas.setTextCursor(cursor)
        self.canvas.viewport().update()
        self.update()

    def _drag_margin(self, x: float, g, paper_left: float):
        """Drag a page margin, the way the ruler does in Word."""
        page = self.canvas.page
        step = 0.125                              # eighth of an inch
        if self._drag == "margin-left":
            inches = (x - paper_left) / g.scale
            limit = page.width_in - page.margin_right - 0.5
            page.margin_left = max(0.0, min(limit, round(inches / step) * step))
        else:
            inches = (paper_left + g.page_w - x) / g.scale
            limit = page.width_in - page.margin_left - 0.5
            page.margin_right = max(0.0, min(limit, round(inches / step) * step))
        self.canvas.set_page_setup(page)
        self.update()
        window = self.window()
        if hasattr(window, "statusBar"):
            window.statusBar().showMessage(
                f"Margins: left {page.margin_left:.2f}in, "
                f"right {page.margin_right:.2f}in", 2000)

    def mouseReleaseEvent(self, _event):
        self._drag = None

    def mouseDoubleClickEvent(self, event):
        """Double-clicking the ruler clears the paragraph's indents."""
        if self._hit(event.position().x(), event.position().y()) is None:
            return
        fmt = QTextBlockFormat()
        fmt.setLeftMargin(0)
        fmt.setRightMargin(0)
        fmt.setTextIndent(0)
        fmt.setIndent(0)
        cursor = self.canvas.textCursor()
        cursor.mergeBlockFormat(fmt)
        self.canvas.setTextCursor(cursor)
        self.update()
