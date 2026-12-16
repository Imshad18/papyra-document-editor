"""Capture the screenshots used in the README.

Run after any change to the interface, so the README never shows a build
that no longer exists:

    python build_tools/make_screenshots.py

Notes for anyone editing this:

* It must run on a real platform plugin. The offscreen plugin has no
  fonts and renders every character as an empty box.
* It sets Qt's colour scheme rather than a hand-made palette. The icon
  ink colour is taken from the desktop's scheme, so setting only the
  palette gives light icons on a light toolbar.
* Each window is shown briefly and grabbed, then closed.
"""
from __future__ import annotations

import os
import sys
import time

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, REPO)
os.environ.pop("QT_QPA_PLATFORM", None)

from PySide6.QtCore import Qt                                  # noqa: E402
from PySide6.QtGui import QPalette                             # noqa: E402
from PySide6.QtWidgets import (QApplication,                    # noqa: E402
                               QListWidgetItem)

OUT = os.path.join(REPO, "docs", "screenshots")

SAMPLE = """
<h1>Quarterly Business Review</h1>
<p style="color:#555"><i>Prepared by Shadab &nbsp;&middot;&nbsp; Q3 2026</i></p>
<h2>Summary</h2>
<p>Revenue grew <b>18%</b> against the previous quarter, driven mainly by the
new subscription tier. Operating costs stayed flat, so the margin improved by
just over four points. The three items below need a decision before the end of
the month.</p>
<ul>
<li>Renew the data-centre contract, or move the remaining workloads.</li>
<li>Approve headcount for two support engineers.</li>
<li>Sign off the revised pricing page.</li>
</ul>
<h2>Numbers</h2>
<table border="1" cellspacing="0" cellpadding="6"
       style="border-collapse:collapse;width:100%">
<tr style="background-color:#eef0fb"><td><b>Region</b></td><td><b>Revenue</b></td>
<td><b>Change</b></td></tr>
<tr><td>Europe</td><td>&pound;1,284,000</td><td style="color:#1a7f4b">+22%</td></tr>
<tr><td>North America</td><td>&pound;2,015,500</td><td style="color:#1a7f4b">+14%</td></tr>
<tr><td>Asia Pacific</td><td>&pound;642,900</td><td style="color:#b03030">-3%</td></tr>
</table>
<h2>Risks</h2>
<p>The Asia Pacific dip is the one number worth watching. It follows the pricing
change in July and has not recovered, so the revised pricing page should be
treated as urgent rather than routine.</p>
<p>Everything else is tracking to plan.</p>
"""

#: A screenshot must never show the machine's real recent files. Those are
#: someone's private documents, clients and folder names, and a screenshot
#: in a public README publishes all of it. The start screen is captured
#: against this made-up list instead, and the real one is put back after.
DEMO_RECENT = [
    "C:\\Users\\You\\Documents\\Quarterly Business Review.docx",
    "C:\\Users\\You\\Documents\\Revenue 2026.xlsx",
    "C:\\Users\\You\\Documents\\Product Handbook.pdf",
    "C:\\Users\\You\\Documents\\Meeting notes.docx",
    "C:\\Users\\You\\Documents\\Expenses.csv",
    "C:\\Users\\You\\Documents\\Contract draft.rtf",
]

SHEET_ROWS = [
    ["Region", "Q1", "Q2", "Q3", "Total"],
    ["Europe", "980000", "1120000", "1284000", "=SUM(B2:D2)"],
    ["North America", "1740000", "1865000", "2015500", "=SUM(B3:D3)"],
    ["Asia Pacific", "701000", "662000", "642900", "=SUM(B4:D4)"],
    ["Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)", "=SUM(E2:E4)"],
]


def main() -> int:
    os.makedirs(OUT, exist_ok=True)
    app = QApplication([])
    app.setStyle("Fusion")

    from papyra import icons, settings
    from papyra.app import AppContext
    from papyra.sheetwin import SheetWindow
    from papyra.wordwin import WordWindow

    # the capture flips a few preferences; put the user's own back after
    touched = ("ui/dark", "writer/zoom", "writer/ruler", "recentFiles")
    saved = {key: settings.get(key) for key in touched}

    def shot(name, scheme, build, width=1440, height=940):
        app.styleHints().setColorScheme(scheme)
        for _ in range(6):
            app.processEvents()
        icons._cache.clear()
        icons.set_theme(scheme == Qt.ColorScheme.Dark)

        window = build(AppContext(app))
        window.resize(width, height)
        window.move(40, 40)
        window.show()
        window.raise_()
        window.activateWindow()
        for _ in range(12):
            app.processEvents()
        time.sleep(0.6)
        for _ in range(12):
            app.processEvents()

        pixmap = window.grab()
        path = os.path.join(OUT, name)
        pixmap.save(path)
        print(f"wrote {path}  {pixmap.width()}x{pixmap.height()}  "
              f"ink {icons.INK}  window "
              f"{app.palette().color(QPalette.ColorRole.Window).name()}")
        window.close()

    def writer(ctx, dark_page):
        settings.put("ui/dark", dark_page)
        settings.put("writer/zoom", 100)
        settings.put("writer/ruler", True)
        win = WordWindow(ctx)
        win.editor.setHtml(SAMPLE)
        win.editor.set_zoom(100)
        win.setWindowTitle("Quarterly Business Review.docx - Papyra Writer")
        return win

    def sheets(ctx):
        win = SheetWindow(ctx)
        sheet = win.wb.sheets[win.wb.active]
        for r, row in enumerate(SHEET_ROWS):
            for c, value in enumerate(row):
                sheet.set_raw(r, c, value)
        win.model.layoutChanged.emit()
        win.setWindowTitle("Revenue.xlsx - Papyra Sheets")
        return win

    shot("writer-light.png", Qt.ColorScheme.Light, lambda c: writer(c, False))
    shot("writer-dark.png", Qt.ColorScheme.Dark, lambda c: writer(c, True))
    shot("sheets-light.png", Qt.ColorScheme.Light, sheets, 1440, 820)

    def start_screen(ctx):
        # swap in the made-up list before the screen is built
        settings.put("recentFiles", DEMO_RECENT)
        ctx.show_start_screen()
        screen = ctx.start_screen
        screen.recent.clear()
        for path in DEMO_RECENT:
            item = QListWidgetItem(os.path.basename(path))
            item.setData(Qt.ItemDataRole.UserRole, path)
            item.setData(Qt.ItemDataRole.UserRole + 1, os.path.dirname(path))
            ext = os.path.splitext(path)[1].lower()
            if ext == ".pdf":
                item.setIcon(icons.pdf_icon())
            elif ext in (".xlsx", ".csv"):
                item.setIcon(icons.grid_icon())
            else:
                item.setIcon(icons.doc_icon(letter="W"))
            screen.recent.addItem(item)
        screen.recent.setCurrentRow(-1)
        return screen

    shot("start-dark.png", Qt.ColorScheme.Dark, start_screen, 940, 680)
    shot("start-light.png", Qt.ColorScheme.Light, start_screen, 940, 680)

    for key, value in saved.items():
        if value is None:
            settings.store().remove(key)
        else:
            settings.put(key, value)
    print("restored:", {k: v for k, v in saved.items()})
    return 0


if __name__ == "__main__":
    sys.exit(main())
