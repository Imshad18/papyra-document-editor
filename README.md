# Papyra

A free, open-source document and spreadsheet editor for Windows. Opens,
edits and converts `.docx` and `.xlsx` files, and exports anything to PDF —
no other office suite required.

* **Papyra Writer** — `.docx` `.doc` `.docm` `.rtf` `.odt` `.txt` `.html`
* **Papyra Sheets** — `.xlsx` `.xlsm` `.xls` `.csv` `.tsv`
* **PDF export and printing** from both, with page setup, headers/footers and
  print preview.

After installing, Papyra appears in the Windows **Open with** menu for all of
those file types.

---

## Quick install

**Recommended for everyone.** Works whether or not Windows Smart App Control
is switched on, and never asks for administrator rights.

### 1. Install Python

Get it from [python.org/downloads](https://www.python.org/downloads/) and run
the installer. **Tick "Add python.exe to PATH"** on the first screen — this is
the one step people miss.

Already have it? Check by opening a Command Prompt and typing
`python --version`. Anything from 3.10 up is fine.

### 2. Download Papyra

Either clone it:

```bat
git clone https://github.com/Imshad18/papyra.git
cd papyra
```

or, without Git: click the green **Code** button on the repository page →
**Download ZIP**, right-click the file → **Extract All**, then open the
extracted folder.

### 3. Run the installer

Double-click **`install-source.bat`**, or run it from a Command Prompt in that
folder:

```bat
install-source.bat
```

It installs the dependencies, copies Papyra to `%LOCALAPPDATA%\Papyra`, and
creates Start-menu and desktop shortcuts. Takes a minute or two the first
time, mostly downloading Qt.

### 4. Open it

Launch **Papyra** from the desktop or Start menu, or right-click any `.docx`
or `.xlsx` file → **Open with** → **Papyra Editor**.

**To uninstall:** run `install-source.bat /uninstall` from the same folder. It
removes the shortcuts, the file-type entries and the installed copy.

---

## Other ways to install

### Build a standalone .exe

Produces a self-contained app folder that does not need Python installed:

```bat
build.bat                :: creates dist\Papyra\Papyra.exe
install-portable.bat     :: installs it, with shortcuts and file types
```

For a real Setup.exe, install [Inno Setup 6](https://jrsoftware.org/isdl.php)
and run `build.bat installer` instead, then run
`installer\Output\Papyra-1.0.0-Setup.exe`.

> **Heads-up:** Windows 11 **Smart App Control** blocks the built
> `Papyra.exe` no matter how it is signed, because it only trusts publishers
> Windows already recognises. If you hit that, use the quick install above —
> it runs the same app through Python, which is trusted. See
> ["Smart App Control blocked an app"](#smart-app-control-blocked-an-app-that-may-be-unsafe)
> below.

### Requirements to build

* Windows 10/11, 64-bit
* Python 3.10 or newer on `PATH`
* Optional: [Inno Setup 6](https://jrsoftware.org/isdl.php) for the Setup.exe
* Optional: LibreOffice — only needed for **legacy binary** `.doc` files
  (see below)

### Run from source, without building

```bat
pip install -r requirements.txt
python run_papyra.py                 :: start screen
python run_papyra.py report.docx     :: open a file
```

---

## "Smart App Control blocked an app that may be unsafe"

Smart App Control (Windows 11) is stricter than SmartScreen: it only runs
executables signed by a publisher Windows already knows and trusts. A
self-signed certificate cannot satisfy it, and there is no "run anyway"
button. Two ways forward:

1. **Install the source build** (recommended — leaves Smart App Control on):

   ```bat
   install-source.bat
   ```

   This installs Papyra to `%LOCALAPPDATA%\Papyra` as Python source and
   launches it with `pythonw.exe`, which is signed by the Python Software
   Foundation and therefore trusted. Shortcuts, "Open with" and every
   feature work exactly as with the frozen build. Needs Python 3.10+ on
   `PATH`; it installs the dependencies itself. Uninstall with
   `install-source.bat /uninstall`.
2. **Turn Smart App Control off** — *Windows Security → App & browser
   control → Smart App Control settings → Off*. Note that this is
   **one-way**: Windows cannot re-enable it without resetting or
   reinstalling the OS. Only the frozen `Papyra.exe` needs this, and option 1
   avoids it entirely.

---

## "Windows protected your PC"

Windows SmartScreen blocks every executable that is not signed by a
certificate it recognises, including one you just built yourself. Three ways
past it, cheapest first:

1. **Run it once anyway** — on the blue dialog click **More info** →
   **Run anyway**. Windows remembers the choice for that file.
2. **Sign it for this machine** (recommended) — creates a self-signed
   code-signing certificate, trusts it for your user account, and signs the
   app. No administrator rights needed:

   ```bat
   powershell -ExecutionPolicy Bypass -File build_tools\sign_local.ps1
   ```

   Re-run it after every rebuild, since signing applies to the built file.
   A self-signed certificate is only trusted on machines where it has been
   installed, so this fixes *your* PC, not other people's.
3. **Sign it for everyone** — buy a code-signing certificate from a
   certificate authority and pass it to the same script:

   ```bat
   powershell -ExecutionPolicy Bypass -File build_tools\sign_local.ps1 -PfxPath cert.pfx -PfxPassword secret
   ```

   Only a real CA-issued certificate (ideally EV) clears SmartScreen on
   machines that have never seen the app before.

The build already stamps the executable with publisher, description and
version details, so those show correctly in the file's Properties.

---

## "Open with" and default apps

The installer registers Papyra so it shows up under **Open with** without
taking over your existing defaults. You can change this at any time:

* In the app: **Tools → File Associations…** — register or remove, and jump
  straight to the Windows *Default apps* page.
* From a command line: `Papyra.exe --register` / `Papyra.exe --unregister`.
* Ticking *"Also make Papyra the default app for .docx and .xlsx"* during
  install points those two extensions at Papyra instead.

Windows may still show a "How do you want to open this file?" prompt the first
time — pick Papyra and tick *Always use this app* if you want it to stick.

---

## Papyra Writer

| Area | What's there |
| --- | --- |
| File | New, Open, Recent, Save, Save As, Export PDF, Print, Print Preview, Page Setup |
| Edit | Undo/redo, cut/copy/paste, paste as plain text, Find, Find & Replace (case, whole word, regex, wrap-around) |
| Text | Bold, italic, underline, strikethrough, subscript, superscript, font family and size, font colour, highlight, clear formatting, change case |
| Paragraph | Left/centre/right/justify, bullets, numbering, indent in/out, line spacing (1, 1.15, 1.5, 2), paragraph spacing before/after |
| Styles | Normal, Title, Heading 1–4, Quote, Code |
| Insert | Tables, pictures (file, drag-and-drop or paste), hyperlinks, page breaks, horizontal rules, date, time, symbols |
| Tables | Insert/delete rows and columns, merge and split cells, header-row shading |
| View | Zoom (Ctrl+wheel, slider), page-width layout, dark mode, read-only mode, full screen |
| Status bar | Live word and character count, cursor line/column, selection size, table cell |
| Tools | Word count (pages, words, characters, paragraphs, lines) |

Page setup covers paper size, orientation, margins, and header/footer text with
`{page}`, `{pages}`, `{title}` and `{date}` placeholders.

## Papyra Sheets

| Area | What's there |
| --- | --- |
| Workbook | Multiple sheets with tabs — add, rename, duplicate, delete, reorder |
| Editing | Formula bar with function auto-complete, name box, F2 edit, fill down/right, Ctrl+Enter fill, cut/copy/paste (interoperates with other spreadsheet apps via the clipboard), paste values only |
| Formulas | ~140 functions — maths, statistics, logic, text, date, lookup and finance — with A1/absolute/cross-sheet references, ranges, whole-column ranges and circular-reference detection |
| Formatting | Font, size, bold/italic/underline/strikethrough, font colour, fill colour, borders, horizontal alignment, wrap text, merge cells |
| Numbers | 20 built-in formats plus custom format codes, one-click percent/currency/comma, increase/decrease decimals |
| Structure | Insert/delete rows and columns, row height, column width, autofit, hide/unhide, freeze panes, gridline toggle |
| Data | AutoSum, sort ascending/descending, sort dialog with header detection, remove duplicates, transpose |
| Charts | Column, bar, line, area, pie and scatter — from the selected cells, savable as an image |
| Output | Export to PDF (active sheet, all sheets or just the selection), export to CSV, print and print preview |
| Status bar | Count, sum, average, min and max of the selection; zoom slider |

Undo and redo cover cell edits, formatting and structural changes alike.

---

## Legacy `.doc` and `.xls`

The modern formats (`.docx`, `.xlsx`) are read and written natively.

The old binary formats are handled like this:

* **`.xls`** — read natively.
* **`.doc`** — converted through LibreOffice, or through any installed
  office suite that exposes COM automation. If no converter is present,
  Papyra opens the file in **recovery mode** and shows the plain text it can
  salvage, so nothing is lost.
* **Saving** to `.doc` or `.xls` also needs one of those converters. Without
  one, save as `.docx` / `.xlsx` instead.

Installing [LibreOffice](https://www.libreoffice.org/) (free) is the simplest
way to get full legacy support. **Tools → About** shows which converter, if
any, Papyra found.

---

## Keyboard shortcuts

`Ctrl+N` new · `Ctrl+O` open · `Ctrl+S` save · `Ctrl+Shift+S` save as ·
`Ctrl+P` print · `Ctrl+Shift+P` export PDF · `Ctrl+Z`/`Ctrl+Y` undo/redo ·
`Ctrl+F`/`Ctrl+H` find/replace · `Ctrl+B`/`I`/`U` bold/italic/underline ·
`Ctrl+L`/`E`/`R`/`J` alignment · `F2` edit cell · `Alt+=` AutoSum ·
`Ctrl+D`/`Ctrl+R` fill down/right · `Ctrl+1` number format · `Ctrl+;` date ·
`Ctrl+G` go to cell · `F11` full screen · `Ctrl+0` reset zoom.

The full list is in **Help → Keyboard Shortcuts**.

---

## Project layout

```
papyra/
  app.py         application shell, window registry, start screen
  wordwin.py     Writer window
  sheetwin.py    Sheets window
  workbook.py    sheet/cell data model
  formula.py     tokenizer, parser, evaluator, function library
  numfmt.py      number-format code rendering
  sheetmodel.py  Qt model and cell delegate
  docxio.py      .docx <-> editor conversion
  xlsxio.py      .xlsx / .xls / .csv reading and writing
  pdfexport.py   PDF export and printing
  comio.py       LibreOffice / COM interop for legacy formats
  winassoc.py    Windows file-association registration
  dialogs.py     shared dialogs
  icons.py       toolbar icons, drawn at runtime
tests/smoke_test.py   headless self-test (also run by build.bat)
```

Run the self-test at any time:

```bat
python tests\smoke_test.py
```

## Licence

Papyra is released under the **MIT Licence** — see [`LICENSE`](LICENSE). You
may use, modify, redistribute and sell it, commercially or otherwise, as long
as the copyright notice travels with it.

Built by **Mohammad Shadab**.

### Third-party components

Qt for Python (PySide6, LGPL v3), python-docx (MIT), openpyxl (MIT),
xlrd (BSD 3-Clause), Pillow (MIT-CMU), lxml (BSD 3-Clause), comtypes (MIT).
Full attributions are in [`THIRD-PARTY-NOTICES.md`](THIRD-PARTY-NOTICES.md).

Qt is used under the LGPL, so it is linked dynamically and left unmodified.
If you redistribute a **built** copy, ship `THIRD-PARTY-NOTICES.md` with it
and keep the onedir layout — that is what satisfies the LGPL's relinking
requirement. The notices file explains this in full.

Papyra is an independent open-source project, not affiliated with or endorsed
by any other software vendor. It implements the openly published document and
spreadsheet file formats; product names belonging to other vendors are the
property of their respective owners.
