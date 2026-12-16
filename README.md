# Papyra

A free document, spreadsheet and PDF app — by Shadab.

Writer lays text out on **real pages** the way Word does: sheets of paper on a
desk, true paper size and margins, a ruler, a live page count, and page breaks
that actually break a page. It reads and writes `.docx`, `.doc`, `.rtf`, `.odt`,
`.txt`, `.md` and `.html` **on its own** — Microsoft Office and LibreOffice are
not needed for any of them. Sheets handles `.xlsx`, `.xls` and `.csv` with about
140 formulas, and the PDF reader has search, thumbnails and an outline.
Everything exports to PDF and prints.

![Papyra Writer](docs/screenshots/writer-light.png)

<details>
<summary>More screenshots</summary>

**Dark mode**

![Papyra Writer in dark mode](docs/screenshots/writer-dark.png)

**Sheets**

![Papyra Sheets](docs/screenshots/sheets-light.png)

</details>

---

## Windows

**[Download Papyra.exe](../../releases/latest)** and double-click it. That's it —
nothing to install, no Python, no setup.

To open files with it: right-click a document → *Open with* → *Choose another
app* → browse to `Papyra.exe`.

### If Windows blocks it

Windows does not recognise the publisher of a free app that has not paid for a
signing certificate, so you may see one of these.

**"Windows protected your PC" (SmartScreen)**
Click **More info** → **Run anyway**.

**"Smart App Control blocked an app that may be unsafe"**
Smart App Control is stricter and has no "run anyway" button. Use the Python
version below instead — it runs through `python.exe`, which Windows already
trusts, so it is not blocked:

```bat
git clone https://github.com/Imshad18/papyra.git
cd papyra
install-deps.bat
Papyra.bat
```

Double-click `Papyra.bat` to start it, or drop a file on it to open that file.

(You can also turn Smart App Control off in *Windows Security → App & browser
control*, but that is permanent — Windows cannot switch it back on without
reinstalling.)

---

## Linux

```bash
git clone https://github.com/Imshad18/papyra.git
cd papyra
pip install -r requirements.txt
python3 run_papyra.py
```

Open a file directly with `python3 run_papyra.py report.docx`.

Needs Python 3.10 or newer. On a bare system you may also need Qt's runtime
libraries, e.g. `sudo apt install libxcb-cursor0` on Debian or Ubuntu.

---

## Licence

MIT. Built with Python and Qt (PySide6, used under the LGPL); see
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
