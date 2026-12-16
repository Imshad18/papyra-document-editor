# Papyra

A document, spreadsheet and PDF editor for Windows and Linux, by Shadab.

- **Writer** — pages laid out like Word: real paper size, margins on all four
  sides, a ruler, a live page count, and page breaks that break a page.
  Reads and writes `.docx`, `.doc`, `.rtf`, `.odt`, `.txt`, `.md` and `.html`
  without Microsoft Office or LibreOffice installed.
- **Sheets** — `.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, with about 140 formulas.
- **PDF reader** — search, thumbnails, outline, text extraction.
- Writer and Sheets export to PDF and print.

![Papyra Writer](docs/screenshots/writer-light.png)

<details>
<summary>Start screen, dark mode and Sheets</summary>

![Papyra start screen](docs/screenshots/start-light.png)

![Papyra Writer in dark mode](docs/screenshots/writer-dark.png)

![Papyra Sheets](docs/screenshots/sheets-light.png)

</details>

## Windows

[Download Papyra.exe](../../releases/latest) and double-click it.

To open documents with it: right-click a file → *Open with* → *Choose another
app* → browse to `Papyra.exe`.

### If Windows blocks it

The published `Papyra.exe` is signed, but with a self-signed certificate, which
Windows only trusts on a machine where that certificate has been installed. A
certificate from an authority Microsoft already knows costs money every year;
until there is one, expect these.

**"Windows protected your PC"** — click *More info*, then *Run anyway*.

**"Smart App Control blocked an app that may be unsafe"** — Smart App Control
has no *Run anyway* button, and no self-signed certificate satisfies it. Run it
from source instead; that goes through `python.exe`, which Windows already
trusts:

```bat
git clone https://github.com/Imshad18/papyra-document-editor.git
cd papyra-document-editor
install-deps.bat
Papyra.bat
```

`Papyra.bat` starts the app. Drop a file on it to open that file.

Switching Smart App Control off in *Windows Security → App & browser control*
also works, but it is permanent — Windows cannot turn it back on without a
reinstall.

## Linux

```bash
git clone https://github.com/Imshad18/papyra-document-editor.git
cd papyra-document-editor
pip install -r requirements.txt
python3 run_papyra.py
```

`python3 run_papyra.py report.docx` opens a file directly.

Needs Python 3.10 or newer. Some distributions also need Qt's runtime libraries,
for example `sudo apt install libxcb-cursor0` on Debian and Ubuntu.

## Building and signing

`build_tools/sign_local.ps1` signs a local build with a self-signed certificate
and trusts it for the current user, which removes the "unknown publisher"
warning on that machine only. Pass `-PfxPath` to use a real certificate
instead.

`.github/workflows/release.yml` builds `Papyra.exe` on every `v*` tag, runs the
test suite, and signs with [Azure Trusted
Signing](https://learn.microsoft.com/azure/trusted-signing/) when these
repository secrets are set — that is the signature SmartScreen and Smart App
Control actually accept:

```
AZURE_TENANT_ID  AZURE_CLIENT_ID  AZURE_CLIENT_SECRET
TRUSTED_SIGNING_ENDPOINT  TRUSTED_SIGNING_ACCOUNT  TRUSTED_SIGNING_PROFILE
```

Without them it still builds and publishes, unsigned.

## Licence

MIT. Built with Python and Qt (PySide6, under the LGPL) —
see [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
