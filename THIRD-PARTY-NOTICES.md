# Third-party notices

Papyra itself is MIT-licensed (see `LICENSE`). It depends on the following
components, each under its own licence. This file lists them so that binary
releases of Papyra satisfy their attribution requirements.

| Component | Licence | Used for |
| --- | --- | --- |
| [Qt for Python (PySide6)](https://www.qt.io/qt-for-python) and the underlying Qt libraries | LGPL v3 | the entire user interface, printing and PDF output |
| [Qt PDF](https://doc.qt.io/qt-6/qtpdf-index.html) (`Qt6Pdf`, part of PySide6) | LGPL v3 | rendering and searching `.pdf` files in the PDF reader |
| [PDFium](https://pdfium.googlesource.com/pdfium/) — bundled inside Qt PDF | BSD 3-Clause | the PDF rasteriser Qt PDF is built on |
| [python-docx](https://github.com/python-openxml/python-docx) | MIT | reading and writing `.docx` |
| [openpyxl](https://openpyxl.readthedocs.io/) | MIT | reading and writing `.xlsx` |
| [xlrd](https://github.com/python-excel/xlrd) | BSD 3-Clause | reading legacy `.xls` |
| [Pillow](https://python-pillow.org/) | MIT-CMU (HPND) | image handling |
| [lxml](https://lxml.de/) | BSD 3-Clause | XML parsing behind python-docx |
| [comtypes](https://github.com/enthought/comtypes) | MIT | optional COM automation for legacy formats |
| [PyInstaller](https://pyinstaller.org/) | GPL v2 with the bootloader exception | build tooling only |

## LGPL compliance for binary releases

Qt is used under the **LGPL v3**, which is why Papyra links it dynamically and
never modifies it. If you distribute a built copy of Papyra — the PyInstaller
`dist\Papyra` folder or a Setup.exe made from it — the LGPL requires that
recipients be able to replace the Qt libraries with their own version. Papyra
is distributed in a form that already allows this:

* Qt ships as separate, unmodified `.dll` and `.pyd` files inside the
  application folder, so a user can swap them out and re-run the app;
* the app is a **onedir** PyInstaller build, never a single-file archive, so
  those files stay directly accessible;
* Qt is unmodified — anyone wanting its source can obtain it from
  <https://download.qt.io/> or via `pip download PySide6`.

Ship this file alongside any binary release, and keep the onedir layout. A
single-file (`--onefile`) build would make the relinking requirement much
harder to satisfy, so the build is deliberately not configured that way.

PyInstaller's own GPL licence does **not** apply to programs it packages — its
bootloader carries an explicit exception permitting the resulting executable to
be released under any licence.
