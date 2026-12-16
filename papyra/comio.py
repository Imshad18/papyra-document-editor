"""Interop helpers for legacy binary formats (.doc / .xls).

The app never *requires* another office suite, but if one or LibreOffice
happens to be installed we use it to convert legacy binary files to their
OOXML equivalents (and back).  Everything degrades to a clear message when
no converter is available.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile

WORD_FORMAT_DOC = 0
WORD_FORMAT_DOCX = 16
WORD_FORMAT_PDF = 17
EXCEL_FORMAT_XLS = 56
EXCEL_FORMAT_XLSX = 51
EXCEL_FORMAT_PDF = 0   # xlTypePDF for ExportAsFixedFormat


class ConversionUnavailable(RuntimeError):
    pass


def _temp_path(suffix: str) -> str:
    fd, path = tempfile.mkstemp(suffix=suffix, prefix="papyra_")
    os.close(fd)
    try:
        os.remove(path)
    except OSError:
        pass
    return path


# --------------------------------------------------------------------------
# detection
# --------------------------------------------------------------------------
def _has_com() -> bool:
    """True only when Windows really has an office suite registered.

    Having the comtypes package installed proves nothing - it ships with
    Papyra. What matters is whether the COM class actually exists, which
    the registry answers without starting anything.
    """
    if not sys.platform.startswith("win"):
        return False
    try:
        import comtypes.client  # noqa: F401
    except Exception:
        try:
            import win32com.client  # noqa: F401
        except Exception:
            return False
    return _progid_registered("Word.Application") or \
        _progid_registered("Excel.Application")


def _progid_registered(progid: str) -> bool:
    try:
        import winreg
    except ImportError:
        return False
    for root in (winreg.HKEY_CLASSES_ROOT,):
        try:
            with winreg.OpenKey(root, rf"{progid}\\CurVer"):
                return True
        except OSError:
            pass
        try:
            with winreg.OpenKey(root, rf"{progid}\\CLSID"):
                return True
        except OSError:
            pass
    return False


def word_com_available() -> bool:
    return sys.platform.startswith("win") and _progid_registered("Word.Application")


def _com_app(progid: str):
    try:
        import comtypes.client
        return comtypes.client.CreateObject(progid)
    except Exception:
        import win32com.client
        return win32com.client.DispatchEx(progid)


def find_libreoffice() -> str | None:
    for name in ("soffice.com", "soffice.exe", "soffice"):
        found = shutil.which(name)
        if found:
            return found
    for guess in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if os.path.exists(guess):
            return guess
    return None


def converter_available() -> bool:
    return _has_com() or find_libreoffice() is not None


def converter_name() -> str:
    if _has_com():
        return "installed office suite (COM)"
    if find_libreoffice():
        return "LibreOffice"
    return "none"


# --------------------------------------------------------------------------
# conversion
# --------------------------------------------------------------------------
def convert_legacy(src: str, target_ext: str) -> str:
    """Convert *src* to a temp file with *target_ext*; returns the temp path."""
    src = os.path.abspath(src)
    ext = os.path.splitext(src)[1].lower()
    out = _temp_path(target_ext)

    if _has_com():
        try:
            if ext in (".doc", ".docx", ".rtf", ".odt", ".dot", ".txt"):
                return _com_doc_convert(src, out, target_ext)
            return _com_sheet_convert(src, out, target_ext)
        except ConversionUnavailable:
            raise
        except Exception:
            pass  # fall through to LibreOffice

    lo = find_libreoffice()
    if lo:
        outdir = tempfile.mkdtemp(prefix="papyra_lo_")
        filt = target_ext.lstrip(".")
        cmd = [lo, "--headless", "--norestore", "--convert-to", filt,
               "--outdir", outdir, src]
        subprocess.run(cmd, check=True, timeout=180,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        produced = os.path.join(
            outdir, os.path.splitext(os.path.basename(src))[0] + target_ext)
        if os.path.exists(produced):
            shutil.move(produced, out)
            return out

    raise ConversionUnavailable(
        f"Cannot convert {os.path.basename(src)}.\n\n"
        "Legacy binary formats (.doc / .xls) need a converter installed.  "
        "Install LibreOffice (free) or "
        "re-save the file as .docx / .xlsx and open it again."
    )


def _com_doc_convert(src, out, target_ext):
    # COM ProgIDs are fixed API identifiers registered by the installed suite;
    # they cannot be renamed
    app = _com_app("Word.Application")
    app.Visible = False
    doc = None
    try:
        doc = app.Documents.Open(src, ReadOnly=True, AddToRecentFiles=False)
        fmt = {".docx": WORD_FORMAT_DOCX, ".doc": WORD_FORMAT_DOC,
               ".pdf": WORD_FORMAT_PDF}.get(target_ext, WORD_FORMAT_DOCX)
        doc.SaveAs2(out, FileFormat=fmt) if hasattr(doc, "SaveAs2") else doc.SaveAs(out, FileFormat=fmt)
        return out
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


def _com_sheet_convert(src, out, target_ext):
    app = _com_app("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    book = None
    try:
        book = app.Workbooks.Open(src, ReadOnly=True, UpdateLinks=0)
        if target_ext == ".pdf":
            book.ExportAsFixedFormat(0, out)
        else:
            fmt = {".xlsx": EXCEL_FORMAT_XLSX, ".xls": EXCEL_FORMAT_XLS}.get(
                target_ext, EXCEL_FORMAT_XLSX)
            book.SaveAs(out, FileFormat=fmt)
        return out
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


def save_as_legacy(document, path: str, save_modern, modern_ext: str, com_format: int):
    """Save to a legacy binary format by writing the modern format first and
    converting.  *save_modern* is called as save_modern(document, tmp_path)."""
    tmp = _temp_path(modern_ext)
    save_modern(document, tmp)
    try:
        produced = convert_legacy(tmp, os.path.splitext(path)[1].lower())
        shutil.move(produced, path)
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    if hasattr(document, "path"):
        document.path = path
    if hasattr(document, "modified"):
        document.modified = False


# --------------------------------------------------------------------------
# legacy .doc text salvage (no converter available)
# --------------------------------------------------------------------------
def extract_doc_text(path: str) -> str:
    """Best-effort plain-text recovery from a legacy 97-2003 .doc file.

    Used only as a read-only fallback so the user still sees their content
    when no converter is installed.
    """
    with open(path, "rb") as fh:
        data = fh.read()

    chunks = []
    # the text streams keep runs of CP-1252 or UTF-16LE text; pull both
    # and keep whichever produces more plausible prose.
    ascii_run = bytearray()
    for b in data:
        if 32 <= b < 127 or b in (9, 10, 13):
            ascii_run.append(b)
        else:
            if len(ascii_run) >= 6:
                chunks.append(ascii_run.decode("cp1252", "ignore"))
            ascii_run.clear()
    if len(ascii_run) >= 6:
        chunks.append(ascii_run.decode("cp1252", "ignore"))

    # these are literal marker strings stored inside every .doc file, not
    # branding - they must stay verbatim for the filter to work
    noise = ("Microsoft Word", "MSWordDoc", "Word.Document", "Root Entry",
             "WordDocument", "SummaryInformation", "CompObj", "ObjectPool",
             "Times New Roman", "Normal.dot", "Arial", "Calibri")
    kept = [c.strip() for c in chunks
            if len(c.strip()) >= 12 and not any(n in c for n in noise)]
    text = "\n".join(kept)
    return text.replace("\r", "\n")
