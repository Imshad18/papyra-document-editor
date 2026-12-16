"""Windows file-association registration (per-user, HKCU - no admin needed).

Registering does three things so the app behaves like a normal Windows
editor:

* an ``Applications\\Papyra.exe`` entry, which is what makes the app
  appear in the **Open with** list for every supported type;
* a ProgID per extension (``Papyra.docx`` etc.) with an icon and an
  open verb, so it can also be made the default;
* a Capabilities block registered in ``RegisteredApplications`` so it shows
  up under Settings > Default apps.
"""
from __future__ import annotations

import os
import sys

APP_NAME = "Papyra"
APP_DISPLAY = "Papyra Editor"
EXE_NAME = "Papyra.exe"

# (extension, ProgID, label, kind)  kind: 0 = document, 1 = sheet, 2 = pdf
SUPPORTED = [
    (".pdf", "Papyra.pdf", "PDF Document", 2),
    (".docx", "Papyra.docx", "Papyra Document", 0),
    (".doc", "Papyra.doc", "Papyra Document (Legacy)", 0),
    (".docm", "Papyra.docm", "Papyra Macro-Enabled Document", 0),
    (".rtf", "Papyra.rtf", "Rich Text Document", 0),
    (".odt", "Papyra.odt", "OpenDocument Text", 0),
    (".dotx", "Papyra.dotx", "Papyra Document Template", 0),
    (".dot", "Papyra.dot", "Word 97-2003 Template", 0),
    (".txt", "Papyra.txt", "Text Document", 0),
    (".md", "Papyra.md", "Markdown Document", 0),
    (".xlsx", "Papyra.xlsx", "Papyra Workbook", 1),
    (".xls", "Papyra.xls", "Papyra Workbook (Legacy)", 1),
    (".xlsm", "Papyra.xlsm", "Papyra Macro-Enabled Workbook", 1),
    (".csv", "Papyra.csv", "Comma Separated Values", 1),
    (".tsv", "Papyra.tsv", "Tab Separated Values", 1),
]


def is_windows() -> bool:
    return sys.platform.startswith("win")


def executable_command() -> tuple[str, str]:
    """Return (exe_path, command_template) for the running app."""
    if getattr(sys, "frozen", False):
        exe = sys.executable
        return exe, f'"{exe}" "%1"'
    # Running from source: launch through pythonw.exe so opening a file does
    # not flash a console window, even when --register was run from python.exe.
    exe = sys.executable
    head, tail = os.path.split(exe)
    if tail.lower() == "python.exe":
        gui = os.path.join(head, "pythonw.exe")
        if os.path.exists(gui):
            exe = gui
    script = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "run_papyra.py"))
    return exe, f'"{exe}" "{script}" "%1"'


def icon_path() -> str:
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}",0'
    ico = os.path.join(os.path.dirname(__file__), "..", "assets", "papyra.ico")
    ico = os.path.abspath(ico)
    if os.path.exists(ico):
        return f'"{ico}",0'
    return f'"{sys.executable}",0'


def register(all_users: bool = False) -> str:
    """Register the app.  Returns a human-readable summary."""
    if not is_windows():
        raise RuntimeError("File associations can only be registered on Windows.")
    import winreg

    root = winreg.HKEY_LOCAL_MACHINE if all_users else winreg.HKEY_CURRENT_USER
    base = r"Software\Classes"
    exe, command = executable_command()
    icon = icon_path()
    app_key = rf"{base}\Applications\{EXE_NAME}"

    def setval(path, name, value, hive=root):
        with winreg.CreateKeyEx(hive, path, 0, winreg.KEY_WRITE) as k:
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)

    # --- "Open with" application entry ---------------------------------
    setval(app_key, "FriendlyAppName", APP_DISPLAY)
    setval(rf"{app_key}\shell\open", "FriendlyAppName", APP_DISPLAY)
    setval(rf"{app_key}\shell\open\command", "", command)
    setval(rf"{app_key}\DefaultIcon", "", icon)
    with winreg.CreateKeyEx(root, rf"{app_key}\SupportedTypes", 0, winreg.KEY_WRITE) as k:
        for ext, _, _, _ in SUPPORTED:
            winreg.SetValueEx(k, ext, 0, winreg.REG_SZ, "")

    # --- ProgIDs --------------------------------------------------------
    for ext, progid, label, _kind in SUPPORTED:
        setval(rf"{base}\{progid}", "", label)
        setval(rf"{base}\{progid}", "FriendlyTypeName", label)
        setval(rf"{base}\{progid}\DefaultIcon", "", icon)
        setval(rf"{base}\{progid}\shell\open", "FriendlyAppName", APP_DISPLAY)
        setval(rf"{base}\{progid}\shell\open\command", "", command)
        setval(rf"{base}\{progid}\shell\edit\command", "", command)
        # advertise on the extension without stealing the default
        with winreg.CreateKeyEx(root, rf"{base}\{ext}\OpenWithProgids", 0,
                                winreg.KEY_WRITE) as k:
            winreg.SetValueEx(k, progid, 0, winreg.REG_NONE, b"")

    # --- Default Apps capabilities --------------------------------------
    cap = rf"Software\{APP_NAME}\Capabilities"
    setval(cap, "ApplicationName", APP_DISPLAY)
    setval(cap, "ApplicationDescription",
           "Open, read, edit and convert documents, spreadsheets and PDFs.")
    setval(cap, "ApplicationIcon", icon)
    with winreg.CreateKeyEx(root, rf"{cap}\FileAssociations", 0, winreg.KEY_WRITE) as k:
        for ext, progid, _, _ in SUPPORTED:
            winreg.SetValueEx(k, ext, 0, winreg.REG_SZ, progid)
    setval(r"Software\RegisteredApplications", APP_NAME, cap)

    _notify_shell()
    return (f"Registered {len(SUPPORTED)} file types for "
            f"{'all users' if all_users else 'the current user'}.\n\n"
            "You can now right-click any document or spreadsheet and pick "
            f"“Open with → {APP_DISPLAY}”.")


def unregister(all_users: bool = False) -> str:
    if not is_windows():
        raise RuntimeError("Only supported on Windows.")
    import winreg

    root = winreg.HKEY_LOCAL_MACHINE if all_users else winreg.HKEY_CURRENT_USER
    base = r"Software\Classes"
    removed = 0
    for ext, progid, _, _ in SUPPORTED:
        removed += _delete_tree(root, rf"{base}\{progid}")
        try:
            with winreg.OpenKey(root, rf"{base}\{ext}\OpenWithProgids", 0,
                                winreg.KEY_SET_VALUE) as k:
                winreg.DeleteValue(k, progid)
        except OSError:
            pass
    _delete_tree(root, rf"{base}\Applications\{EXE_NAME}")
    _delete_tree(root, rf"Software\{APP_NAME}")
    try:
        with winreg.OpenKey(root, r"Software\RegisteredApplications", 0,
                            winreg.KEY_SET_VALUE) as k:
            winreg.DeleteValue(k, APP_NAME)
    except OSError:
        pass
    _notify_shell()
    return f"Removed {removed} registry entries. File associations cleared."


def is_registered() -> bool:
    if not is_windows():
        return False
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            rf"Software\Classes\Applications\{EXE_NAME}\shell\open\command"):
            return True
    except OSError:
        return False


def _delete_tree(root, path) -> int:
    import winreg
    count = 0
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ) as k:
            subs = []
            i = 0
            while True:
                try:
                    subs.append(winreg.EnumKey(k, i))
                    i += 1
                except OSError:
                    break
        for sub in subs:
            count += _delete_tree(root, f"{path}\\{sub}")
        winreg.DeleteKey(root, path)
        count += 1
    except OSError:
        pass
    return count


def _notify_shell():
    """Tell Explorer the associations changed so the menu refreshes now."""
    try:
        import ctypes
        SHCNE_ASSOCCHANGED = 0x08000000
        SHCNF_IDLIST = 0x0000
        ctypes.windll.shell32.SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST,
                                             None, None)
    except Exception:
        pass
