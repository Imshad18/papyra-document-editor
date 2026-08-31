"""Regenerate assets/papyra.ico from the vector app icon."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtWidgets import QApplication

from papyra import icons

if __name__ == "__main__":
    app = QApplication(sys.argv)
    out = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                       "assets", "papyra.ico")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    icons.save_ico(out)
    print("wrote", out, os.path.getsize(out), "bytes")
