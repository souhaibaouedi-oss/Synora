from __future__ import annotations

import os
import sys
import ctypes

os.environ["QTWEBENGINE_CHROMIUM_FLAGS"] = (
    "--disable-gpu --disable-gpu-compositing"
)
os.environ["QTWEBENGINE_DISABLE_SANDBOX"] = "1"
os.environ["QT_OPENGL"] = "software"

from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QIcon

from config import APP_ROOT, resource_path
from ui.main_window import SynoraMainWindow


def main() -> int:
    if sys.platform == "win32":
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "Synora.App"
        )

    app = QApplication(sys.argv)
    app.setApplicationName("Synora")
    app.setOrganizationName("Synora")
    app.setWindowIcon(QIcon(str(resource_path("assets/synora_icon.ico"))))
    window = SynoraMainWindow(APP_ROOT)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
