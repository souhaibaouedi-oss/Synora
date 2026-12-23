from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QTimer, QUrl, Qt, Signal
from PySide6.QtGui import QCloseEvent, QDragEnterEvent, QDropEvent, QIcon
from PySide6.QtWebChannel import QWebChannel
from PySide6.QtWebEngineCore import QWebEnginePage
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import QMainWindow

from config import CACHE_DIR, GNOME_FRONTEND_DIR, resource_path
from core.cache_manager import clear_cache
from ui.bridge import SynoraBridge
from ui.styles import APP_STYLESHEET


class DropWebView(QWebEngineView):
    fileDropped = Signal(str)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        urls = event.mimeData().urls()
        local = [url.toLocalFile() for url in urls if url.isLocalFile()]
        if local:
            self.fileDropped.emit(local[0])
            event.acceptProposedAction()
        else:
            super().dropEvent(event)


class SynoraMainWindow(QMainWindow):
    def __init__(self, app_root: Path) -> None:
        super().__init__()
        self.setWindowTitle("Synora")
        self.setMinimumSize(680, 760)
        self.resize(680, 920)
        self.setStyleSheet(APP_STYLESHEET)
        self.setWindowIcon(QIcon(str(resource_path("assets/synora_icon.ico"))))

        self.bridge = SynoraBridge(self)
        self.view = DropWebView(self)
        self.view.setContextMenuPolicy(Qt.ContextMenuPolicy.NoContextMenu)
        self.page = QWebEnginePage(self.view)
        self.channel = QWebChannel(self.page)
        self.channel.registerObject("bridge", self.bridge)
        self.page.setWebChannel(self.channel)
        self.view.setPage(self.page)
        self.view.fileDropped.connect(self.bridge.importFile)

        html = GNOME_FRONTEND_DIR / "index.html"
        self.page.loadFinished.connect(self._load_finished)
        self.view.load(QUrl.fromLocalFile(str(html)))
        self.setCentralWidget(self.view)

    def _load_finished(self, ok: bool) -> None:
        if ok:
            QTimer.singleShot(120, self.bridge.ready.emit)

    def closeEvent(self, event: QCloseEvent) -> None:
        self.bridge.stop()
        self.bridge.wait_for_worker()
        clear_cache(CACHE_DIR.parent)
        event.accept()
