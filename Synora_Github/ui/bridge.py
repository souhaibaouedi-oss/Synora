from __future__ import annotations

import shutil
import time
from pathlib import Path

from PySide6.QtCore import QObject, QThread, QTimer, Signal, Slot
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import QFileDialog
from PySide6.QtCore import QUrl

from config import CACHE_DIR, EXPORTS_DIR, TEMP_DIR
from core.cache_manager import clear_cache
from core.engine import SynoraEngine
from core.preview_manager import build_preview


class EngineWorker(QObject):
    progress = Signal(dict)
    finished = Signal(dict)
    error = Signal(str)

    def __init__(self, engine: SynoraEngine, source: str, sheet: str,
                 options: dict) -> None:
        super().__init__()
        self.engine = engine
        self.source = source
        self.sheet = sheet
        self.options = options

    @Slot()
    def run(self) -> None:
        started = time.perf_counter()
        try:
            result = self.engine.process(
                self.source,
                self.sheet,
                self.options,
                progress_callback=self.progress.emit,
            )
            result["duration_seconds"] = round(
                time.perf_counter() - started,
                2,
            )
            self.finished.emit(result)
        except Exception as exc:
            self.error.emit(f"{type(exc).__name__}: {exc}")


class SynoraBridge(QObject):
    ready = Signal()
    imported = Signal(dict)
    progress = Signal(dict)
    completed = Signal(dict)
    error = Signal(str)
    stopping = Signal()
    saved = Signal(str)
    previewReady = Signal(dict)

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.engine = SynoraEngine()
        self.current_source = ""
        self.current_output = ""
        self.current_images = ""
        self._current_sheet = ""
        self._last_summary: dict = {}
        self._duration_seconds: float | None = None
        self._inspection: dict | None = None
        self._thread: QThread | None = None
        self._worker: EngineWorker | None = None

    @Slot()
    def chooseFile(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self.parent(),
            "Import an Excel file",
            "",
            "Excel files (*.xlsx *.xlsm)",
        )
        if path:
            self.importFile(path)

    @Slot(str)
    def importFile(self, path: str) -> None:
        try:
            source = Path(path).expanduser().resolve()
            inspection = self.engine.inspect(source)
            self.current_source = str(source)
            self._inspection = inspection
            self.imported.emit(inspection)
        except Exception as exc:
            self.error.emit(f"{type(exc).__name__}: {exc}")

    @Slot(dict)
    def run(self, options: dict) -> None:
        if not self.current_source or self._inspection is None:
            self.error.emit("Import a valid Excel file before RUN.")
            return
        if self._thread is not None:
            self.error.emit("A processing job is already running.")
            return

        self.engine.reset_stop()
        sheet = str(options.get("sheet") or self._inspection["sheet"])
        self._current_sheet = sheet
        thread = QThread()
        worker = EngineWorker(
            self.engine, self.current_source, sheet, dict(options)
        )
        worker.moveToThread(thread)
        worker.progress.connect(self._relay_progress)
        worker.finished.connect(self._worker_finished)
        worker.error.connect(self._worker_error)
        thread.started.connect(worker.run)
        thread.finished.connect(worker.deleteLater)
        self._thread = thread
        self._worker = worker
        thread.start()

    @Slot()
    def stop(self) -> None:
        if self._thread is not None:
            self.engine.request_stop()
            self.stopping.emit()

    @Slot()
    def reset(self) -> None:
        if self._thread is not None:
            self.error.emit("Wait for processing to finish before restarting.")
            return
        self._cleanup_unsaved_results()
        self.current_source = ""
        self.current_output = ""
        self.current_images = ""
        self._inspection = None
        clear_cache(CACHE_DIR.parent)

    @Slot()
    def openOutput(self) -> None:
        self._open_path(self.current_output)

    @Slot()
    def saveOutput(self) -> None:
        if not self.current_output:
            self.error.emit("No Excel file to save.")
            return
        source = Path(self.current_output)
        if not source.is_file():
            self.error.emit(f"Result file not found: {source}")
            return

        target, selected_filter = QFileDialog.getSaveFileName(
            self.parent(),
            "Save the enriched Excel file",
            source.name,
            "Excel files (*.xlsx)",
        )
        if not target:
            return
        destination = Path(target)
        if destination.suffix.lower() != ".xlsx":
            destination = destination.with_suffix(".xlsx")
        try:
            input_resolved = Path(self.current_source).expanduser().resolve()
            destination_resolved = destination.expanduser().resolve()
        except OSError:
            input_resolved = Path(self.current_source)
            destination_resolved = destination
        if destination_resolved == input_resolved:
            self.error.emit("Cannot overwrite the original input workbook.")
            return
        try:
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, destination)
            # Keep only the file explicitly saved by the user.
            self._cleanup_unsaved_results(keep_saved=destination)
            self.current_output = str(destination)
            self.current_images = ""
            self.saved.emit(str(destination))
        except Exception as exc:
            self.error.emit(
                f"{type(exc).__name__}: cannot save {destination}: {exc}"
            )

    @Slot()
    def openImages(self) -> None:
        self._open_path(self.current_images)

    @Slot()
    def openExports(self) -> None:
        target = Path(self.current_output).parent if self.current_output else EXPORTS_DIR
        self._open_path(str(target))

    @Slot(str)
    def openPath(self, path: str) -> None:
        self._open_path(path)

    @Slot(str)
    def openExternalUrl(self, url: str) -> None:
        target = QUrl(url)
        if not target.isValid() or target.scheme().lower() not in ("http", "https"):
            self.error.emit("Invalid external URL.")
            return
        if not QDesktopServices.openUrl(target):
            self.error.emit(f"Cannot open URL: {url}")

    def _open_path(self, path: str) -> None:
        if not path:
            self.error.emit("No file or folder available.")
            return
        target = Path(path)
        if not target.exists():
            self.error.emit(f"Path not found: {target}")
            return
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(target))):
            self.error.emit(f"Cannot open: {target}")

    @Slot(dict)
    def _worker_finished(self, result: dict) -> None:
        self.current_output = str(result.get("output", ""))
        self.current_images = str(result.get("images", ""))
        self._last_summary = dict(result.get("result", {}))
        self._duration_seconds = result.get("duration_seconds")
        payload = dict(result)
        payload["summary"] = result.get("result", {})
        QTimer.singleShot(0, lambda: self._emit_completed(payload))

    @Slot(str)
    def _worker_error(self, message: str) -> None:
        self.error.emit(message)
        self._finish_thread()

    @Slot(dict)
    def _relay_progress(self, payload: dict) -> None:
        self.progress.emit(payload)

    def _emit_completed(self, payload: dict) -> None:
        self.completed.emit(payload)
        QTimer.singleShot(0, self._finish_thread)

    @Slot()
    def loadPreview(self) -> None:
        if not self.current_output:
            self.error.emit("No result workbook is available.")
            return
        try:
            payload = build_preview(
                self.current_output,
                self.current_source,
                self.current_images,
                self._current_sheet,
                self._last_summary,
                self._duration_seconds,
            )
        except Exception as exc:
            self.error.emit(
                f"{type(exc).__name__}: cannot preview result: {exc}"
            )
            return
        self.previewReady.emit(payload)

    def _finish_thread(self) -> None:
        if self._thread is not None:
            self._thread.quit()
            self._thread.wait(15000)
            self._thread.deleteLater()
        self._thread = None
        self._worker = None

    def _is_temp_artifact(self, path: Path) -> bool:
        try:
            p = path.expanduser().resolve()
            temp_root = TEMP_DIR.resolve()
            export_root = EXPORTS_DIR.resolve()
        except Exception:
            p = path
            temp_root = TEMP_DIR
            export_root = EXPORTS_DIR
        return (temp_root == p or temp_root in p.parents or
                export_root == p or export_root in p.parents)

    def _cleanup_unsaved_results(self, keep_saved: Path | None = None) -> None:
        keep = None
        if keep_saved is not None:
            try:
                keep = keep_saved.expanduser().resolve()
            except Exception:
                keep = keep_saved

        for raw in (self.current_output, self.current_images):
            if not raw:
                continue
            path = Path(raw)
            try:
                resolved = path.expanduser().resolve()
            except Exception:
                resolved = path
            if keep is not None and resolved == keep:
                continue
            if not self._is_temp_artifact(resolved):
                continue
            try:
                if resolved.is_file():
                    resolved.unlink()
                elif resolved.is_dir():
                    shutil.rmtree(resolved, ignore_errors=True)
            except Exception:
                # Best-effort cleanup: unsaved temp data should not block UI.
                pass

    def wait_for_worker(self) -> None:
        self._finish_thread()
