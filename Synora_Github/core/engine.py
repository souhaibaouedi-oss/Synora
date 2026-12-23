from __future__ import annotations

import logging
import shutil
from pathlib import Path
from typing import Callable

from config import CACHE_DIR, EXPORTS_DIR, LOG_DIR, TEMP_DIR

from . import extracteur_produits as engine
from .cache_manager import clear_cache, configure_cache
from .excel_manager import inspect_workbook, output_path, processing_input


class SynoraEngine:
    def __init__(self) -> None:
        self._logger = logging.getLogger("synora")
        self._logger.setLevel(logging.INFO)
        if not self._logger.handlers:
            handler = logging.FileHandler(
                LOG_DIR / "synora.log", encoding="utf-8"
            )
            handler.setFormatter(logging.Formatter(
                "%(asctime)s %(levelname)s %(message)s"
            ))
            self._logger.addHandler(handler)
        clear_cache(CACHE_DIR.parent)

    def inspect(self, path: str | Path) -> dict:
        return inspect_workbook(path)

    def request_stop(self) -> None:
        engine.demander_arret()

    def reset_stop(self) -> None:
        engine.CONFIG.stop_requested = False

    def process(
        self,
        source: str | Path,
        sheet: str,
        options: dict,
        progress_callback: Callable[[dict], None],
    ) -> dict:
        source = Path(source).expanduser().resolve()
        run_dir = TEMP_DIR / "runs"
        run_dir.mkdir(parents=True, exist_ok=True)
        temp_output = run_dir / f"{source.stem}_synora.xlsx"
        temp_images_dir = run_dir / f"{source.stem}_synora_images"
        # No persisted data between runs: always start from source and clean temp artifacts.
        if temp_output.exists():
            temp_output.unlink()
        if temp_images_dir.exists():
            shutil.rmtree(temp_images_dir, ignore_errors=True)
        temp_images_dir.mkdir(parents=True, exist_ok=True)

        configure_cache(
            CACHE_DIR.parent,
            enabled=bool(options.get("cache", True)),
        )
        engine.CONFIG.dossier_images = temp_images_dir
        engine.CONFIG.threads = max(1, int(options.get("threads", 4)))
        engine.CONFIG.verif_images = max(0, int(options.get("verify_images", 2)))
        engine.CONFIG.max_images = max(1, int(options.get("max_images", 5)))
        engine.CONFIG.max_pages = max(1, int(options.get("max_pages", 2)))
        engine.CONFIG.telecharger = bool(
            options.get("download_images", False)
        )
        engine.CONFIG.toutes_images = bool(
            options.get("download_all_images", False)
        )
        engine.CONFIG.force = bool(options.get("force", False))
        engine.CONFIG.limite = max(0, int(options.get("limit", 0)))
        engine.CONFIG.timeout = max(5, int(options.get("timeout", 12)))
        engine.CONFIG.pause = max(0.0, float(options.get("pause", 0)))
        engine.CONFIG.verbose = False
        engine.CONFIG.rapide = False
        engine.CONFIG.sauvegarde_secondes = 10.0
        engine.CONFIG.search_characteristics = bool(
            options.get("characteristics", True)
        )
        engine.CONFIG.search_images = bool(options.get("images", True))
        engine.CONFIG.progress_callback = progress_callback

        try:
            result = engine.traiter_excel(
                str(source),
                str(temp_output),
                sheet,
                source_path=str(source),
            )
        except SystemExit as exc:
            raise RuntimeError(str(exc)) from exc
        except Exception:
            self._logger.exception("Synora processing failed")
            raise

        return {
            "result": result,
            "output": str(temp_output),
            "images": str(temp_images_dir),
            "input": str(source),
            "saved": False,
        }
