from __future__ import annotations

from pathlib import Path

from . import extracteur_produits as engine


def configure_cache(workdir: Path, enabled: bool = True) -> None:
    engine.CONFIG.dossier_travail = workdir
    engine.CONFIG.use_cache = enabled


def cache_path(workdir: Path) -> Path:
    return workdir / "cache" / "cache.json"


def clear_cache(workdir: Path) -> None:
    engine._CACHE.clear()
    engine._CACHE_OK = False
    engine._CACHE_WRITES = 0
    engine.CONFIG.use_cache = False
    path = cache_path(workdir)
    if path.exists():
        path.unlink()
