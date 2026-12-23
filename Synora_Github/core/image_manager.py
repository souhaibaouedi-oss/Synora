from __future__ import annotations

from pathlib import Path

from . import extracteur_produits as engine


def download_image(url: str, folder: Path, reference: str, row: int,
                   force: bool = False) -> tuple[str, str]:
    return engine.telecharger_image(
        url, folder, reference, row, forcer=force
    )


def zip_images(folder: Path, output: Path) -> str:
    engine.CONFIG.dossier_images = folder
    return engine.zipper_images(folder, output)
