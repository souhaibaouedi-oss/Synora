from __future__ import annotations

import base64
import io
import re
from datetime import date, datetime, time
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, UnidentifiedImageError

from .extracteur_produits import (
    _trouver_ligne_entete,
    detecter_colonnes,
    norm_entete,
)


PREFERRED_HEADERS = (
    "reference",
    "designation",
    "titre",
    "statut",
    "confiance",
    "type d image",
    "nb images",
    "url finale",
)
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".gif", ".bmp", ".avif"}


def _serialize(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _header_indexes(headers: list[str]) -> tuple[list[int], list[str]]:
    normalized = [norm_entete(header) for header in headers]
    preferred_indexes = []
    for preferred in PREFERRED_HEADERS:
        if preferred in normalized:
            preferred_indexes.append(normalized.index(preferred))
    remaining = [
        index for index in range(len(headers))
        if index not in preferred_indexes
    ]
    indexes = preferred_indexes + remaining
    return indexes, [headers[index] for index in indexes]


def _find_header(headers: list[str], name: str) -> int | None:
    normalized = [norm_entete(header) for header in headers]
    target = norm_entete(name)
    return normalized.index(target) if target in normalized else None


def _product_rows(headers: list[str], rows: list[list]) -> list[dict]:
    detected = detecter_colonnes(headers)
    ref_index = detected.get("ref")
    designation_index = detected.get("designation")
    title_index = _find_header(headers, "Titre")
    status_index = _find_header(headers, "Statut")
    type_index = _find_header(headers, "Type d'image")
    image_index = _find_header(headers, "Image principale")
    images_index = _find_header(headers, "Images (toutes)")

    products = []
    for row in rows:
        def value(index: int | None) -> str:
            if index is None or index >= len(row):
                return ""
            return str(row[index] or "").strip()

        reference = value(ref_index)
        designation = value(designation_index)
        title = value(title_index) or designation
        products.append({
            "reference": reference,
            "title": title,
            "status": value(status_index),
            "classification": value(type_index),
            "image_url": value(image_index),
            "images": value(images_index),
        })
    return products


def _normalize_filename(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


def _matches_file(product: dict, path: Path) -> bool:
    reference = _normalize_filename(product["reference"])
    if not reference:
        return False
    stem = _normalize_filename(path.stem)
    parent = _normalize_filename(path.parent.name)
    for candidate in (stem, parent):
        if candidate == reference:
            return True
        if candidate.startswith(reference):
            suffix = candidate[len(reference):]
            if suffix.isdigit():
                return True
    return False


def _image_data_url(path: Path) -> str:
    with Image.open(path) as image:
        image.thumbnail((640, 640))
        output = io.BytesIO()
        image_format = (image.format or "JPEG").upper()
        if image_format == "JPEG":
            image = image.convert("RGB")
        image.save(output, format=image_format)
        mime = Image.MIME.get(image_format, "image/jpeg")
        encoded = base64.b64encode(output.getvalue()).decode("ascii")
        return f"data:{mime};base64,{encoded}"


def _build_image_map(
    images_dir: Path,
    products: list[dict],
) -> tuple[dict[int, str], list[str]]:
    image_map = {}
    warnings = []
    if images_dir.is_dir():
        files = sorted(
            path for path in images_dir.rglob("*")
            if path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS
        )
        for path in files:
            matched = next(
                (
                    (index, item)
                    for index, item in enumerate(products)
                    if index not in image_map
                    and _matches_file(item, path)
                ),
                None,
            )
            try:
                data_url = _image_data_url(path)
            except (OSError, ValueError, UnidentifiedImageError) as exc:
                warnings.append(f"{path.name}: {type(exc).__name__}")
                continue
            if matched is not None:
                product_index, _product = matched
                image_map[product_index] = data_url
    return image_map, warnings


def build_preview(
    output_path: str | Path,
    source_path: str | Path,
    images_dir: str | Path,
    sheet_name: str | None,
    summary: dict | None,
    duration_seconds: float | None,
) -> dict:
    output = Path(output_path).expanduser().resolve()
    source = Path(source_path).expanduser().resolve()
    if not output.is_file():
        raise FileNotFoundError(f"Result workbook not found: {output}")

    workbook = load_workbook(output, read_only=True, data_only=True)
    try:
        if sheet_name:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"Worksheet not found: {sheet_name}")
            sheet = workbook[sheet_name]
        else:
            sheet = workbook.active

        preview_lines = list(sheet.iter_rows(
            min_row=1,
            max_row=min(10, sheet.max_row),
            values_only=True,
        ))
        header_row = _trouver_ligne_entete(
            [list(row) for row in preview_lines]
        ) + 1
        headers = [
            str(value or "")
            for value in sheet.iter_rows(
                min_row=header_row,
                max_row=header_row,
                values_only=True,
            ).__next__()
        ]
        all_rows = [
            list(row)
            for row in sheet.iter_rows(
                min_row=header_row + 1,
                max_row=sheet.max_row,
                values_only=True,
            )
        ]
        indexes, ordered_headers = _header_indexes(headers)
        table_rows = [
            [_serialize(row[index]) if index < len(row) else "" for index in indexes]
            for row in all_rows[:20]
        ]
        product_rows = _product_rows(headers, all_rows)
        image_map, warnings = _build_image_map(
            Path(images_dir).expanduser(),
            product_rows,
        )
        image_data_urls = [
            image_map.get(index, "")
            for index in range(len(all_rows))
        ]
        summary = summary or {}
        processed = summary.get("lignes")
        if not isinstance(processed, int):
            processed = len(all_rows)
        successful = summary.get("ok")
        if not isinstance(successful, int):
            successful = 0
        unsuccessful = summary.get("ko")
        if not isinstance(unsuccessful, int):
            unsuccessful = 0

        image_header = _find_header(headers, "Image principale")
        nb_images_header = _find_header(headers, "Nb images")
        with_images = 0
        for row in all_rows:
            image = row[image_header] if image_header is not None else ""
            count = row[nb_images_header] if nb_images_header is not None else 0
            try:
                has_count = int(count or 0) > 0
            except (TypeError, ValueError):
                has_count = False
            if image or has_count:
                with_images += 1

        return {
            "overview": {
                "original_filename": source.name,
                "result_filename": output.name,
                "processed": processed,
                "successful": successful,
                "unsuccessful": unsuccessful,
                "with_images": with_images,
                "duration_seconds": (
                    round(float(duration_seconds), 2)
                    if duration_seconds is not None else None
                ),
            },
            "excel": {
                "sheet": sheet.title,
                "rows_count": max(0, sheet.max_row - header_row),
                "columns": sheet.max_column,
                "headers": ordered_headers,
                "rows": table_rows,
                "image_data_urls": image_data_urls[:20],
            },
            "warnings": warnings,
        }
    finally:
        workbook.close()
