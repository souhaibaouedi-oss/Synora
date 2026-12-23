from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from . import extracteur_produits as engine


def _sheet_preview(path: Path, sheet_name: str) -> tuple[list[list], int]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook[sheet_name]
        rows = [list(row) for row in sheet.iter_rows(
            min_row=1, max_row=min(10, sheet.max_row), values_only=True
        )]
        return rows, sheet.max_row
    finally:
        workbook.close()


def inspect_workbook(path: str | Path) -> dict:
    source = Path(path).expanduser().resolve()
    if source.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Unsupported format. Use an .xlsx or .xlsm file.")
    if not source.is_file():
        raise FileNotFoundError("Excel file not found.")

    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        sheets = list(workbook.sheetnames)
    finally:
        workbook.close()

    if not sheets:
        raise ValueError("The workbook contains no worksheets.")

    sheets_info = []
    for sheet_name in sheets:
        rows, max_row = _sheet_preview(source, sheet_name)
        header_row = engine._trouver_ligne_entete(rows)
        headers = [str(value or "") for value in rows[header_row]]
        detected = engine.detecter_colonnes(headers)
        recognized = {
            role: headers[index]
            for role, index in detected.items()
            if index < len(headers)
        }
        populated = 0
        if rows:
            for row in rows[header_row + 1:]:
                if any(value not in (None, "") for value in row):
                    populated += 1
        sheets_info.append({
            "name": sheet_name,
            "row_count": max(0, max_row - header_row - 1),
            "recognized": recognized,
            "header_row": header_row + 1,
            "preview_rows": populated,
        })

    selected = sheets_info[0]
    valid = "designation" in selected["recognized"] or "url" in selected["recognized"]
    return {
        "path": str(source),
        "name": source.name,
        "sheets": sheets_info,
        "sheet": selected["name"],
        "row_count": selected["row_count"],
        "recognized": selected["recognized"],
        "valid": valid,
        "message": "" if valid else "No Designation or Product URL column detected.",
    }


def output_path(source: str | Path, exports_dir: Path) -> Path:
    source = Path(source)
    exports_dir.mkdir(parents=True, exist_ok=True)
    return exports_dir / f"{source.stem}_synora.xlsx"


def processing_input(source: str | Path, output: Path) -> Path:
    # Never resume from a previous generated file: each run starts from source.
    # Unsaved results must not be reused implicitly.
    return Path(source)
