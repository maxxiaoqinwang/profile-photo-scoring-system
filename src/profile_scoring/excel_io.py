from __future__ import annotations

from io import BytesIO
import shutil
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from .config import ANSWER_COLUMN, EXAMPLE_IMAGE_ID, IMAGE_COLUMN, IMAGE_ID_COLUMN, IMAGE_NAME_COLUMN, SHEET_NAME


def _header_map(ws) -> dict[str, int]:
    return {cell.value: cell.column for cell in ws[2] if cell.value}


def _image_by_excel_row(ws) -> dict[int, object]:
    images = {}
    for image in getattr(ws, "_images", []):
        row = image.anchor._from.row + 1
        images[row] = image
    return images


def _image_extension(image) -> str:
    fmt = (getattr(image, "format", None) or "png").lower()
    return "jpg" if fmt == "jpeg" else fmt


def build_manifest(workbook_path: Path, image_dir: Path) -> list[dict]:
    wb = openpyxl.load_workbook(workbook_path, read_only=False, data_only=False)
    ws = wb[SHEET_NAME]
    headers = _header_map(ws)
    for name in (IMAGE_NAME_COLUMN, IMAGE_ID_COLUMN, ANSWER_COLUMN):
        if name not in headers:
            raise ValueError(f"Missing required column: {name}")

    images = _image_by_excel_row(ws)
    image_dir.mkdir(parents=True, exist_ok=True)
    manifest = []

    for row in range(3, ws.max_row + 1):
        image_id = ws.cell(row=row, column=headers[IMAGE_ID_COLUMN]).value
        if image_id in (None, EXAMPLE_IMAGE_ID):
            continue

        image = images.get(row)
        if image is None:
            continue

        ext = _image_extension(image)
        record_id = f"row-{row}"
        image_path = image_dir / f"{record_id}.{ext}"
        image_path.write_bytes(image._data())
        score = ws.cell(row=row, column=headers[ANSWER_COLUMN]).value

        manifest.append(
            {
                "record_id": record_id,
                "excel_row": row,
                "image_name": str(ws.cell(row=row, column=headers[IMAGE_NAME_COLUMN]).value or ""),
                "image_id": str(image_id),
                "image_file": str(image_path),
                "initial_score": score if isinstance(score, int) and 1 <= score <= 10 else None,
            }
        )

    return manifest


def export_scores(source_workbook: Path, output_path: Path, manifest: list[dict], scores: dict[str, int]) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source_workbook, output_path)
    wb = openpyxl.load_workbook(output_path, read_only=False, data_only=False)
    ws = wb[SHEET_NAME]
    headers = _header_map(ws)
    answer_col = headers[ANSWER_COLUMN]

    for record in manifest:
        record_id = record["record_id"]
        value = scores.get(record_id)
        ws.cell(row=record["excel_row"], column=answer_col).value = value if isinstance(value, int) else None

    wb.save(output_path)
    return output_path


def _template_workbook():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    ws["A1"] = "Profile photo scoring template - keep this header row on row 2."
    ws["A2"] = IMAGE_NAME_COLUMN
    ws["B2"] = IMAGE_ID_COLUMN
    ws["C2"] = IMAGE_COLUMN
    ws["D2"] = ANSWER_COLUMN
    ws["A3"] = "example_profile.jpg"
    ws["B3"] = EXAMPLE_IMAGE_ID
    ws["C3"] = "Insert image here"

    ws.merge_cells("A1:D1")
    ws.freeze_panes = "A3"
    widths = {"A": 28, "B": 18, "C": 24, "D": 32}
    for column, width in widths.items():
        ws.column_dimensions[column].width = width

    header_fill = PatternFill(fill_type="solid", fgColor="D9F4EF")
    for cell in ws[2]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center")

    ws["A1"].font = Font(italic=True, color="667085")
    ws["A1"].alignment = Alignment(wrap_text=True)
    ws["C3"].font = Font(italic=True, color="667085")
    ws["C3"].alignment = Alignment(wrap_text=True)
    return wb


def create_template_workbook(output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    _template_workbook().save(output_path)
    return output_path


def create_template_bytes() -> bytes:
    buffer = BytesIO()
    _template_workbook().save(buffer)
    return buffer.getvalue()
