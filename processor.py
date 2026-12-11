"""Small helpers the other modules share."""
from __future__ import annotations

import re
from copy import copy
from pathlib import Path

from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


class ProcessingError(Exception):
    pass


def available_output_path(path: Path) -> Path:
    """Return `path`, or `name_2`, `name_3`, ... so an existing file is never overwritten."""
    if not path.exists():
        return path
    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise ProcessingError(f"Could not find an available output filename for {path.name}.")


def has_value(value: object) -> bool:
    return value is not None and str(value).strip() != ""


def to_number(value: object) -> float | None:
    """Numbers and numeric text ('12', ' 12.5 ', '80%') as float; anything else None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().removesuffix("%").strip()
    try:
        return float(text) if text else None
    except ValueError:
        return None


def normalize_header(value: object) -> str:
    """Lower-case and collapse whitespace, for matching column headers."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip().lower())


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def safe_name(value: object, default: str = "") -> str:
    """Text usable in a Windows file or folder name: forbidden characters become '-'."""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", str(value or ""))
    return " ".join(cleaned.split()).rstrip(" .") or default


def format_sheet(sheet, max_width: int, wrap: bool = False) -> None:
    """Blue header row, columns sized to their content (up to max_width), header frozen."""
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    if wrap:
        for row in sheet.iter_rows():
            for cell in row:
                alignment = copy(cell.alignment)
                alignment.wrap_text = True
                alignment.vertical = "top"
                cell.alignment = alignment
    for column in range(1, sheet.max_column + 1):
        values = [sheet.cell(row, column).value for row in range(1, sheet.max_row + 1)]
        sheet.column_dimensions[get_column_letter(column)].width = min(
            max(len(str(value or "")) for value in values) + 3, max_width
        )
    sheet.freeze_panes = "A2"
