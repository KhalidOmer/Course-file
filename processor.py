from __future__ import annotations

import re
from copy import copy
from collections.abc import Callable
from pathlib import Path

from docx import Document
from docx.shared import Pt
from openpyxl import load_workbook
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


COURSE_CODE_HEADERS = ("course code", "code", "course id", "id")
COURSE_NAME_HEADERS = ("course name", "course", "name", "title")
OUTCOME_HEADERS = ("outcome", "learning outcome", "clo", "course outcome")
DESCRIPTION_HEADERS = ("description", "details", "summary", "notes")


def process_course_file(
    excel_path: Path, output_dir: Path, log: Callable[[str], None] | None = None
) -> dict[str, int]:
    logger = log or (lambda message: None)

    if excel_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ProcessingError("Please use an .xlsx or .xlsm workbook.")

    output_dir.mkdir(parents=True, exist_ok=True)
    workbook = load_workbook(excel_path, data_only=True)
    sheet = workbook.active

    rows = list(sheet.iter_rows(values_only=True))
    if len(rows) < 2:
        raise ProcessingError("The workbook must contain a header row and at least one data row.")

    headers = [normalize_header(value) for value in rows[0]]
    records = []

    for row_number, row in enumerate(rows[1:], start=2):
        if not any(has_value(value) for value in row):
            continue
        record = {
            headers[index]: value
            for index, value in enumerate(row)
            if index < len(headers) and headers[index]
        }
        record["_row_number"] = row_number
        records.append(record)

    if not records:
        raise ProcessingError("No course rows were found in the workbook.")

    folder_count = 0
    document_count = 0

    logger(f"Loaded {len(records)} row(s) from {excel_path.name}.")

    for record in records:
        course_code = _first_value(record, COURSE_CODE_HEADERS)
        course_name = _first_value(record, COURSE_NAME_HEADERS)
        outcome = _first_value(record, OUTCOME_HEADERS)
        description = _first_value(record, DESCRIPTION_HEADERS)

        title = str(course_name or course_code or f"Course Row {record['_row_number']}").strip()
        folder_name = _safe_course_name(
            f"{course_code} - {course_name}" if course_code and course_name else title
        )
        course_dir = output_dir / folder_name
        course_dir.mkdir(parents=True, exist_ok=True)
        folder_count += 1

        document_path = available_output_path(course_dir / f"{_safe_course_name(title)}.docx")
        _write_course_document(
            document_path=document_path,
            title=title,
            course_code=course_code,
            outcome=outcome,
            description=description,
            record=record,
        )
        document_count += 1
        logger(f"Created {document_path}")

    return {"folders": folder_count, "documents": document_count}


def _write_course_document(
    document_path: Path,
    title: str,
    course_code: object,
    outcome: object,
    description: object,
    record: dict[str, object],
) -> None:
    document = Document()

    styles = document.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)

    document.add_heading(title, level=1)

    if course_code:
        document.add_paragraph(f"Course Code: {course_code}")

    if outcome:
        document.add_heading("Outcome", level=2)
        document.add_paragraph(str(outcome))

    if description:
        document.add_heading("Description", level=2)
        document.add_paragraph(str(description))

    document.add_heading("Excel Data", level=2)
    table = document.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Field"
    table.rows[0].cells[1].text = "Value"

    for key, value in record.items():
        if key.startswith("_") or value is None:
            continue
        row_cells = table.add_row().cells
        row_cells[0].text = _display_header(key)
        row_cells[1].text = str(value)

    document.save(document_path)


def _first_value(record: dict[str, object], names: tuple[str, ...]) -> object | None:
    for name in names:
        value = record.get(name)
        if has_value(value):
            return value
    return None


def _display_header(value: str) -> str:
    return value.replace("_", " ").title()


# --------------------------------------------------------------------------- shared helpers
# One copy for every module, so a fix here reaches all of them.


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


def _safe_course_name(value: object) -> str:
    return safe_name(value, "Course File")[:120]
