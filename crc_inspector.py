from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from processor import ProcessingError, available_output_path


LO_PATTERN = re.compile(r"\b(?:lo|clo)\s*[-:]?\s*(\d+)\b", re.IGNORECASE)
IDENTITY_HEADERS = {
    "first name": "First Name",
    "last name": "Last Name",
    "id": "ID",
}


def inspect_crc_file(
    crc_path: Path,
    output_dir: Path,
    log: Callable[[str], None] | None = None,
) -> dict[str, object]:
    logger = log or (lambda message: None)

    if crc_path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ProcessingError("Please choose a .xlsx or .xlsm CRC workbook.")
    if not crc_path.exists():
        raise ProcessingError("The selected CRC workbook does not exist.")

    output_dir.mkdir(parents=True, exist_ok=True)
    workbook = load_workbook(crc_path, data_only=False)

    sheets = []
    lo_hits = []
    identity_hits = []
    likely_targets = []

    for sheet in workbook.worksheets:
        sheets.append(
            {
                "name": sheet.title,
                "rows": sheet.max_row,
                "columns": sheet.max_column,
            }
        )
        sheet_lo_hits = _find_lo_hits(sheet)
        sheet_identity_hits = _find_identity_hits(sheet)
        lo_hits.extend(sheet_lo_hits)
        identity_hits.extend(sheet_identity_hits)
        likely_targets.extend(_find_likely_targets(sheet, sheet_lo_hits, sheet_identity_hits))

    if not sheets:
        raise ProcessingError("The CRC workbook has no worksheets.")

    output_path = available_output_path(output_dir / f"{crc_path.stem}_inspection.xlsx")
    _write_inspection_workbook(output_path, sheets, lo_hits, identity_hits, likely_targets)

    logger(f"Read CRC workbook: {crc_path.name}")
    logger("Sheets: " + ", ".join(sheet["name"] for sheet in sheets))
    if lo_hits:
        for hit in lo_hits[:20]:
            logger(f"Found {hit['label']} at {hit['sheet']}!{hit['cell']}")
    else:
        logger("No LO labels were detected.")

    if likely_targets:
        for target in likely_targets:
            logger(
                "Likely target: "
                f"{target['sheet']} rows {target['first_student_row']}-{target['last_student_row']}, "
                f"identity {target['identity_columns']}, LO columns {target['lo_columns']}"
            )
    logger(f"Created CRC inspection report: {output_path}")

    return {
        "sheets": len(sheets),
        "lo_hits": len(lo_hits),
        "likely_targets": len(likely_targets),
        "output_path": str(output_path),
    }


def _find_lo_hits(sheet) -> list[dict[str, object]]:
    hits = []
    for row in sheet.iter_rows():
        for cell in row:
            value = cell.value
            if value is None:
                continue
            match = LO_PATTERN.search(str(value))
            if match:
                hits.append(
                    {
                        "sheet": sheet.title,
                        "cell": cell.coordinate,
                        "row": cell.row,
                        "column": cell.column,
                        "label": f"LO{match.group(1)}",
                        "raw_value": str(value),
                        "above": _cell_text(sheet, cell.row - 1, cell.column),
                        "below": _cell_text(sheet, cell.row + 1, cell.column),
                    }
                )
    return hits


def _find_identity_hits(sheet) -> list[dict[str, object]]:
    hits = []
    for row in sheet.iter_rows():
        for cell in row:
            value = _normalize(cell.value)
            if value in IDENTITY_HEADERS:
                hits.append(
                    {
                        "sheet": sheet.title,
                        "cell": cell.coordinate,
                        "row": cell.row,
                        "column": cell.column,
                        "label": IDENTITY_HEADERS[value],
                        "raw_value": str(cell.value),
                    }
                )
    return hits


def _find_likely_targets(
    sheet,
    lo_hits: list[dict[str, object]],
    identity_hits: list[dict[str, object]],
) -> list[dict[str, object]]:
    targets = []
    rows_with_los = sorted({hit["row"] for hit in lo_hits if hit["sheet"] == sheet.title})

    for lo_row in rows_with_los:
        nearby_identity = [
            hit
            for hit in identity_hits
            if hit["sheet"] == sheet.title and 0 <= hit["row"] - lo_row <= 3
        ]
        if not nearby_identity:
            continue

        header_row = min(hit["row"] for hit in nearby_identity)
        lo_columns = [
            f"{get_column_letter(hit['column'])}:{hit['label']}"
            for hit in lo_hits
            if hit["sheet"] == sheet.title and hit["row"] == lo_row
        ]
        identity_columns = [
            f"{get_column_letter(hit['column'])}:{hit['label']}" for hit in nearby_identity
        ]

        targets.append(
            {
                "sheet": sheet.title,
                "lo_header_row": lo_row,
                "student_header_row": header_row,
                "first_student_row": header_row + 1,
                "last_student_row": sheet.max_row,
                "identity_columns": ", ".join(identity_columns),
                "lo_columns": ", ".join(lo_columns),
            }
        )

    return targets


def _write_inspection_workbook(
    output_path: Path,
    sheets: list[dict[str, object]],
    lo_hits: list[dict[str, object]],
    identity_hits: list[dict[str, object]],
    likely_targets: list[dict[str, object]],
) -> None:
    workbook = Workbook()
    overview = workbook.active
    overview.title = "Overview"
    overview.append(["Sheet", "Rows", "Columns"])
    for sheet in sheets:
        overview.append([sheet["name"], sheet["rows"], sheet["columns"]])

    lo_sheet = workbook.create_sheet("LO Locations")
    lo_sheet.append(["Sheet", "Cell", "Label", "Raw Value", "Above", "Below"])
    for hit in lo_hits:
        lo_sheet.append(
            [hit["sheet"], hit["cell"], hit["label"], hit["raw_value"], hit["above"], hit["below"]]
        )

    identity_sheet = workbook.create_sheet("Identity Columns")
    identity_sheet.append(["Sheet", "Cell", "Detected Field", "Raw Value"])
    for hit in identity_hits:
        identity_sheet.append([hit["sheet"], hit["cell"], hit["label"], hit["raw_value"]])

    target_sheet = workbook.create_sheet("Likely Targets")
    target_sheet.append(
        [
            "Sheet",
            "LO Header Row",
            "Student Header Row",
            "First Student Row",
            "Last Student Row",
            "Identity Columns",
            "LO Columns",
        ]
    )
    for target in likely_targets:
        target_sheet.append(
            [
                target["sheet"],
                target["lo_header_row"],
                target["student_header_row"],
                target["first_student_row"],
                target["last_student_row"],
                target["identity_columns"],
                target["lo_columns"],
            ]
        )

    for sheet in workbook.worksheets:
        _format_sheet(sheet)

    workbook.save(output_path)


def _format_sheet(sheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    for column in range(1, sheet.max_column + 1):
        letter = get_column_letter(column)
        values = [sheet.cell(row, column).value for row in range(1, sheet.max_row + 1)]
        width = min(max(len(str(value or "")) for value in values) + 3, 60)
        sheet.column_dimensions[letter].width = width

    sheet.freeze_panes = "A2"


def _cell_text(sheet, row: int, column: int) -> str:
    if row < 1 or column < 1:
        return ""
    value = sheet.cell(row, column).value
    return "" if value is None else str(value)


def _normalize(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip().lower())
