from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


GRADE_SCALE = [
    (90, "A"),
    (85, "B+"),
    (80, "B"),
    (75, "C+"),
    (70, "C"),
    (65, "D+"),
    (60, "D"),
    (0, "F"),
]


CRC_COLUMNS = [
    {
        "header": "CLO1 Assignment 1",
        "crc_assessment": "Assignment 1",
        "source": "quiz 1",
        "source_max": 10,
        "crc_max": 3,
        "official_max": 3,
        "questions": "1",
    },
    {
        "header": "CLO1 Midterm",
        "crc_assessment": "Midterm",
        "source": "midterm exam",
        "source_max": 20,
        "crc_max": 8,
        "official_max": 6.4,
        "questions": "1",
    },
    {
        "header": "CLO2 Assignment 1",
        "crc_assessment": "Assignment 1",
        "source": "quiz 1",
        "source_max": 10,
        "crc_max": 4,
        "official_max": 4,
        "questions": "2",
    },
    {
        "header": "CLO2 Midterm",
        "crc_assessment": "Midterm",
        "source": "midterm exam",
        "source_max": 20,
        "crc_max": 6,
        "official_max": 4.8,
        "questions": "2",
    },
    {
        "header": "CLO3 Assignment 1",
        "crc_assessment": "Assignment 1",
        "source": "quiz 1",
        "source_max": 10,
        "crc_max": 3,
        "official_max": 3,
        "questions": "3,4",
    },
    {
        "header": "CLO3 Assignment 2",
        "crc_assessment": "Assignment 2",
        "source": "homework",
        "source_max": 20,
        "crc_max": 4,
        "official_max": 8,
        "questions": "1",
    },
    {
        "header": "CLO3 Midterm",
        "crc_assessment": "Midterm",
        "source": "midterm exam",
        "source_max": 20,
        "crc_max": 11,
        "official_max": 8.8,
        "questions": "3,4",
    },
    {
        "header": "CLO4 Project Group",
        "crc_assessment": "Project Group",
        "source": "assignment",
        "source_max": 20,
        "crc_max": 25,
        "official_max": 20,
        "questions": "1",
    },
    {
        "header": "CLO4 Final Exam",
        "crc_assessment": "Final Exam",
        "source": "final exam",
        "source_max": 30,
        "crc_max": 9,
        "official_max": 9,
        "questions": "5,6",
    },
    {
        "header": "CLO5 Assignment 2",
        "crc_assessment": "Assignment 2",
        "source": "homework",
        "source_max": 20,
        "crc_max": 6,
        "official_max": 12,
        "questions": "2,3",
    },
    {
        "header": "CLO5 Final Exam",
        "crc_assessment": "Final Exam",
        "source": "final exam",
        "source_max": 30,
        "crc_max": 21,
        "official_max": 21,
        "questions": "1,2,3,4",
    },
]

CRC_LAYOUT = [
    {"kind": "score", "source_index": 0},
    {"kind": "score", "source_index": 1},
    {"kind": "blank", "header": ""},
    {"kind": "score", "source_index": 2},
    {"kind": "score", "source_index": 3},
    {"kind": "blank", "header": ""},
    {"kind": "score", "source_index": 4},
    {"kind": "score", "source_index": 5},
    {"kind": "score", "source_index": 6},
    {"kind": "score", "source_index": 7},
    {"kind": "score", "source_index": 8},
    {"kind": "blank", "header": ""},
    {"kind": "score", "source_index": 9},
    {"kind": "score", "source_index": 10},
    {"kind": "blank", "header": ""},
]


IDENTITY_HEADERS = ["ID", "First Name", "Last Name"]
OUTPUT_HEADERS = [
    "No.",
    "First Name",
    "Last Name",
    "ID",
    *[
        CRC_COLUMNS[item["source_index"]]["header"] if item["kind"] == "score" else item["header"]
        for item in CRC_LAYOUT
    ],
    "Total",
    "Letter",
]


class ProcessingError(Exception):
    pass


def build_mtb101_crc_columns(processed_path: Path, output_dir: Path | None = None) -> Path:
    if not processed_path.exists():
        raise ProcessingError(f"Processed grades file does not exist: {processed_path}")

    output_dir = output_dir or processed_path.parent
    output_dir.mkdir(parents=True, exist_ok=True)

    rows = _read_processed_rows(processed_path)
    output_path = _available_path(output_dir / f"{processed_path.stem}_crc_columns.xlsx")
    _write_crc_columns(output_path, rows)
    return output_path


def _read_processed_rows(path: Path) -> list[dict[str, Any]]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    headers = [_normalize_header(cell.value) for cell in sheet[1]]
    original_headers = [cell.value for cell in sheet[1]]

    missing = [header for header in IDENTITY_HEADERS if _normalize_header(header) not in headers]
    if missing:
        raise ProcessingError("Processed grades file is missing: " + ", ".join(missing))

    rows: list[dict[str, Any]] = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if not any(_has_value(value) for value in values):
            continue
        record: dict[str, Any] = {}
        for index, value in enumerate(values):
            if index < len(original_headers) and original_headers[index]:
                record[_normalize_header(original_headers[index])] = value
        rows.append(record)

    if not rows:
        raise ProcessingError("No student rows found in processed grades file.")
    return rows


def _write_crc_columns(path: Path, rows: list[dict[str, Any]]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "CRC Copy Paste"

    for column, header in enumerate(OUTPUT_HEADERS, start=1):
        cell = sheet.cell(1, column)
        cell.value = header
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    for row_index, student in enumerate(rows, start=2):
        crc_scores = _calculate_crc_scores(student)
        total = round(sum(crc_scores), 2)

        values = [
            row_index - 1,
            student.get("first name"),
            student.get("last name"),
            student.get("id"),
            *[
                crc_scores[item["source_index"]] if item["kind"] == "score" else None
                for item in CRC_LAYOUT
            ],
            total,
            _letter_for_score(total),
        ]
        for column, value in enumerate(values, start=1):
            sheet.cell(row_index, column).value = value

    rules = workbook.create_sheet("Rules")
    rules.append(
        [
            "Output Column",
            "CRC Assessment",
            "Real Source Column",
            "Source Max",
            "CRC Max",
            "Official Weighted Max",
            "Embedded Questions/Sections",
            "Calculation",
        ]
    )
    for cell in rules[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="548235")

    for column in CRC_COLUMNS:
        rules.append(
            [
                column["header"],
                column["crc_assessment"],
                column["source"].title(),
                column["source_max"],
                column["crc_max"],
                column["official_max"],
                column["questions"],
                f"{column['source'].title()} score / {column['source_max']} * {column['official_max']}",
            ]
        )

    for ws in workbook.worksheets:
        for column in range(1, ws.max_column + 1):
            letter = get_column_letter(column)
            width = max(
                len(str(ws.cell(row, column).value or "")) for row in range(1, ws.max_row + 1)
            )
            ws.column_dimensions[letter].width = min(max(width + 2, 10), 24)
        ws.freeze_panes = "A2"

    workbook.save(path)


def _calculate_crc_scores(student: dict[str, Any]) -> list[float]:
    scores = []

    for column in CRC_COLUMNS:
        score = _to_number(student.get(column["source"]))
        if score is None:
            scores.append(0.0)
            continue

        scores.append(round(score / column["source_max"] * column["official_max"], 2))

    return scores


def _letter_for_score(score: float) -> str:
    for minimum, letter in GRADE_SCALE:
        if score >= minimum:
            return letter
    return "F"


def _available_path(path: Path) -> Path:
    if not path.exists():
        return path
    for index in range(2, 100):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise ProcessingError("Could not find an available output filename.")


def _normalize_header(value: Any) -> str:
    return " ".join(str(value or "").strip().lower().split())


def _has_value(value: Any) -> bool:
    return value is not None and str(value).strip() != ""


def _to_number(value: Any) -> float | None:
    if value is None or str(value).strip() == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Create MTB101 CRC copy-paste LO columns from processed grades."
    )
    parser.add_argument("processed", type=Path, help="Path to the processed grades .xlsx file.")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=None,
        help="Folder where the CRC columns workbook should be saved.",
    )
    args = parser.parse_args()

    output_path = build_mtb101_crc_columns(args.processed, args.output_dir)
    print(f"Created CRC copy-paste workbook: {output_path}")


if __name__ == "__main__":
    main()
