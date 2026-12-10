from __future__ import annotations

import csv
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from io import StringIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from assessment_names import display_assessment, header_matches_assessment
from processor import ProcessingError, available_output_path


@dataclass(frozen=True)
class GradeColumnMap:
    header_row: int
    id_col: int
    first_name_col: int
    last_name_col: int
    assessment_cols: dict[str, tuple[int, ...]]
    assessment_weights: dict[str, float | None]
    assessment_max_points: dict[str, float | None]
    headers: tuple[str, ...]


@dataclass
class AssessmentScale:
    assessment: str
    out_of: float | None
    method: str
    source_columns: list[str]
    blanks_left_out: int = 0
    over_max: list[str] = field(default_factory=list)


def process_grades_file(
    grades_path: Path,
    output_dir: Path,
    mapping_path: Path | None = None,
    log: Callable[[str], None] | None = None,
) -> dict[str, object]:
    """Create a clean grades workbook with one column per assessment.

    Policy (confirmed with the course owner):
    - Several columns for one assessment (e.g. Homework 1-4) are combined with EQUAL weight:
      the average of each column's percentage.
    - A blank (not submitted) entry is LEFT OUT of that average, not counted as zero.
    - Maximum points are never guessed from student scores. They come from the column header
      ('/25', 'out of 25', '[Total Pts: 25 ...]') or from the mapping's optional 'Max Points'.
    """
    logger = log or (lambda message: None)

    if grades_path.suffix.lower() not in {".xlsx", ".xlsm", ".xls"}:
        raise ProcessingError("Please choose a .xlsx, .xlsm, or LMS .xls grades export.")

    output_dir.mkdir(parents=True, exist_ok=True)
    source = _load_grades_workbook(grades_path)
    sheet = source.active
    assessment_plan = _read_assessment_plan(mapping_path)

    column_map = _find_grade_columns(sheet, assessment_plan)
    logger(f"Detected header row: {column_map.header_row}")
    for assessment, columns in column_map.assessment_cols.items():
        logger(
            f"Detected {assessment}: "
            + ", ".join(column_map.headers[index - 1] for index in columns)
        )
    missing_from_export = [
        str(item["assessment"])
        for item in assessment_plan
        if str(item["assessment"]) not in column_map.assessment_cols
    ]
    for assessment in missing_from_export:
        logger(f"Warning: no column found for {assessment} in the grades export.")

    column_max = _column_maximums(column_map)
    scales = _build_scales(column_map, column_max)

    rows = []
    for row_index in range(column_map.header_row + 1, sheet.max_row + 1):
        student_id = sheet.cell(row_index, column_map.id_col).value
        first_name = sheet.cell(row_index, column_map.first_name_col).value
        last_name = sheet.cell(row_index, column_map.last_name_col).value

        if not any(_has_value(value) for value in (student_id, first_name, last_name)):
            continue

        output_row = [student_id, first_name, last_name]
        for assessment in column_map.assessment_cols:
            output_row.append(
                _calculate_assessment_score(
                    sheet, row_index, assessment, column_map, column_max, scales[assessment]
                )
            )
        rows.append(output_row)

    if not rows:
        raise ProcessingError("No student grade rows were found after the header row.")

    for scale in scales.values():
        out_of = _format_number(scale.out_of) if scale.out_of is not None else "raw score"
        logger(f"{scale.assessment}: out of {out_of} ({scale.method}).")
        if scale.blanks_left_out and len(scale.source_columns) == 1:
            logger(
                f"  {scale.blanks_left_out} student(s) have no {scale.assessment} score; "
                "left blank (not zero)."
            )
        elif scale.blanks_left_out:
            logger(
                f"  {scale.blanks_left_out} blank entr{'y was' if scale.blanks_left_out == 1 else 'ies were'} "
                f"left out of {scale.assessment} averages (not counted as zero)."
            )
        for item in scale.over_max:
            logger(f"  Warning: score above maximum: {item}")

    output_path = _save_processed_workbook(
        output_dir / f"{grades_path.stem}_processed.xlsx",
        ("ID", "First Name", "Last Name", *column_map.assessment_cols.keys()),
        rows,
        list(scales.values()),
    )
    logger(f"Created processed grade file: {output_path}")

    return {
        "students": len(rows),
        "homework_columns": len(column_map.assessment_cols.get("Homework", ())),
        "assessments": len(column_map.assessment_cols),
        "output_path": str(output_path),
    }


def _load_grades_workbook(path: Path):
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return load_workbook(path, data_only=True)

    data = path.read_bytes()
    if data.startswith(b"\xd0\xcf\x11\xe0"):
        raise ProcessingError(
            "This is a binary Excel 97-2003 .xls file. Open it in Excel and save it as .xlsx, "
            "then choose the .xlsx file."
        )
    text = _decode_text_export(data)
    if text.lstrip().startswith("<"):
        raise ProcessingError(
            "This .xls file is an HTML page, not a grade table. Open it in Excel and save it as .xlsx."
        )

    rows = list(csv.reader(StringIO(text), delimiter="\t"))
    if not rows:
        raise ProcessingError("No rows were found in the grades export.")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Grades"
    for row in rows:
        sheet.append([_clean_export_cell(value) for value in row])
    return workbook


def _decode_text_export(data: bytes) -> str:
    """Decode an LMS tab-separated export, using the byte-order mark when there is one."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    if data.startswith(b"\xef\xbb\xbf"):
        return data.decode("utf-8-sig")
    sample = data[:400]
    if sample and sample.count(b"\x00") > len(sample) // 4:
        # UTF-16 without a BOM: every other byte is zero for ASCII text.
        return data.decode("utf-16-le" if sample[1:2] == b"\x00" else "utf-16-be")
    for encoding in ("utf-8", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ProcessingError(
        "This .xls file is not a readable LMS text export. Please save it as .xlsx."
    )


def _clean_export_cell(value: object) -> object:
    text = str(value or "").strip()
    if len(text) >= 2 and text[0] == '"' and text[-1] == '"':
        text = text[1:-1]
    number = _to_number(text)
    return number if number is not None and re.fullmatch(r"-?\d+(?:\.\d+)?", text) else text


def _find_grade_columns(sheet, assessment_plan: list[dict[str, object]]) -> GradeColumnMap:
    best_candidate = None
    best_score = -1
    assessment_plan = assessment_plan or _default_assessment_plan()

    for row_index in range(1, min(sheet.max_row, 25) + 1):
        raw_headers = [sheet.cell(row_index, col).value for col in range(1, sheet.max_column + 1)]
        normalized = [_normalize_header(value) for value in raw_headers]

        id_col = _find_column(normalized, ("id", "student id", "student number", "university id"))
        first_col = _find_column(normalized, ("first name", "firstname", "given name"))
        last_col = _find_column(normalized, ("last name", "lastname", "family name", "surname"))
        identity_cols = {id_col, first_col, last_col}
        assessment_cols = {
            str(item["assessment"]): tuple(
                col
                for col in _find_assessment_columns(raw_headers, str(item["assessment"]))
                if col not in identity_cols
            )
            for item in assessment_plan
        }
        assessment_cols = {key: value for key, value in assessment_cols.items() if value}
        assessment_cols = _deduplicate_assessment_columns(assessment_cols)

        found = [id_col, first_col, last_col]
        score = sum(1 for value in found if value is not None) + len(assessment_cols)
        if score > best_score:
            best_score = score
            best_candidate = (row_index, normalized, found, assessment_cols)

        if all(value is not None for value in found) and assessment_cols:
            return GradeColumnMap(
                header_row=row_index,
                id_col=id_col,
                first_name_col=first_col,
                last_name_col=last_col,
                assessment_cols=assessment_cols,
                assessment_weights={
                    str(item["assessment"]): item.get("weight") for item in assessment_plan
                },
                assessment_max_points={
                    str(item["assessment"]): item.get("max_points") for item in assessment_plan
                },
                headers=tuple(str(value or "") for value in raw_headers),
            )

    missing = []
    if best_candidate:
        _, _, found, assessment_cols = best_candidate
        labels = ("ID", "First Name", "Last Name")
        missing.extend(label for label, value in zip(labels, found) if value is None)
        if not assessment_cols:
            missing.append("assessment columns from syllabus mapping")
    else:
        missing.append("header row")

    raise ProcessingError("Could not detect required grade columns: " + ", ".join(missing))


def _read_assessment_plan(mapping_path: Path | None) -> list[dict[str, object]]:
    if mapping_path is None:
        return _default_assessment_plan()
    if not mapping_path.exists():
        raise ProcessingError("The selected syllabus mapping file does not exist.")

    workbook = load_workbook(mapping_path, data_only=True)
    sheet = workbook["Mapping"] if "Mapping" in workbook.sheetnames else workbook.active
    headers = [_normalize_header(cell.value) for cell in sheet[1]]
    if "assessment" not in headers:
        raise ProcessingError("Syllabus mapping must contain an Assessment column.")

    assessment_col = headers.index("assessment") + 1
    weight_col = headers.index("weight") + 1 if "weight" in headers else None
    max_col = next(
        (index + 1 for index, header in enumerate(headers) if header.startswith("max points")),
        None,
    )
    plan_by_name: dict[str, dict[str, object]] = {}
    for row in range(2, sheet.max_row + 1):
        assessment = sheet.cell(row, assessment_col).value
        if not _has_value(assessment):
            continue
        assessment_name = display_assessment(assessment)
        weight = _to_number(sheet.cell(row, weight_col).value) if weight_col else None
        max_points = _to_number(sheet.cell(row, max_col).value) if max_col else None
        existing = plan_by_name.get(assessment_name)
        if existing is None:
            plan_by_name[assessment_name] = {
                "assessment": assessment_name,
                "weight": weight,
                "max_points": max_points,
            }
        else:
            if existing.get("weight") is None and weight is not None:
                existing["weight"] = weight
            if existing.get("max_points") is None and max_points is not None:
                existing["max_points"] = max_points

    plan = list(plan_by_name.values())
    if not plan:
        raise ProcessingError("No assessments were found in the syllabus mapping file.")
    return plan


def _default_assessment_plan() -> list[dict[str, object]]:
    # No weights here on purpose: official weights must come from the syllabus mapping.
    return [
        {"assessment": "Homework", "weight": None, "max_points": None},
        {"assessment": "Exam 1", "weight": None, "max_points": None},
        {"assessment": "Exam 2", "weight": None, "max_points": None},
        {"assessment": "Final Exam", "weight": None, "max_points": None},
    ]


def _find_assessment_columns(raw_headers: list[object], assessment: str) -> tuple[int, ...]:
    return tuple(
        index
        for index, header in enumerate(raw_headers, start=1)
        if _has_value(header) and header_matches_assessment(header, assessment)
    )


def _deduplicate_assessment_columns(
    assessment_cols: dict[str, tuple[int, ...]]
) -> dict[str, tuple[int, ...]]:
    by_columns: dict[tuple[int, ...], str] = {}
    for assessment, columns in assessment_cols.items():
        current = by_columns.get(columns)
        if current is None or _prefer_assessment_name(assessment, current):
            by_columns[columns] = assessment

    deduped = {}
    for assessment, columns in assessment_cols.items():
        if by_columns[columns] == assessment:
            deduped[assessment] = columns
    return deduped


def _prefer_assessment_name(candidate: str, current: str) -> bool:
    if _normalize_header(candidate).replace(" ", "") == _normalize_header(current).replace(" ", ""):
        return " " not in candidate
    candidate_has_number = bool(re.search(r"\d", candidate))
    current_has_number = bool(re.search(r"\d", current))
    if candidate_has_number != current_has_number:
        return candidate_has_number
    return len(candidate) > len(current)


def _find_column(headers: list[str], aliases: tuple[str, ...]) -> int | None:
    alias_set = {_normalize_header(alias) for alias in aliases}
    for index, header in enumerate(headers, start=1):
        if header in alias_set:
            return index
    for index, header in enumerate(headers, start=1):
        if any(alias in header for alias in alias_set if len(alias) > 2):
            return index
    return None


def _column_maximums(column_map: GradeColumnMap) -> dict[str, dict[int, float | None]]:
    """Maximum points per source column, from the header or the mapping. Never guessed."""
    maximums: dict[str, dict[int, float | None]] = {}
    problems = []

    for assessment, columns in column_map.assessment_cols.items():
        maximums[assessment] = {}
        mapping_max = column_map.assessment_max_points.get(assessment)
        for col in columns:
            header = column_map.headers[col - 1]
            header_max = _extract_points_from_header(header)
            if header_max:
                maximums[assessment][col] = header_max
            elif mapping_max and len(columns) == 1:
                maximums[assessment][col] = mapping_max
            else:
                maximums[assessment][col] = None

        needs_scaling = column_map.assessment_weights.get(assessment) is not None or len(columns) > 1
        if needs_scaling:
            for col in columns:
                if maximums[assessment][col] is None:
                    problems.append(
                        f"- {assessment}: column '{column_map.headers[col - 1]}' has no maximum points"
                    )

    if problems:
        raise ProcessingError(
            "Maximum points are needed to scale these scores, and the app will not guess them "
            "from the highest student score:\n"
            + "\n".join(problems)
            + "\n\nFix: add the maximum to the column header in a copy of the export "
            "(for example 'Exam 1 /25' or 'Exam 1 [Total Pts: 25]'), or, for an assessment "
            "with a single column, fill 'Max Points' for it in the syllabus mapping workbook."
        )
    return maximums


def _build_scales(
    column_map: GradeColumnMap, column_max: dict[str, dict[int, float | None]]
) -> dict[str, AssessmentScale]:
    scales = {}
    for assessment, columns in column_map.assessment_cols.items():
        weight = column_map.assessment_weights.get(assessment)
        maxima = [column_max[assessment][col] for col in columns]
        source_columns = [column_map.headers[col - 1] for col in columns]
        if weight is not None:
            out_of = weight
            method = (
                "scaled to the syllabus weight"
                if len(columns) == 1
                else f"equal-weight average of {len(columns)} columns, scaled to the syllabus weight"
            )
        elif len(columns) > 1:
            out_of = sum(value for value in maxima if value)
            method = (
                f"equal-weight average of {len(columns)} columns, scaled to their combined "
                "maximum (no syllabus weight given)"
            )
        else:
            out_of = maxima[0]
            method = "raw score copied (no syllabus weight given)"
        scales[assessment] = AssessmentScale(assessment, out_of, method, source_columns)
    return scales


def _calculate_assessment_score(
    sheet,
    row_index: int,
    assessment: str,
    column_map: GradeColumnMap,
    column_max: dict[str, dict[int, float | None]],
    scale: AssessmentScale,
) -> float | str | None:
    columns = column_map.assessment_cols[assessment]
    target_points = column_map.assessment_weights.get(assessment)

    if len(columns) == 1 and target_points is None:
        return _number_or_blank(sheet.cell(row_index, columns[0]).value)

    if target_points is None:
        target_points = scale.out_of

    normalized_scores = []
    for col in columns:
        value = _to_number(sheet.cell(row_index, col).value)
        max_points = column_max[assessment][col]
        if value is None:
            scale.blanks_left_out += 1
            continue
        if not max_points or max_points <= 0:
            continue
        if value > max_points:
            scale.over_max.append(
                f"row {row_index}, '{column_map.headers[col - 1]}': {_format_number(value)} "
                f"> {_format_number(max_points)}"
            )
        normalized_scores.append(value / max_points)

    if not normalized_scores:
        return None

    return round((sum(normalized_scores) / len(normalized_scores)) * target_points, 2)


def _write_processed_workbook(
    output_path: Path,
    headers: tuple[str, ...],
    rows: list[list[object]],
    scales: list[AssessmentScale],
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Processed Grades"
    sheet.append(list(headers))

    for row in rows:
        sheet.append(row)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    for column in range(1, sheet.max_column + 1):
        letter = get_column_letter(column)
        values = [sheet.cell(row, column).value for row in range(1, sheet.max_row + 1)]
        width = min(max(len(str(value or "")) for value in values) + 3, 38)
        sheet.column_dimensions[letter].width = width

    for row in sheet.iter_rows(min_row=2, min_col=4, max_col=sheet.max_column):
        for cell in row:
            cell.number_format = "0.00"

    sheet.freeze_panes = "A2"

    scale_sheet = workbook.create_sheet("Scales")
    scale_sheet.append(["Assessment", "Out Of", "How Calculated", "Blank Entries Left Out", "Source Columns"])
    for scale in scales:
        scale_sheet.append(
            [
                scale.assessment,
                scale.out_of,
                scale.method,
                scale.blanks_left_out,
                "; ".join(scale.source_columns),
            ]
        )
    for cell in scale_sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for letter, width in zip("ABCDE", (16, 10, 60, 22, 80)):
        scale_sheet.column_dimensions[letter].width = width

    workbook.save(output_path)


def _save_processed_workbook(
    path: Path,
    headers: tuple[str, ...],
    rows: list[list[object]],
    scales: list[AssessmentScale],
) -> Path:
    candidate = available_output_path(path)
    for _ in range(20):
        try:
            _write_processed_workbook(candidate, headers, rows, scales)
            return candidate
        except PermissionError:
            candidate = available_output_path(
                candidate.with_name(f"{candidate.stem}_locked{candidate.suffix}")
            )
    raise ProcessingError(
        "Could not save the processed grades file. Close open output files and try again."
    )


def _extract_points_from_header(header: object) -> float | None:
    # The LMS "[Total Pts: 25 Score]" wins over '/', so a date such as "Quiz 1 10/12" in the
    # same header is not read as "out of 12".
    text = str(header or "")
    for pattern in (
        r"(?:total\s*pts?|points?)\s*:\s*(\d+(?:\.\d+)?)",
        r"(?:out\s*of|/)\s*(\d+(?:\.\d+)?)",
    ):
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return float(match.group(1))
    return None


def _normalize_header(value: object) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip().lower())


def _has_value(value: object) -> bool:
    return value is not None and str(value).strip() != ""


def _to_number(value: object) -> float | None:
    if value is None or str(value).strip() == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).strip().replace("%", ""))
    except ValueError:
        return None


def _number_or_blank(value: object) -> float | str:
    number = _to_number(value)
    return "" if number is None else number


def _format_number(value: float | None) -> str:
    if value is None:
        return ""
    return f"{value:g}"
