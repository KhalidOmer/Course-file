from __future__ import annotations

import gc
import re
import shutil
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from assessment_names import LO_PATTERN, canonical_assessment, display_assessment, normalize_text
from processor import (
    ProcessingError,
    available_output_path,
    clean_text,
    format_sheet,
    has_value,
    to_number,
)


@dataclass(frozen=True)
class Target:
    column: int
    column_letter: str
    assessment: str
    lo: str
    max_points: float | None


@dataclass
class CrcLayout:
    sheet_name: str
    header_row: int
    lo_row: int
    assessment_row: int
    number_col: int | None
    first_name_col: int
    last_name_col: int
    id_col: int
    targets: list[Target]
    total_col: int | None
    letter_col: int | None
    first_student_row: int
    last_student_row: int | None  # None means the template has no footer below the students
    warnings: list[str] = field(default_factory=list)

    @property
    def capacity(self) -> int | None:
        if self.last_student_row is None:
            return None
        return self.last_student_row - self.first_student_row + 1

    @property
    def max_total(self) -> float | None:
        maxima = [target.max_points for target in self.targets]
        if not maxima or any(value is None for value in maxima):
            return None
        return float(sum(maxima))


FIRST_NAME_HEADERS = {"first name", "firstname", "given name"}
LAST_NAME_HEADERS = {"last name", "lastname", "family name", "surname"}
ID_HEADERS = {"id", "student id", "university id", "student number", "student no"}
NUMBER_HEADER = re.compile(r"^(s\.?\s*#|#|no\.?|sr\.?|serial|s\.?\s*no\.?)$")
LETTER_HEADERS = {"letter", "letter grade", "grade"}
FOOTER_LABEL = re.compile(r"^(average|mean|total|%|percent|class|max|min|summary|std|grade|grades)\b")
FOOTER_FORMULA = re.compile(r"^=\s*(AVERAGE|COUNT|COUNTA|COUNTIF|MAX|MIN|STDEV|MEDIAN|SUM)\w*\(.*:", re.I)
GRADE_TOKEN = r"(?:[A-F][+-]?|US|U|S|I|IP|W|WA)"


def write_crc_file(
    processed_grades_path: Path,
    mapping_path: Path,
    crc_template_path: Path,
    output_dir: Path,
    manual_scores_path: Path | None = None,
    syllabus_path: Path | None = None,
    log: Callable[[str], None] | None = None,
    letter_map: dict[str, str] | None = None,
) -> dict[str, object]:
    """Fill a copy of a CRC workbook. The template itself is never modified.

    The layout (sheet, header rows, LO columns, maximum points, total and letter columns,
    student rows and the footer below them) is read from the template, not assumed.
    When one assessment feeds more than one LO column, the per-LO split is entered by hand
    in a manual-scores workbook and must add up to the student's assessment grade.
    """
    logger = log or (lambda message: None)
    letter_map = letter_map or {}

    for path, label in (
        (processed_grades_path, "processed grades"),
        (mapping_path, "syllabus mapping"),
        (crc_template_path, "CRC workbook"),
    ):
        if not path.exists():
            raise ProcessingError(f"The selected {label} file does not exist.")
    if manual_scores_path and not manual_scores_path.exists():
        raise ProcessingError("The selected manual scores file does not exist.")
    if syllabus_path and not syllabus_path.exists():
        raise ProcessingError("The selected syllabus file does not exist.")

    output_dir.mkdir(parents=True, exist_ok=True)
    students, processed_assessments = _read_processed_grades(processed_grades_path)
    mapping = _read_mapping(mapping_path)
    layout = read_crc_layout(crc_template_path)
    grade_key = _read_grade_key_from_syllabus(syllabus_path) if syllabus_path else []

    logger(f"Loaded {len(students)} student(s).")
    _log_layout(layout, logger)
    for warning in layout.warnings:
        logger(f"Warning: {warning}")

    targets_by_assessment: dict[str, list[Target]] = {}
    for target in layout.targets:
        targets_by_assessment.setdefault(target.assessment, []).append(target)

    missing = [name for name in targets_by_assessment if name not in processed_assessments]
    if missing:
        raise ProcessingError(
            "The CRC template expects these assessments, but the processed grades file has no "
            "column for them: " + ", ".join(missing) + ". Check the syllabus mapping and rerun "
            "Grade Processing."
        )
    for assessment, targets in targets_by_assessment.items():
        crc_los = sorted({target.lo for target in targets})
        mapped_los = sorted(mapping.get(assessment, []))
        if mapped_los and mapped_los != crc_los:
            logger(
                f"Warning: the syllabus mapping links {assessment} to {', '.join(mapped_los)}, "
                f"but the CRC template has it under {', '.join(crc_los)}. The CRC template is used."
            )

    if grade_key:
        logger(
            "Grading key: "
            + ", ".join(
                f"{_display_letter(band['letter'], letter_map)}={band['description']}" for band in grade_key
            )
        )
    else:
        logger("No grading key selected; the Letter column will be cleared and left blank.")

    manual_assessments = [name for name, targets in targets_by_assessment.items() if len(targets) > 1]
    manual_targets = [target for name in manual_assessments for target in targets_by_assessment[name]]

    if layout.capacity is not None and len(students) > layout.capacity:
        raise ProcessingError(
            f"The CRC template has room for {layout.capacity} students "
            f"(rows {layout.first_student_row}-{layout.last_student_row} of '{layout.sheet_name}'), "
            f"but there are {len(students)}. Insert extra rows inside that block in Excel "
            "(so the Average and grade-count formulas grow with it), save the template, and run "
            "the CRC Writer again."
        )

    if manual_targets and manual_scores_path is None:
        manual_template_path = available_output_path(
            output_dir / f"{crc_template_path.stem}_manual_scores.xlsx"
        )
        _write_manual_template(manual_template_path, students, manual_targets, mapping)
        for target in manual_targets:
            max_text = f" (max {target.max_points:g})" if target.max_points is not None else ""
            logger(
                f"Manual score needed: {target.assessment} {target.lo} for CRC column "
                f"{target.column_letter}{max_text}"
            )
        logger(f"Created manual-entry file: {manual_template_path}")
        return {
            "manual_required": True,
            "manual_targets": len(manual_targets),
            "students": len(students),
            "flagged": [],
            "output_path": str(manual_template_path),
        }

    manual_scores = _read_manual_scores(manual_scores_path) if manual_scores_path else {}
    rows, flagged, warnings = _build_rows(students, layout, targets_by_assessment, manual_scores)
    for warning in warnings:
        logger(f"Warning: {warning}")

    suffix = crc_template_path.suffix.lower() if crc_template_path.suffix.lower() in {".xlsx", ".xlsm"} else ".xlsx"
    output_path = available_output_path(output_dir / f"{crc_template_path.stem}_filled{suffix}")
    _write_filled_crc(crc_template_path, output_path, layout, rows, grade_key, letter_map, logger)
    try:
        _check_filled_crc(output_path, layout, students, targets_by_assessment, grade_key, letter_map)
    except ProcessingError:
        output_path.unlink(missing_ok=True)  # never leave a wrong file that looks right
        raise
    logger(
        f"Check passed: read back {len(students)} student row(s); names, IDs, LO scores, totals "
        "and letters match the processed grades."
    )

    for item in flagged:
        logger(f"Flagged (letter left blank): {item}")
    logger(f"Created filled CRC workbook: {output_path}")
    return {
        "manual_required": False,
        "manual_targets": len(manual_targets),
        "students": len(students),
        "flagged": flagged,
        "output_path": str(output_path),
    }


# --------------------------------------------------------------------------- helpers for the GUI


def grade_key_letters(syllabus_path: Path) -> list[tuple[str, str]]:
    """(letter, description) pairs from the syllabus grading key, in syllabus order."""
    return [(band["letter"], band["description"]) for band in _read_grade_key_from_syllabus(syllabus_path)]


def template_counted_letters(crc_template_path: Path) -> list[str]:
    """Letters that the template's own COUNTIF formulas count in the Letter column."""
    layout = read_crc_layout(crc_template_path)
    if layout.letter_col is None:
        return []
    workbook = load_workbook(crc_template_path, data_only=False)
    sheet = workbook[layout.sheet_name]
    column = get_column_letter(layout.letter_col)
    letters: list[str] = []
    for row in sheet.iter_rows():
        for cell in row:
            value = cell.value
            if not isinstance(value, str) or "COUNTIF" not in value.upper():
                continue
            for match in re.finditer(r"COUNTIFS?\(\s*([^,]+?)\s*,\s*([^,)]+)", value, re.IGNORECASE):
                range_text, criterion = match.group(1), match.group(2).strip()
                if not re.search(rf"(?<![A-Z]){column}\$?\d", range_text.upper().replace("$", "")):
                    continue
                if criterion.startswith('"'):
                    letter = criterion.strip('"')
                elif re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+", criterion):
                    letter = sheet[criterion.replace("$", "")].value
                else:
                    continue
                letter = str(letter or "").strip()
                if letter and letter not in letters:
                    letters.append(letter)
    return letters


def crc_needs_manual_scores(crc_template_path: Path) -> bool:
    layout = read_crc_layout(crc_template_path)
    counts: dict[str, int] = {}
    for target in layout.targets:
        counts[target.assessment] = counts.get(target.assessment, 0) + 1
    return any(count > 1 for count in counts.values())


# --------------------------------------------------------------------------- layout


def read_crc_layout(path: Path) -> CrcLayout:
    workbook = load_workbook(path, data_only=False)
    names = workbook.sheetnames
    ordered = (["Grade Sheet"] if "Grade Sheet" in names else []) + [n for n in names if n != "Grade Sheet"]

    for name in ordered:
        sheet = workbook[name]
        identity = _find_identity_row(sheet)
        if identity is None:
            continue
        header_row, number_col, first_col, last_col, id_col = identity
        merged = _merged_values(sheet)
        lo_row = _find_lo_row(sheet, header_row)
        if lo_row is None:
            continue
        assessment_row = _find_assessment_row(sheet, lo_row, merged)
        if assessment_row is None:
            raise ProcessingError(
                f"Found LO labels on row {lo_row} of '{name}', but no assessment names above them."
            )
        warnings: list[str] = []
        targets = _find_targets(sheet, header_row, lo_row, assessment_row, merged, warnings)
        if not targets:
            continue
        last_target = max(target.column for target in targets)
        total_col = _find_total_column(sheet, (assessment_row, lo_row, header_row), merged, last_target)
        letter_col = _find_letter_column(sheet, header_row, last_target)
        if total_col is None:
            warnings.append("no 'Total' column found; totals will not be written.")
        if letter_col is None:
            warnings.append("no 'Letter' column found; letters will not be written.")
        first_student_row = header_row + 1
        last_student_row = _find_block_end(sheet, first_student_row, number_col, first_col, last_col, id_col, targets)
        return CrcLayout(
            sheet_name=name,
            header_row=header_row,
            lo_row=lo_row,
            assessment_row=assessment_row,
            number_col=number_col,
            first_name_col=first_col,
            last_name_col=last_col,
            id_col=id_col,
            targets=targets,
            total_col=total_col,
            letter_col=letter_col,
            first_student_row=first_student_row,
            last_student_row=last_student_row,
            warnings=warnings,
        )

    raise ProcessingError(
        "Could not find the CRC grade table. Expected a sheet (normally 'Grade Sheet') with a "
        "header row containing First Name, Last Name and ID, LO labels (LO 1, LO 2, ...) above "
        "it, and assessment names above the LO labels."
    )


def _find_identity_row(sheet) -> tuple[int, int | None, int, int, int] | None:
    for row in range(1, min(sheet.max_row, 40) + 1):
        texts = {
            column: _normalize(sheet.cell(row, column).value)
            for column in range(1, sheet.max_column + 1)
        }
        first = next((c for c, t in texts.items() if t in FIRST_NAME_HEADERS), None)
        last = next((c for c, t in texts.items() if t in LAST_NAME_HEADERS), None)
        ident = next((c for c, t in texts.items() if t in ID_HEADERS), None)
        if first and last and ident:
            number = next((c for c, t in texts.items() if t and NUMBER_HEADER.match(t)), None)
            return row, number, first, last, ident
    return None


def _find_lo_row(sheet, header_row: int) -> int | None:
    for row in list(range(header_row - 1, 0, -1)) + [header_row]:
        if any(_first_lo(sheet.cell(row, column).value) for column in range(1, sheet.max_column + 1)):
            return row
    return None


def _find_assessment_row(sheet, lo_row: int, merged: dict[tuple[int, int], object]) -> int | None:
    lo_columns = [
        column for column in range(1, sheet.max_column + 1) if _first_lo(sheet.cell(lo_row, column).value)
    ]
    for row in range(lo_row - 1, 0, -1):
        if any(canonical_assessment(_cell_value(sheet, row, column, merged)) for column in lo_columns):
            return row
    return None


def _find_targets(sheet, header_row, lo_row, assessment_row, merged, warnings) -> list[Target]:
    targets = []
    current = None
    for column in range(1, sheet.max_column + 1):
        lo = _first_lo(sheet.cell(lo_row, column).value)
        raw = _cell_value(sheet, assessment_row, column, merged)
        if has_value(raw):
            current = display_assessment(raw)
        if not lo:
            continue
        if not has_value(raw):
            if current is None:
                warnings.append(f"LO column {get_column_letter(column)} has no assessment name; skipped.")
                continue
            warnings.append(
                f"column {get_column_letter(column)} ({lo}) has no assessment name; using '{current}' "
                "from the column to its left."
            )
        max_points = None
        if lo_row != header_row:
            max_points = to_number(sheet.cell(header_row, column).value)
        targets.append(
            Target(
                column=column,
                column_letter=get_column_letter(column),
                assessment=current,
                lo=lo,
                max_points=max_points,
            )
        )
    return targets


def _find_total_column(sheet, rows, merged, last_target: int) -> int | None:
    for column in range(last_target + 1, sheet.max_column + 1):
        for row in rows:
            if "total" in _normalize(_cell_value(sheet, row, column, merged)):
                return column
    return None


def _find_letter_column(sheet, header_row: int, last_target: int) -> int | None:
    for column in range(last_target + 1, sheet.max_column + 1):
        if _normalize(sheet.cell(header_row, column).value) in LETTER_HEADERS:
            return column
    return None


def _find_block_end(sheet, first_row, number_col, first_col, last_col, id_col, targets) -> int | None:
    # Footer labels ("Average", "% Satisfactory") sit in the row-number column, or in column A.
    # When column A is the first-name column, a label there only counts on a row without a
    # student ID, so a student called "Max" is never mistaken for a footer.
    label_columns = sorted({column for column in (1, number_col) if column}) or [first_col]
    for row in range(first_row, sheet.max_row + 1):
        has_id = has_value(sheet.cell(row, id_col).value)
        for column in label_columns:
            if has_id and column in (first_col, last_col):
                continue
            value = sheet.cell(row, column).value
            if isinstance(value, str) and FOOTER_LABEL.match(_normalize(value)):
                return row - 1
        for target in targets:
            value = sheet.cell(row, target.column).value
            if isinstance(value, str) and FOOTER_FORMULA.match(value.strip()):
                return row - 1
    return None


def _merged_values(sheet) -> dict[tuple[int, int], object]:
    values = {}
    for merged_range in sheet.merged_cells.ranges:
        top_left = sheet.cell(merged_range.min_row, merged_range.min_col).value
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for column in range(merged_range.min_col, merged_range.max_col + 1):
                values[(row, column)] = top_left
    return values


def _cell_value(sheet, row, column, merged) -> object:
    if (row, column) in merged:
        return merged[(row, column)]
    return sheet.cell(row, column).value


def _log_layout(layout: CrcLayout, logger) -> None:
    block = (
        f"rows {layout.first_student_row}-{layout.last_student_row} (room for {layout.capacity})"
        if layout.last_student_row
        else f"from row {layout.first_student_row} (no footer found)"
    )
    logger(f"CRC sheet '{layout.sheet_name}': students {block}.")
    logger(
        "CRC targets: "
        + ", ".join(
            f"{t.column_letter}={t.assessment} {t.lo}" + (f" (max {t.max_points:g})" if t.max_points is not None else "")
            for t in layout.targets
        )
    )
    total = get_column_letter(layout.total_col) if layout.total_col else "none"
    letter = get_column_letter(layout.letter_col) if layout.letter_col else "none"
    logger(f"Total column: {total}; Letter column: {letter}.")


# --------------------------------------------------------------------------- inputs


def _read_processed_grades(path: Path) -> tuple[list[dict[str, object]], set[str]]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook["Processed Grades"] if "Processed Grades" in workbook.sheetnames else workbook.active
    raw_headers = [cell.value for cell in sheet[1]]
    headers = [_normalize(value) for value in raw_headers]
    for required in ("id", "first name", "last name"):
        if required not in headers:
            raise ProcessingError(f"Processed grades file is missing: {required}")

    id_index = headers.index("id")
    first_index = headers.index("first name")
    last_index = headers.index("last name")
    assessment_columns = {
        index: display_assessment(raw)
        for index, raw in enumerate(raw_headers)
        if index not in (id_index, first_index, last_index) and has_value(raw)
    }

    students = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not any(has_value(value) for value in row):
            continue
        scores = {
            name: (to_number(row[index]) if index < len(row) else None)
            for index, name in assessment_columns.items()
        }
        students.append(
            {
                "id": row[id_index],
                "first name": row[first_index],
                "last name": row[last_index],
                "scores": scores,
            }
        )

    if not students:
        raise ProcessingError("No students were found in the processed grades file.")
    return students, set(assessment_columns.values())


def _read_mapping(path: Path) -> dict[str, list[str]]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook["Mapping"] if "Mapping" in workbook.sheetnames else workbook.active
    headers = [_normalize(cell.value) for cell in sheet[1]]
    try:
        assessment_col = headers.index("assessment") + 1
        los_col = headers.index("learning outcomes") + 1
    except ValueError as exc:
        raise ProcessingError("Mapping file must have Assessment and Learning Outcomes columns.") from exc

    mapping: dict[str, list[str]] = {}
    for row in range(2, sheet.max_row + 1):
        raw = sheet.cell(row, assessment_col).value
        if not has_value(raw):
            continue
        mapping[display_assessment(raw)] = _extract_los(sheet.cell(row, los_col).value)
    return mapping


def _write_manual_template(
    output_path: Path,
    students: list[dict[str, object]],
    manual_targets: list[Target],
    mapping: dict[str, list[str]],
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Manual Scores"

    assessments = list(dict.fromkeys(target.assessment for target in manual_targets))
    headers = ["ID", "First Name", "Last Name"]
    manual_columns = []
    for assessment in assessments:
        headers.append(f"{assessment} Source Grade")
        for target in (t for t in manual_targets if t.assessment == assessment):
            headers.append(_manual_header(target))
            manual_columns.append(len(headers))
    sheet.append(headers)

    for student in students:
        row = [student["id"], student["first name"], student["last name"]]
        for assessment in assessments:
            row.append(student["scores"].get(assessment))
            row.extend("" for _ in (t for t in manual_targets if t.assessment == assessment))
        sheet.append(row)

    format_sheet(sheet, 32)
    entry_fill = PatternFill("solid", fgColor="FFF2CC")
    for column in manual_columns:
        for row in range(2, sheet.max_row + 1):
            sheet.cell(row, column).fill = entry_fill

    for assessment in assessments:
        los = [t.lo for t in manual_targets if t.assessment == assessment]
        _write_questions_sheet(workbook.create_sheet(_questions_title(assessment)), students, los, entry_fill)

    guide = workbook.create_sheet("Instructions")
    guide.append(["How to fill the manual scores"])
    guide.append(
        [
            "Either fill every yellow cell on Manual Scores yourself, or let the app add up "
            "question marks: on the '<assessment> questions' sheet, type the LO of each question in "
            "row 2 (e.g. LO3) and each student's mark per question below; leave the yellow cells "
            "on Manual Scores blank. For each student, the LO scores of an assessment must add up "
            "to that assessment's Source Grade. Leave them blank only when the Source Grade is "
            "blank (the student will be flagged and their letter left blank). Do not change the IDs."
        ]
    )
    guide.append([])
    guide.append(["Manual column", "Goes to CRC column", "Max points (from CRC)", "Syllabus LOs"])
    for target in manual_targets:
        guide.append(
            [
                _manual_header(target),
                target.column_letter,
                target.max_points,
                ", ".join(mapping.get(target.assessment, [])),
            ]
        )
    guide["A1"].font = Font(bold=True, size=13)
    guide["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    guide.merge_cells("A2:D2")
    guide.row_dimensions[2].height = 105
    for cell in guide[4]:
        cell.font = Font(bold=True)
    for letter, width in zip("ABCD", (34, 20, 22, 20)):
        guide.column_dimensions[letter].width = width

    workbook.save(output_path)


QUESTION_COLUMNS = 15  # empty question columns offered; more can be added in Excel
_QUESTIONS_SUFFIX = " questions"


def _questions_title(assessment: str) -> str:
    """Sheet title for an assessment's question marks (Excel allows 31 characters, no []:*?/\\)."""
    name = re.sub(r"[\[\]:*?/\\]", "-", assessment)[: 31 - len(_QUESTIONS_SUFFIX)].strip()
    return name + _QUESTIONS_SUFFIX


def _write_questions_sheet(sheet, students, los: list[str], entry_fill) -> None:
    sheet.append(["ID", "First Name", "Last Name", *(f"Q{n}" for n in range(1, QUESTION_COLUMNS + 1))])
    sheet.append(["LO of each question \u2192", "", f"({', '.join(los)})"])
    for student in students:
        sheet.append([student["id"], student["first name"], student["last name"]])
    format_sheet(sheet, 24)
    for column in range(4, QUESTION_COLUMNS + 4):
        for row in range(2, sheet.max_row + 1):
            sheet.cell(row, column).fill = entry_fill
        sheet.column_dimensions[get_column_letter(column)].width = 8
    for cell in sheet[2]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "D3"


def _read_question_scores(workbook, assessment_los: dict[str, list[str]]) -> dict[tuple[str, str, str], float]:
    """LO scores added up from the '<assessment> questions' sheets: {(id, assessment, lo): sum}.

    Only students with at least one question mark are included.
    """
    scores: dict[tuple[str, str, str], float] = {}
    problems: list[str] = []
    for assessment, los in assessment_los.items():
        title = _questions_title(assessment)
        if title not in workbook.sheetnames:
            continue
        sheet = workbook[title]
        known = {_normalize(lo): lo for lo in los}
        question_lo: dict[int, str] = {}
        for column in range(4, sheet.max_column + 1):
            question = _text(sheet.cell(1, column).value) or get_column_letter(column)
            raw = sheet.cell(2, column).value
            used = any(has_value(sheet.cell(row, column).value) for row in range(3, sheet.max_row + 1))
            if not has_value(raw):
                if used:
                    problems.append(f"'{title}': {question} has marks but no LO in row 2.")
                continue
            lo = _first_lo(raw)
            if lo is None or _normalize(lo) not in known:
                problems.append(f"'{title}': {question} has LO '{raw}'; use one of {', '.join(los)}.")
                continue
            question_lo[column] = known[_normalize(lo)]
        for row in range(3, sheet.max_row + 1):
            student_id = sheet.cell(row, 1).value
            if not has_value(student_id):
                continue
            sums = {lo: 0.0 for lo in los}
            any_mark = False
            for column, lo in question_lo.items():
                raw = sheet.cell(row, column).value
                if not has_value(raw):
                    continue
                number = to_number(raw)
                if number is None:
                    problems.append(f"'{title}': ID {student_id}, {sheet.cell(1, column).value}: '{raw}' is not a number.")
                    continue
                sums[lo] += number
                any_mark = True
            if any_mark:
                for lo, total in sums.items():
                    scores[(_id_key(student_id), assessment, lo)] = round(total, 6)
    if problems:
        raise ProcessingError("Please fix the question marks in the manual scores file:\n- " + "\n- ".join(problems[:15]))
    return scores


def _read_manual_scores(path: Path) -> dict[tuple[str, str, str], object]:
    workbook = load_workbook(path, data_only=True)
    sheet = workbook["Manual Scores"] if "Manual Scores" in workbook.sheetnames else workbook.active
    headers = [str(cell.value or "").strip() for cell in sheet[1]]
    normalized = [_normalize(header) for header in headers]
    if "id" not in normalized:
        raise ProcessingError("Manual scores file must include an ID column.")
    id_col = normalized.index("id") + 1

    score_columns = {}
    for index, header in enumerate(headers, start=1):
        match = re.match(r"^(.*?)\s+((?:C)?LO\s*\d+)\s+Manual Score$", header, re.IGNORECASE)
        if match:
            score_columns[index] = (display_assessment(match.group(1)), _first_lo(match.group(2)))
    if not score_columns:
        raise ProcessingError("Manual scores file has no manual score columns.")

    scores = {}
    for row in range(2, sheet.max_row + 1):
        student_id = sheet.cell(row, id_col).value
        if not has_value(student_id):
            continue
        for column, (assessment, lo) in score_columns.items():
            scores[(_id_key(student_id), assessment, lo)] = sheet.cell(row, column).value

    # marks per question, added up per LO; a value typed on Manual Scores wins
    assessment_los: dict[str, list[str]] = {}
    for assessment, lo in score_columns.values():
        assessment_los.setdefault(assessment, []).append(lo)
    for key, total in _read_question_scores(workbook, assessment_los).items():
        if not has_value(scores.get(key)):
            scores[key] = total
    return scores


# --------------------------------------------------------------------------- building rows


def _build_rows(students, layout: CrcLayout, targets_by_assessment, manual_scores):
    errors: list[str] = []
    warnings: list[str] = []
    flagged: list[str] = []
    rows = []

    for student in students:
        values: dict[int, float | None] = {}
        missing_assessments = []
        key = _id_key(student["id"])
        for assessment, targets in targets_by_assessment.items():
            source = student["scores"].get(assessment)
            if len(targets) == 1:
                values[targets[0].column] = source
                if source is None:
                    missing_assessments.append(assessment)
                continue

            manual = {}
            for target in targets:
                raw = manual_scores.get((key, assessment, target.lo))
                number = to_number(raw)
                if has_value(raw) and number is None:
                    errors.append(f"ID {student['id']}: {assessment} {target.lo} manual score '{raw}' is not a number.")
                manual[target] = number
            given = [value for value in manual.values() if value is not None]
            if source is None:
                if given and len(given) == len(targets):
                    warnings.append(
                        f"ID {student['id']}: {assessment} has manual scores but no source grade to check them against."
                    )
                else:
                    missing_assessments.append(assessment)
                    manual = {target: None for target in targets}
            else:
                blank = [target.lo for target, value in manual.items() if value is None]
                if blank:
                    errors.append(
                        f"ID {student['id']}: missing manual score for {assessment} {', '.join(blank)}."
                    )
                elif abs(sum(given) - source) > 0.01:
                    errors.append(
                        f"ID {student['id']}: {assessment} LO scores add up to {sum(given):g}, "
                        f"but the {assessment} grade is {source:g}."
                    )
            for target, value in manual.items():
                values[target.column] = value

        for target in layout.targets:
            value = values.get(target.column)
            if value is None:
                continue
            if value < -0.005 or (target.max_points is not None and value > target.max_points + 0.005):
                limit = f"0-{target.max_points:g}" if target.max_points is not None else "0 or more"
                errors.append(
                    f"ID {student['id']}: {target.assessment} {target.lo} = {value:g} is outside the "
                    f"CRC range {limit} (column {target.column_letter})."
                )

        if missing_assessments:
            name = " ".join(str(part) for part in (student["first name"], student["last name"]) if part)
            flagged.append(f"ID {student['id']} {name}: no score for {', '.join(missing_assessments)}")
        rows.append({"student": student, "values": values, "incomplete": bool(missing_assessments)})

    if errors:
        shown = "\n".join(f"- {item}" for item in errors[:15])
        more = f"\n...and {len(errors) - 15} more." if len(errors) > 15 else ""
        raise ProcessingError("The CRC was not written because of these problems:\n" + shown + more)
    return rows, flagged, warnings


def _write_filled_crc(
    crc_template_path: Path,
    output_path: Path,
    layout: CrcLayout,
    rows: list[dict[str, object]],
    grade_key: list[dict[str, object]],
    letter_map: dict[str, str],
    logger,
) -> None:
    """Save a filled copy of the template.

    Through Excel when it is available: the copy is the template file itself with only the
    student cells changed, so drop-down lists, print settings and SharePoint metadata are kept
    and Excel calculates the totals. Otherwise through openpyxl, which rebuilds the file and
    drops those parts (see README, Known limitations).
    """
    writes = _plan_writes(crc_template_path, layout, rows, grade_key, letter_map, logger)
    links = _plan_blank_links(crc_template_path, layout, len(rows), logger)
    if USE_EXCEL:
        try:
            _save_with_excel(crc_template_path, output_path, layout.sheet_name, writes, links)
        except ExcelUnavailable as exc:
            output_path.unlink(missing_ok=True)
            logger(
                f"Excel could not be used ({exc}). Saved with openpyxl instead: the template's "
                "drop-down lists and print settings are not kept, and totals appear once the file "
                "is opened and saved in Excel."
            )
        else:
            logger("Saved through Excel: the template is kept as it is and totals are calculated.")
            return
    _save_with_openpyxl(crc_template_path, output_path, layout.sheet_name, writes, links)


# Set to False (tests do) to always save with openpyxl.
USE_EXCEL = True


class ExcelUnavailable(Exception):
    """Excel or pywin32 is missing, or Excel failed; the caller falls back to openpyxl."""


def _plan_writes(
    crc_template_path: Path,
    layout: CrcLayout,
    rows: list[dict[str, object]],
    grade_key: list[dict[str, object]],
    letter_map: dict[str, str],
    logger,
) -> dict[tuple[int, int], object]:
    """Every cell to change, as {(row, column): value}; None clears the cell.

    The template is only read here. Deciding what to write separately from saving lets the
    same plan be saved through Excel or through openpyxl.
    """
    sheet = load_workbook(crc_template_path, data_only=False)[layout.sheet_name]
    writes: dict[tuple[int, int], object] = {}

    def put(row: int, column: int, value: object) -> None:
        if isinstance(sheet.cell(row, column), MergedCell):
            raise ProcessingError(
                f"Cell {get_column_letter(column)}{row} in '{sheet.title}' is part of a merged range; "
                "unmerge it in the template first."
            )
        writes[(row, column)] = value

    data_columns = [layout.first_name_col, layout.last_name_col, layout.id_col]
    data_columns += [target.column for target in layout.targets]
    data_columns += [column for column in (layout.total_col, layout.letter_col) if column]

    clear_until = layout.last_student_row or _last_used_row(sheet, layout.first_student_row, data_columns)
    clear_until = max(clear_until, layout.first_student_row + len(rows) - 1)
    stale = 0
    for row in range(layout.first_student_row, clear_until + 1):
        for column in data_columns:
            cell = sheet.cell(row, column)
            if isinstance(cell, MergedCell) or cell.value is None:
                continue
            if row >= layout.first_student_row + len(rows):
                stale += 1
            writes[(row, column)] = None
    if stale:
        logger(f"Cleared {stale} leftover cell(s) from earlier students in unused template rows.")

    target_columns = [target.column for target in layout.targets]
    contiguous = target_columns == list(range(target_columns[0], target_columns[-1] + 1))
    max_total = layout.max_total
    if grade_key and max_total is None:
        logger("Warning: CRC maximum points not found; letters assume the total is out of 100.")

    for offset, item in enumerate(rows):
        row = layout.first_student_row + offset
        student = item["student"]
        if layout.number_col:
            put(row, layout.number_col, offset + 1)
        put(row, layout.first_name_col, student["first name"])
        put(row, layout.last_name_col, student["last name"])
        put(row, layout.id_col, student["id"])

        total = 0.0
        for target in layout.targets:
            value = item["values"].get(target.column)
            put(row, target.column, value)
            if value is not None:
                total += value

        if layout.total_col:
            if contiguous:
                formula = f"=SUM({layout.targets[0].column_letter}{row}:{layout.targets[-1].column_letter}{row})"
            else:
                formula = "=SUM(" + ",".join(f"{t.column_letter}{row}" for t in layout.targets) + ")"
            put(row, layout.total_col, formula)

        if layout.letter_col and grade_key and not item["incomplete"]:
            percent = total / max_total * 100 if max_total else total
            letter = _letter_for_score(round(percent, 6), grade_key)
            put(row, layout.letter_col, _display_letter(letter, letter_map) if letter else None)

    return writes


_LINK = re.compile(r"^=\s*(?:'((?:[^']|'')+)'|([A-Za-z0-9_.]+))!\$?([A-Za-z]{1,3})\$?(\d+)\s*$")


def _plan_blank_links(
    crc_template_path: Path, layout: CrcLayout, student_count: int, logger
) -> dict[str, dict[tuple[int, int], str]]:
    """Other sheets' plain links to a student cell, rewritten so an empty cell stays empty.

    In the template the CLO sheet has ='Grade Sheet'!E6 for every student row. Excel shows an
    empty cell through such a link as 0, so unused rows (and a student with no Final Exam
    score) count as zeros in the CLO averages. =IF('Grade Sheet'!E6="","",'Grade Sheet'!E6)
    passes the blank on, and AVERAGE leaves it out.
    """
    last_row = layout.last_student_row or layout.first_student_row + student_count - 1
    workbook = load_workbook(crc_template_path, data_only=False)
    changes: dict[str, dict[tuple[int, int], str]] = {}
    for sheet in workbook.worksheets:
        if sheet.title == layout.sheet_name:
            continue
        for row in sheet.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                match = _LINK.match(cell.value)
                if not match:
                    continue
                target_sheet = (match.group(1) or match.group(2) or "").replace("''", "'")
                if target_sheet.lower() != layout.sheet_name.lower():
                    continue
                if not layout.first_student_row <= int(match.group(4)) <= last_row:
                    continue
                reference = cell.value.strip()[1:].strip()
                changes.setdefault(sheet.title, {})[(cell.row, cell.column)] = (
                    f'=IF({reference}="","",{reference})'
                )
    for title, cells in changes.items():
        logger(f"'{title}': {len(cells)} link(s) to student cells now stay blank for empty cells (not 0).")
    return changes


def _save_with_openpyxl(
    crc_template_path: Path,
    output_path: Path,
    sheet_name: str,
    writes: dict[tuple[int, int], object],
    links: dict[str, dict[tuple[int, int], str]] | None = None,
) -> None:
    keep_vba = crc_template_path.suffix.lower() == ".xlsm"
    workbook = load_workbook(crc_template_path, data_only=False, keep_vba=keep_vba)
    sheet = workbook[sheet_name]
    for (row, column), value in writes.items():
        sheet.cell(row, column).value = value
    for title, cells in (links or {}).items():
        for (row, column), formula in cells.items():
            workbook[title].cell(row, column).value = formula
    workbook.calculation.fullCalcOnLoad = True
    workbook.save(output_path)


def _save_with_excel(
    crc_template_path: Path,
    output_path: Path,
    sheet_name: str,
    writes: dict[tuple[int, int], object],
    links: dict[str, dict[tuple[int, int], str]] | None = None,
) -> None:
    """Copy the template byte for byte, then let a hidden Excel change only the planned cells."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise ExcelUnavailable("the pywin32 library is not installed") from exc

    shutil.copy2(crc_template_path, output_path)
    pythoncom.CoInitialize()  # the CRC Writer runs in a background thread
    excel = workbook = sheet = cell = other = None
    try:
        try:
            excel = win32com.client.DispatchEx("Excel.Application")  # a separate, hidden Excel
        except Exception as exc:
            raise ExcelUnavailable("Microsoft Excel could not be started") from exc
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        excel.EnableEvents = False
        try:
            workbook = excel.Workbooks.Open(str(output_path.resolve()), UpdateLinks=0)
            sheet = workbook.Worksheets(sheet_name)
            for (row, column), value in writes.items():
                cell = sheet.Cells(row, column)
                if value is None:
                    cell.ClearContents()
                elif isinstance(value, str) and value.startswith("="):
                    cell.Formula = value
                elif isinstance(value, str):
                    cell.NumberFormat = "@"  # keep text (e.g. an ID typed as text) as text
                    cell.Value = value
                else:
                    cell.Value = value
            for title, cells in (links or {}).items():
                other = workbook.Worksheets(title)
                for (row, column), formula in cells.items():
                    other.Cells(row, column).Formula = formula
                other = None
            excel.CalculateFull()
            workbook.Save()
        except Exception as exc:
            raise ExcelUnavailable(f"Excel reported an error: {exc}") from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        # Release every Excel object before CoUninitialize, or Windows reports a late release.
        cell = sheet = other = workbook = excel = None
        gc.collect()
        pythoncom.CoUninitialize()


def _check_filled_crc(
    output_path: Path,
    layout: CrcLayout,
    students: list[dict[str, object]],
    targets_by_assessment: dict[str, list[Target]],
    grade_key: list[dict[str, object]],
    letter_map: dict[str, str],
) -> None:
    """Read the saved CRC back and compare every student row with the processed grades.

    It compares with the source (the processed grades file), not with what the writer meant to
    write, so a mistake anywhere in writing (wrong row, wrong column, wrong formula, wrong
    letter, leftover rows) is caught before the file is kept.
    """
    sheet = load_workbook(output_path, data_only=False)[layout.sheet_name]
    # Calculated results exist only when Excel saved the file; openpyxl leaves them empty.
    calculated = load_workbook(output_path, data_only=True)[layout.sheet_name]
    target_columns = sorted(target.column for target in layout.targets)
    max_total = layout.max_total
    problems: list[str] = []

    for offset, student in enumerate(students):
        row = layout.first_student_row + offset
        where = f"row {row} (ID {student['id']})"
        if _id_key(sheet.cell(row, layout.id_col).value) != _id_key(student["id"]):
            problems.append(f"{where}: the ID in the CRC is '{sheet.cell(row, layout.id_col).value}'.")
            continue
        for column, key in ((layout.first_name_col, "first name"), (layout.last_name_col, "last name")):
            if _text(sheet.cell(row, column).value) != _text(student[key]):
                problems.append(f"{where}: the {key} in the CRC is '{_text(sheet.cell(row, column).value)}'.")

        total = 0.0
        incomplete = False
        for assessment, targets in targets_by_assessment.items():
            source = student["scores"].get(assessment)
            cells = [to_number(sheet.cell(row, target.column).value) for target in targets]
            given = [value for value in cells if value is not None]
            if source is None:
                if not given:
                    incomplete = True
                    continue
                if len(given) != len(cells):
                    problems.append(f"{where}: {assessment} is only partly filled.")
                    continue
            elif len(given) != len(cells):
                problems.append(f"{where}: {assessment} is {source:g} in the grades but blank in the CRC.")
                continue
            elif abs(sum(given) - source) > 0.01:
                problems.append(
                    f"{where}: {assessment} is {source:g} in the grades but {sum(given):g} in the CRC."
                )
            total += sum(given)

        if layout.total_col:
            formula = sheet.cell(row, layout.total_col).value
            if _sum_columns(formula, row) != target_columns:
                problems.append(f"{where}: the Total formula '{formula}' does not add up exactly the LO columns.")
            result = calculated.cell(row, layout.total_col).value
            if isinstance(result, (int, float)) and abs(result - total) > 0.01:
                problems.append(f"{where}: Excel calculated the total as {result:g}, expected {total:g}.")

        if layout.letter_col and grade_key:
            expected = ""
            if not incomplete:
                percent = total / max_total * 100 if max_total else total
                letter = _letter_for_score(round(percent, 6), grade_key)
                expected = _display_letter(letter, letter_map) if letter else ""
            actual = _text(sheet.cell(row, layout.letter_col).value)
            if actual != expected:
                problems.append(f"{where}: the letter is '{actual}', expected '{expected}'.")

    if layout.last_student_row:
        data_columns = [layout.first_name_col, layout.last_name_col, layout.id_col, *target_columns]
        data_columns += [column for column in (layout.total_col, layout.letter_col) if column]
        for row in range(layout.first_student_row + len(students), layout.last_student_row + 1):
            if any(has_value(sheet.cell(row, column).value) for column in data_columns):
                problems.append(f"row {row}: should be empty but still has data.")

    if problems:
        shown = "\n".join(f"- {item}" for item in problems[:15])
        more = f"\n...and {len(problems) - 15} more." if len(problems) > 15 else ""
        raise ProcessingError(
            "The filled CRC did not match the processed grades when it was read back, so it was "
            "not kept:\n" + shown + more
        )


def _sum_columns(formula: object, row: int) -> list[int] | None:
    """Columns that '=SUM(E6:I6)' or '=SUM(E6,F6,H6)' adds up on `row`; None for anything else."""
    match = re.fullmatch(r"=\s*SUM\((.*)\)", str(formula or "").strip(), re.IGNORECASE)
    if not match:
        return None
    columns: set[int] = set()
    for part in match.group(1).split(","):
        ref = re.fullmatch(r"\s*\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?\s*", part, re.IGNORECASE)
        if not ref or int(ref.group(2)) != row or (ref.group(4) and int(ref.group(4)) != row):
            return None
        first = column_index_from_string(ref.group(1).upper())
        last = column_index_from_string((ref.group(3) or ref.group(1)).upper())
        columns.update(range(first, last + 1))
    return sorted(columns)


def _text(value: object) -> str:
    return str(value).strip() if value is not None else ""


def _last_used_row(sheet, first_row: int, columns: list[int]) -> int:
    last = first_row - 1
    for row in range(first_row, sheet.max_row + 1):
        if any(sheet.cell(row, column).value is not None for column in columns):
            last = row
    return last


# --------------------------------------------------------------------------- grading key


def _read_grade_key_from_syllabus(path: Path | None) -> list[dict[str, object]]:
    if path is None:
        return []
    if path.suffix.lower() != ".docx":
        raise ProcessingError("The syllabus grading key source must be a .docx file.")

    document = Document(path)
    grade_key = []
    for table in document.tables:
        rows = [[clean_text(cell.text) for cell in row.cells] for row in table.rows]
        if not rows:
            continue
        header = " | ".join(rows[0]).lower()
        if "grade" not in header or "percentage" not in header:
            continue
        for row in rows[1:]:
            if len(row) < 2:
                continue
            parsed = _parse_grade_key_row(row[0], row[1])
            if parsed:
                grade_key.append(parsed)

    return grade_key


def _parse_grade_key_row(grade_text: str, percentage_text: str) -> dict[str, object] | None:
    letter = _extract_grade_letter(grade_text)
    if not letter:
        return None

    percentage = clean_text(percentage_text)
    lower = percentage.lower()
    numbers = [float(item) for item in re.findall(r"\d+(?:\.\d+)?", lower)]
    if "incomplete" in lower or not numbers:
        return None

    if "less than" in lower or "below" in lower or lower.lstrip().startswith("<"):
        return {"letter": letter, "lower": None, "upper": numbers[0], "description": percentage}
    if len(numbers) >= 2 and "above" not in lower:
        return {"letter": letter, "lower": min(numbers[0], numbers[1]), "upper": None, "description": percentage}
    return {"letter": letter, "lower": numbers[0], "upper": None, "description": percentage}


def _extract_grade_letter(value: str) -> str | None:
    text = clean_text(value)
    trailing = re.search(rf"(?:^|[\s\-–—:(]){GRADE_TOKEN_GROUP}\s*\)?\s*$", text)
    if trailing:
        return trailing.group(1)
    anywhere = re.search(r"(?<![A-Za-z])([A-F][+-]?)(?![A-Za-z0-9])", text)
    return anywhere.group(1) if anywhere else None


GRADE_TOKEN_GROUP = f"({GRADE_TOKEN})"


def _letter_for_score(score: float, grade_key: list[dict[str, object]]) -> str:
    """Bands are treated as lower bounds, so a score between '85 - 89' and '90 - 100'
    (for example 89.5) still gets the lower band instead of no letter."""
    with_lower = [band for band in grade_key if band["lower"] is not None and score >= band["lower"]]
    if with_lower:
        return str(max(with_lower, key=lambda band: band["lower"])["letter"])
    for band in grade_key:
        if band["lower"] is None and band["upper"] is not None and score < band["upper"]:
            return str(band["letter"])
    return ""


def _display_letter(letter: object, letter_map: dict[str, str]) -> str:
    return letter_map.get(str(letter), str(letter))


# --------------------------------------------------------------------------- small utilities


def _manual_header(target: Target) -> str:
    return f"{target.assessment} {target.lo} Manual Score"


def _extract_los(value: object) -> list[str]:
    text = str(value or "")
    los = {f"LO{match.group(1)}" for match in LO_PATTERN.finditer(text)}
    return sorted(los, key=lambda item: int(re.search(r"\d+", item).group(0)))


def _first_lo(value: object) -> str | None:
    los = _extract_los(value)
    return los[0] if los else None


def _id_key(value: object) -> str:
    """Compare IDs as text so 1102864, 1102864.0 and '1102864 ' all match."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".")[0]
    return text


def _normalize(value: object) -> str:
    return normalize_text(value).replace(" #", "#") if value is not None else ""
