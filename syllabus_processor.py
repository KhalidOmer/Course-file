from __future__ import annotations

import re
from collections.abc import Callable
from copy import copy
from pathlib import Path

from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from assessment_names import display_assessment
from processor import ProcessingError, available_output_path


LO_PATTERN = re.compile(r"\b(?:lo|clo)\s*[-:]?\s*(\d+)\b", re.IGNORECASE)


def process_syllabus_file(
    syllabus_path: Path,
    output_dir: Path,
    log: Callable[[str], None] | None = None,
) -> dict[str, object]:
    logger = log or (lambda message: None)

    if syllabus_path.suffix.lower() != ".docx":
        raise ProcessingError("Please choose a .docx syllabus file.")
    if not syllabus_path.exists():
        raise ProcessingError("The selected syllabus file does not exist.")

    output_dir.mkdir(parents=True, exist_ok=True)

    document = Document(syllabus_path)
    blocks = _extract_text_blocks(document)
    if not blocks:
        raise ProcessingError("No readable text was found in the syllabus.")

    mappings = _detect_mappings(blocks, document)
    output_path = available_output_path(output_dir / f"{syllabus_path.stem}_mapping.xlsx")
    _write_mapping_workbook(output_path, mappings, blocks)

    detected = sum(1 for item in mappings if item["learning_outcomes"])
    logger(f"Read {len(blocks)} text block(s) from {syllabus_path.name}.")
    for item in mappings:
        los = ", ".join(item["learning_outcomes"]) or "Needs review"
        weight = item.get("weight")
        weight_text = f", weight {weight:g}" if isinstance(weight, (int, float)) else ""
        logger(f"{item['assessment']} -> {los}{weight_text}")
        if str(item["confidence"]).startswith("Needs review"):
            logger(f"  {item['assessment']}: {item['confidence']}")
    logger(f"Created syllabus mapping file: {output_path}")

    return {
        "assessments": len(mappings),
        "detected": detected,
        "output_path": str(output_path),
    }


def _extract_text_blocks(document: Document) -> list[str]:
    blocks: list[str] = []

    for paragraph in document.paragraphs:
        text = _clean_text(paragraph.text)
        if text:
            blocks.append(text)

    for table in document.tables:
        for row in table.rows:
            cells = [_clean_text(cell.text) for cell in row.cells]
            text = " | ".join(cell for cell in cells if cell)
            if text:
                blocks.append(text)

    return blocks


def _detect_mappings(blocks: list[str], document: Document) -> list[dict[str, object]]:
    table_mappings = _detect_assessment_weight_tables(document)
    if table_mappings:
        return table_mappings

    mappings_by_assessment: dict[str, dict[str, object]] = {}

    for block in blocks:
        parts = [part.strip() for part in block.split("|")]
        if len(parts) >= 5 and _find_los(parts[0]):
            assessment = _clean_assessment_name(parts[2])
            if not assessment:
                continue
            entry = mappings_by_assessment.setdefault(
                assessment,
                {"assessment": assessment, "rows": [], "evidence": []},
            )
            entry["rows"].append((_unique_los(_find_los(parts[0])), _extract_weight(parts[4])))
            if len(entry["evidence"]) < 3:
                entry["evidence"].append(block)

    if mappings_by_assessment:
        return _finalize_weighted_entries(list(mappings_by_assessment.values()))

    candidates = _assessment_candidates(blocks)
    mappings = []
    for assessment, variants in candidates.items():
        pattern = re.compile(
            r"(?<![A-Za-z0-9])(?:"
            + "|".join(re.escape(variant) for variant in sorted(variants, key=len, reverse=True))
            + r")(?![0-9])",
            re.IGNORECASE,
        )
        related_blocks = [block for block in blocks if pattern.search(block) and _find_los(block)]

        learning_outcomes = sorted(
            {lo for block in related_blocks for lo in _find_los(block)},
            key=_lo_sort_key,
        )

        evidence = related_blocks[:3]
        mappings.append(
            {
                "assessment": assessment,
                "learning_outcomes": learning_outcomes,
                "weight": None,
                "confidence": "Detected" if learning_outcomes else "Needs review",
                "evidence": evidence,
            }
        )

    return mappings


def _detect_assessment_weight_tables(document: Document) -> list[dict[str, object]]:
    mappings = []
    for table in document.tables:
        rows = [[_clean_text(cell.text) for cell in row.cells] for row in table.rows]
        if not rows:
            continue
        header = [_clean_text(value).lower() for value in rows[0]]
        if not any("assessment" in value and "tool" in value for value in header):
            continue
        if not any("weight" in value for value in header):
            continue

        assessment_col = next(
            index for index, value in enumerate(header) if "assessment" in value and "tool" in value
        )
        weight_col = next(index for index, value in enumerate(header) if "weight" in value)

        grouped: dict[str, dict[str, object]] = {}
        for row in rows[1:]:
            if len(row) <= max(assessment_col, weight_col):
                continue
            assessment = _clean_assessment_name(row[assessment_col])
            if not assessment:
                continue

            entry = grouped.setdefault(
                assessment, {"assessment": assessment, "rows": [], "evidence": []}
            )
            if len(entry["evidence"]) < 3:
                entry["evidence"].append(" | ".join(row))

            joined = " | ".join(row)
            if "aligned clo" in joined.lower():
                row_los = _find_los_from_aligned_text(joined)
            else:
                row_los = _find_los(joined)
            entry["rows"].append((_unique_los(row_los), _extract_weight(row[weight_col])))

        mappings.extend(_finalize_weighted_entries(list(grouped.values())))

    return sorted(mappings, key=lambda item: str(item["assessment"]).lower())


def _unique_los(los: list[str]) -> list[str]:
    return sorted(set(los), key=_lo_sort_key)


def _finalize_weighted_entries(entries: list[dict[str, object]]) -> list[dict[str, object]]:
    """Turn per-row (LOs, weight) pairs into one mapping row per assessment.

    A syllabus can list one assessment on several CLO rows (MTH100: Final Exam 15% for CLO3
    and 15% for CLO4). Those row weights are added up, and the total over all assessments
    is checked against 100. If adding gives 100 the split is kept as 'LO Weights'. If instead
    taking each assessment's first row gives 100, the rows repeated the full weight. Anything
    else is marked 'Needs review'; the app never invents a weight.
    """
    summed: dict[str, float | None] = {}
    first: dict[str, float | None] = {}
    for entry in entries:
        weights = [weight for _, weight in entry["rows"] if weight is not None]
        summed[entry["assessment"]] = sum(weights) if weights else None
        first[entry["assessment"]] = weights[0] if weights else None

    all_known = all(value is not None for value in summed.values())
    mode = "summed"
    note = None
    if all_known:
        total_summed = sum(summed.values())
        total_first = sum(first.values())
        if abs(total_summed - 100) < 0.01:
            mode = "summed"
        elif abs(total_first - 100) < 0.01:
            mode = "first"
        else:
            note = f"Needs review: assessment weights add up to {total_summed:g}, not 100"

    mappings = []
    for entry in entries:
        los = _unique_los([lo for row_los, _ in entry["rows"] for lo in row_los])
        weight = summed[entry["assessment"]] if mode == "summed" else first[entry["assessment"]]
        lo_weights = ""
        if (
            mode == "summed"
            and len(entry["rows"]) > 1
            and all(len(row_los) == 1 and row_weight is not None for row_los, row_weight in entry["rows"])
        ):
            lo_weights = ", ".join(f"{row_los[0]}: {row_weight:g}" for row_los, row_weight in entry["rows"])
        if not los:
            confidence = "Needs review: no LO found"
        elif weight is None:
            confidence = "Needs review: no weight found"
        elif note:
            confidence = note
        else:
            confidence = "Detected"
        mappings.append(
            {
                "assessment": entry["assessment"],
                "learning_outcomes": los,
                "weight": weight,
                "lo_weights": lo_weights,
                "confidence": confidence,
                "evidence": entry["evidence"],
            }
        )
    return sorted(mappings, key=lambda item: str(item["assessment"]).lower())


def _assessment_candidates(blocks: list[str]) -> dict[str, set[str]]:
    """Assessment names found in the text, each with the raw spellings that were seen."""
    candidates: dict[str, set[str]] = {}
    patterns = (
        r"\bquiz\s*[-_ ]?\d*\b",
        r"\bmidterm\s*[-_ ]?\d*\b",
        r"\bexam\s*[-_ ]?\d+\b",
        r"\bfinal\s*exam\b",
        r"\bhome\s*work\b",
        r"\bhomework\b",
        r"\bproject\b",
        r"\bassignment\s*[-_ ]?\d*\b",
        r"\blab\s*[-_ ]?\d*\b",
    )
    for block in blocks:
        for pattern in patterns:
            for match in re.finditer(pattern, block, re.IGNORECASE):
                name = _clean_assessment_name(match.group(0))
                if name:
                    candidates.setdefault(name, set()).add(match.group(0).strip())
    return dict(sorted(candidates.items()))


def _write_mapping_workbook(
    output_path: Path,
    mappings: list[dict[str, object]],
    blocks: list[str],
) -> None:
    workbook = Workbook()
    mapping_sheet = workbook.active
    mapping_sheet.title = "Mapping"
    mapping_sheet.append(
        ["Assessment", "Learning Outcomes", "Weight", "LO Weights", "Max Points", "Confidence", "Evidence"]
    )

    for item in mappings:
        mapping_sheet.append(
            [
                item["assessment"],
                ", ".join(item["learning_outcomes"]),
                item.get("weight"),
                item.get("lo_weights", ""),
                None,
                item["confidence"],
                "\n".join(item["evidence"]),
            ]
        )

    source_sheet = workbook.create_sheet("Syllabus Text")
    source_sheet.append(["Text Block"])
    for block in blocks:
        source_sheet.append([block])

    _format_sheet(mapping_sheet)
    _format_sheet(source_sheet)
    mapping_sheet.column_dimensions["A"].width = 18
    mapping_sheet.column_dimensions["B"].width = 28
    mapping_sheet.column_dimensions["C"].width = 10
    mapping_sheet.column_dimensions["D"].width = 20
    mapping_sheet.column_dimensions["E"].width = 12
    mapping_sheet.column_dimensions["F"].width = 30
    mapping_sheet.column_dimensions["G"].width = 80
    source_sheet.column_dimensions["A"].width = 120

    workbook.save(output_path)


def _format_sheet(sheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill

    for row in sheet.iter_rows():
        for cell in row:
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            alignment.vertical = "top"
            cell.alignment = alignment

    for column in range(1, sheet.max_column + 1):
        letter = get_column_letter(column)
        if sheet.column_dimensions[letter].width:
            continue
        values = [sheet.cell(row, column).value for row in range(1, sheet.max_row + 1)]
        sheet.column_dimensions[letter].width = min(
            max(len(str(value or "")) for value in values) + 3,
            50,
        )

    sheet.freeze_panes = "A2"


def _find_los(text: str) -> list[str]:
    return [f"LO{match.group(1)}" for match in LO_PATTERN.finditer(text)]


def _find_los_from_aligned_text(text: str) -> list[str]:
    los = _find_los(text)
    if los:
        return los
    if "aligned clo" not in text.lower():
        return []
    tail = re.split(r"aligned\s+clo", text, flags=re.IGNORECASE, maxsplit=1)[-1]
    return [f"LO{match.group(1)}" for match in re.finditer(r"\b(\d+)\b", tail)]


def _lo_sort_key(value: str) -> tuple[int, str]:
    match = re.search(r"\d+", value)
    return (int(match.group(0)) if match else 999, value)


def _clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def _extract_weight(value: object) -> float | None:
    match = re.search(r"(\d+(?:\.\d+)?)", str(value or ""))
    return float(match.group(1)) if match else None


def _clean_assessment_name(value: object) -> str:
    text = _clean_text(str(value or ""))
    text = re.sub(r"\b(final exam)\s+\1\b", r"\1", text, flags=re.IGNORECASE)
    if not text:
        return ""
    return display_assessment(text)
