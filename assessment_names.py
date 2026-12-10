"""Shared assessment-name matching used by syllabus mapping, grade processing and the CRC writer.

Every module must agree on what "the same assessment" means, otherwise a column that
Grade Processing produces (for example "Quiz 1") cannot be found by the CRC Writer.
"""
from __future__ import annotations

import re

_KINDS = {
    "exam": "Exam",
    "test": "Exam",
    "quiz": "Quiz",
    "midterm": "Midterm",
    "assignment": "Assignment",
    "project": "Project",
    "lab": "Lab",
}

_KIND_PATTERN = re.compile(r"\b(exam|test|quiz|midterm|assignment|project|lab)\s*(\d+)?(?!\d)")
_HOMEWORK_PATTERN = re.compile(r"\b(?:homework|home work|hw\s*\d*)\b")
LO_PATTERN = re.compile(r"\b(?:lo|clo)\s*[-:]?\s*(\d+)\b", re.IGNORECASE)  # "LO 3", "CLO-3", "lo:3"
_FINAL_PATTERN = re.compile(r"\bfinal\b(?!\s*(?:grade|total|mark|score|result|letter))")


def normalize_text(value: object) -> str:
    """Lower-case, treat '-' and '_' as spaces, collapse whitespace."""
    if value is None:
        return ""
    text = str(value).replace("_", " ").replace("-", " ").replace("–", " ")
    return re.sub(r"\s+", " ", text).strip().lower()


def strip_lms_decorations(value: object) -> str:
    """Remove LMS export decorations such as '[Total Pts: 25 Score]' and '|651691'."""
    text = str(value or "")
    text = re.sub(r"\[[^\]]*\]", " ", text)
    text = re.sub(r"\|\s*\d+\s*$", " ", text)
    return text


def canonical_assessment(value: object) -> str | None:
    """Return a canonical assessment name ('Exam 1', 'Final Exam', 'Homework', 'Quiz 3', ...).

    Returns None when the text does not look like a known assessment kind.
    """
    text = normalize_text(strip_lms_decorations(value)).replace("mid term", "midterm")
    if not text:
        return None
    if _HOMEWORK_PATTERN.search(text):
        return "Homework"
    if _FINAL_PATTERN.search(text):
        return "Final Exam"
    match = _KIND_PATTERN.search(text)
    if match:
        kind = _KINDS[match.group(1)]
        number = match.group(2)
        return f"{kind} {number}" if number else kind
    return None


def display_assessment(value: object) -> str:
    """Canonical name when known, otherwise the cleaned, title-cased original text."""
    canonical = canonical_assessment(value)
    if canonical:
        return canonical
    words = []
    for word in normalize_text(value).split():
        if word in {"and", "of", "the"}:
            words.append(word)
        elif word.upper() == "HW":
            words.append("HW")
        else:
            words.append(word.capitalize())
    return " ".join(words)


def header_matches_assessment(header: object, assessment: str) -> bool:
    """True when a grade-export column header belongs to the given assessment.

    Category totals such as 'Homework Total' are excluded so they are not averaged
    together with the individual homework columns.
    """
    cleaned = normalize_text(strip_lms_decorations(header))
    if not cleaned or re.search(r"\b(total|average|weighted|running)\b", cleaned):
        return False
    wanted = canonical_assessment(assessment)
    if wanted:
        return canonical_assessment(header) == wanted
    name = normalize_text(assessment)
    return bool(name) and re.search(rf"(?<![a-z0-9]){re.escape(name)}(?![0-9])", cleaned) is not None
