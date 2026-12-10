from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

from folder_content_processor import copy_files_to_folder, list_folders_depth_first
from processor import ProcessingError


RULES = (
    {
        "name": "Syllabus",
        "folder": (r"\bsyllabus\b", r"course outline"),
        "file": (r"\bsyllabus\b", r"course outline"),
    },
    {
        "name": "Comprehensive Review",
        "folder": (r"comprehensive", r"\breview\b"),
        "file": (r"comprehensive", r"\bcrc\b", r"_filled", r"\breview\b"),
    },
    {
        "name": "Grades",
        "folder": (r"\bgrade\b", r"\bgrades\b"),
        "file": (r"\bgrade\b", r"\bgrades\b", r"processed"),
    },
    {
        "name": "Graded Work",
        "folder": (r"graded\s*work", r"marked\s*work"),
        "file": (r"graded\s*work", r"marked\s*work", r"student\s*work"),
    },
    {
        "name": "Mapping",
        "folder": (r"\bmapping\b", r"\blo\b", r"\bclo\b"),
        "file": (r"\bmapping\b", r"syllabus_mapping"),
    },
    {
        "name": "Exam 1",
        "folder": (r"exam\s*[-_ ]?\s*1", r"test\s*[-_ ]?\s*1"),
        "file": (r"exam\s*[-_ ]?\s*1", r"test\s*[-_ ]?\s*1"),
    },
    {
        "name": "Exam 2",
        "folder": (r"exam\s*[-_ ]?\s*2", r"test\s*[-_ ]?\s*2"),
        "file": (r"exam\s*[-_ ]?\s*2", r"test\s*[-_ ]?\s*2"),
    },
    {
        "name": "Final Exam",
        "folder": (r"final",),
        "file": (r"final",),
    },
    {
        "name": "Homework",
        "folder": (r"home\s*work", r"\bhw\b", r"assignment"),
        "file": (r"home\s*work", r"\bhw\b", r"assignment"),
    },
)


def auto_fill_folder_content(
    root: Path,
    source_dir: Path,
    log: Callable[[str], None] | None = None,
) -> dict[str, int]:
    logger = log or (lambda message: None)

    if not root.exists() or not root.is_dir():
        raise ProcessingError("Please choose a valid folder structure root.")
    if not source_dir.exists() or not source_dir.is_dir():
        raise ProcessingError("Please choose a valid source folder containing files.")

    folders = list_folders_depth_first(root)
    source_files = [
        path
        for path in source_dir.rglob("*")
        if path.is_file() and not _is_inside(path, root)
    ]
    if not source_files:
        raise ProcessingError("No source files were found to place automatically.")

    files_by_rule = {
        rule["name"]: [file for file in source_files if _matches(file.name, rule["file"])]
        for rule in RULES
    }

    copied_count = 0
    matched_folder_count = 0
    for folder in folders:
        folder_text = " ".join(folder.relative_to(root).parts if folder != root else (folder.name,))
        matched_rules = [rule for rule in RULES if _matches(folder_text, rule["folder"])]
        if not matched_rules:
            continue

        matched_folder_count += 1
        # A folder can match several rules (e.g. "e. Graded Work/Exam 1"); a file matching
        # more than one of them is still copied once.
        rule_for_file: dict[Path, str] = {}
        for rule in matched_rules:
            files = files_by_rule[rule["name"]]
            if not files:
                logger(f"No source files found for rule {rule['name']} -> {folder}")
            for file in files:
                rule_for_file.setdefault(file, rule["name"])
        for file, rule_name in rule_for_file.items():
            for target in copy_files_to_folder((str(file),), folder):
                copied_count += 1
                logger(f"{rule_name}: copied {target.name} -> {folder}")

    return {
        "source_files": len(source_files),
        "matched_folders": matched_folder_count,
        "copied_files": copied_count,
    }


def _matches(value: str, patterns: tuple[str, ...]) -> bool:
    normalized = _normalize(value)
    return any(re.search(pattern, normalized, re.IGNORECASE) for pattern in patterns)


def _normalize(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "").replace("_", " ").replace("-", " ")).strip().lower()


def _is_inside(path: Path, possible_parent: Path) -> bool:
    try:
        path.resolve().relative_to(possible_parent.resolve())
    except ValueError:
        return False
    return True
