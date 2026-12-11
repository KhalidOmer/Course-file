"""Put the user's files into the course-file folders by their names.

Each file goes to the folder where files go (no sub-folders) that fits it best: the folder
whose path names the most of what the file name says (Exam 1, answer key, graded work...) and
the fewest other things. So "Exam 1.pdf" goes to "c. Assessments/Exam 1", "Exam 1 answer
key.pdf" to "d. Instructor worked answers and marking/Exam 1", and neither to the Graded Work
High / Average / Low folders. A file is copied once, to one folder: one that fits no folder,
or several equally well (a graded-work scan could be High, Average or Low), is left out and
listed, for the user to place.
"""
from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

from assessment_names import normalize_text
from folder_content_processor import copy_files_to_folder, list_leaf_folders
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
        "file": (r"comprehensive", r"\bcrc\b", r"\breview\b"),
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
        "file": (r"\bmapping\b",),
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
        "name": "Answer key",
        "folder": (r"answer", r"marking", r"worked"),
        "file": (r"answer", r"\bkey\b", r"solution", r"marking"),
    },
    {
        "name": "Previous",
        "folder": (r"previous",),
        "file": (r"previous", r"\bprev\b", r"\bold\b"),
    },
    {
        "name": "Attendance",
        "folder": (r"attend",),
        "file": (r"attend",),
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

    folders = list_leaf_folders(root)
    source_files = sorted(
        (path for path in source_dir.rglob("*") if path.is_file() and not _is_inside(path, root)),
        key=lambda path: str(path).lower(),
    )
    if not source_files:
        raise ProcessingError("No source files were found to place automatically.")

    folder_topics = {folder: _topics(_folder_text(folder, root), "folder") for folder in folders}
    copied_count = 0
    filled: set[Path] = set()
    not_placed: list[str] = []
    for file in source_files:
        targets = best_folders(_topics(file.name, "file"), folder_topics)
        if len(targets) != 1:
            if targets:
                choices = ", ".join(str(folder.relative_to(root)) for folder in targets[:4])
                not_placed.append(f"{file.name} (fits several folders: {choices}; place it yourself)")
            else:
                not_placed.append(f"{file.name} (no folder fits its name)")
            continue
        folder = targets[0]
        for target in copy_files_to_folder((str(file),), folder):
            copied_count += 1
            filled.add(folder)
            logger(f"{file.name} -> {folder.relative_to(root)}")
    for item in not_placed:
        logger(f"Not placed: {item}")

    return {
        "source_files": len(source_files),
        "matched_folders": len(filled),
        "copied_files": copied_count,
        "not_placed": len(not_placed),
    }


def best_folders(file_topics: set[str], folder_topics: dict[Path, set[str]]) -> list[Path]:
    """The folders that share the most topics with the file and have the fewest other topics.

    Usually one folder; several only when they fit equally well.
    """
    if not file_topics:
        return []
    scored = []
    for folder, topics in folder_topics.items():
        shared = len(file_topics & topics)
        if shared:
            scored.append(((shared, -len(topics - file_topics)), folder))
    if not scored:
        return []
    best = max(score for score, _folder in scored)
    return [folder for score, folder in scored if score == best]


def _topics(text: str, side: str) -> set[str]:
    return {rule["name"] for rule in RULES if _matches(text, rule[side])}


def _folder_text(folder: Path, root: Path) -> str:
    return " ".join(folder.relative_to(root).parts if folder != root else (folder.name,))


def _matches(value: str, patterns: tuple[str, ...]) -> bool:
    normalized = normalize_text(value)
    return any(re.search(pattern, normalized, re.IGNORECASE) for pattern in patterns)


def _is_inside(path: Path, possible_parent: Path) -> bool:
    try:
        path.resolve().relative_to(possible_parent.resolve())
    except ValueError:
        return False
    return True
