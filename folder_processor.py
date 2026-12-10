from __future__ import annotations

import re
import zipfile
from collections.abc import Callable
from pathlib import Path, PurePosixPath

from processor import ProcessingError

WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{number}" for number in range(1, 10)),
    *(f"LPT{number}" for number in range(1, 10)),
}


class CourseFolderExistsError(ProcessingError):
    """The course folder is already in the output folder; it is never reused or overwritten."""


def course_folder_name(course: str, semester: str = "", academic_year: str = "") -> str:
    """Folder name for a course, e.g. ("MTH100", "Fall", "2026-27") -> "MTH100 Fall 2026-27".

    Spaces are tidied, and characters Windows does not allow in folder names (including
    slashes, so "2025/26" becomes "2025-26") are replaced with "-".
    """
    words = [" ".join(str(part or "").split()) for part in (course, semester, academic_year)]
    if not words[0]:
        raise ProcessingError("Please type the course name (for example MTH100).")
    joined = " ".join(word for word in words if word).replace("/", "-").replace("\\", "-")
    name = re.sub(r'[<>:"|?*\x00-\x1f]', "-", joined).rstrip(" .")
    if not name.strip(" -.") or name.split(".")[0].upper() in WINDOWS_RESERVED_NAMES:
        raise ProcessingError(f'"{name}" cannot be used as a folder name. Please type another course name.')
    return name


# The standard course file (as in Course_file_folder_structure.zip), used when no ZIP is given.
DEFAULT_STRUCTURE = (
    "Course file",
    "Course file/a. Course Syllabus",
    "Course file/a. Course Syllabus/Current",
    "Course file/a. Course Syllabus/Previous",
    "Course file/b. All Instructional Materials",
    "Course file/c. Assessments",
    "Course file/c. Assessments/Exam 1",
    "Course file/c. Assessments/Exam 2",
    "Course file/c. Assessments/Final Exam",
    "Course file/d. Instructor worked answers and marking",
    "Course file/d. Instructor worked answers and marking/Exam 1",
    "Course file/d. Instructor worked answers and marking/Exam 2",
    "Course file/d. Instructor worked answers and marking/Final",
    "Course file/e. Graded Work",
    "Course file/e. Graded Work/Exam 1",
    "Course file/e. Graded Work/Exam 1/Average",
    "Course file/e. Graded Work/Exam 1/High",
    "Course file/e. Graded Work/Exam 1/Low",
    "Course file/e. Graded Work/Exam 2",
    "Course file/e. Graded Work/Exam 2/Average",
    "Course file/e. Graded Work/Exam 2/High",
    "Course file/e. Graded Work/Exam 2/Low",
    "Course file/e. Graded Work/Final",
    "Course file/e. Graded Work/Final/Average",
    "Course file/e. Graded Work/Final/High",
    "Course file/e. Graded Work/Final/Low",
    "Course file/f. Student attendence data",
    "Course file/g. Comprehensive Review",
    "Course file/h. Quantitative analysis",
    "Course file/i. SET",
    "Course file/j. Proposals for improvement",
    "Course file/k. Summary of actions for improvement",
)


def create_folder_structure_from_zip(
    zip_path: Path | None,
    output_dir: Path,
    log: Callable[[str], None] | None = None,
    course_folder: str | None = None,
) -> dict[str, object]:
    """Recreate the folders inside a ZIP (no files), or the standard course file without one.

    With ``course_folder`` (e.g. "MTH100") the folders go in ``output_dir/MTH100/``; that folder
    must not exist yet (CourseFolderExistsError). Without it they go in
    ``output_dir/<zip name>_folder_structure/`` as before.
    """
    logger = log or (lambda message: None)
    output_dir = Path(output_dir)
    if zip_path is None:
        if course_folder is None:
            raise ProcessingError("Type the course name to create the standard folders.")
        folder_paths = [PurePosixPath(name) for name in DEFAULT_STRUCTURE]
        logger("No ZIP chosen: creating the standard course file folders.")
    else:
        zip_path = Path(zip_path)
        folder_paths = _folders_in_zip(zip_path)
    return _create_folders(folder_paths, output_dir, logger, course_folder, zip_path)


def _folders_in_zip(zip_path: Path) -> list[PurePosixPath]:
    if zip_path.suffix.lower() != ".zip":
        raise ProcessingError("Please choose a .zip file.")
    if not zip_path.exists():
        raise ProcessingError("The selected ZIP file does not exist.")

    try:
        with zipfile.ZipFile(zip_path) as archive:
            folder_paths = _collect_folder_paths(archive)
    except zipfile.BadZipFile as exc:
        raise ProcessingError("The selected file is not a valid ZIP archive.") from exc

    if not folder_paths:
        raise ProcessingError("No folders were found inside the ZIP archive.")
    return folder_paths


def _create_folders(folder_paths, output_dir: Path, logger, course_folder: str | None, zip_path: Path | None):
    if course_folder is not None:
        structure_root = output_dir / course_folder_name(course_folder)
        if structure_root.exists():
            raise CourseFolderExistsError(
                f'A folder named "{structure_root.name}" already exists in {output_dir}. '
                "It was left as it is; add the semester and academic year to the name, "
                "or choose another output folder."
            )
        output_dir.mkdir(parents=True, exist_ok=True)
        structure_root.mkdir()
        logger(f"Created course folder: {structure_root}")
    else:
        structure_root = output_dir / f"{zip_path.stem}_folder_structure"
        structure_root.mkdir(parents=True, exist_ok=True)

    created_count = 0
    for folder_path in folder_paths:
        target = structure_root / Path(*folder_path.parts)
        target.mkdir(parents=True, exist_ok=True)
        created_count += 1
        logger(f"Created folder: {target}")

    return {
        "folders": created_count,
        "output_path": str(structure_root),
    }


def _collect_folder_paths(archive: zipfile.ZipFile) -> list[PurePosixPath]:
    folders: set[PurePosixPath] = set()

    for info in archive.infolist():
        raw_name = info.filename.replace("\\", "/")
        path = PurePosixPath(raw_name)
        parts = tuple(
            _safe_folder_name(part)
            for part in path.parts
            if part not in {"", ".", "/"} and not re.fullmatch(r"[A-Za-z]:", part)
        )
        if not parts or any(part in {"", ".."} for part in parts):
            continue

        clean_path = PurePosixPath(*parts)
        if info.is_dir():
            folders.add(clean_path)
            continue

        for parent in clean_path.parents:
            if str(parent) != ".":
                folders.add(parent)

    return sorted(folders, key=lambda item: (len(item.parts), str(item).lower()))


def _safe_folder_name(name: str) -> str:
    """Make a ZIP entry name valid as a Windows folder name."""
    cleaned = re.sub(r'[<>:"|?*\x00-\x1f]', "-", name)
    return cleaned.rstrip(" .") if cleaned not in {".."} else cleaned
