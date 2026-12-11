from __future__ import annotations

import shutil
from pathlib import Path

from processor import ProcessingError, safe_name


def list_folders_depth_first(root: Path) -> list[Path]:
    if not root.exists() or not root.is_dir():
        raise ProcessingError("Please choose a valid folder structure root.")

    return list(_walk_folders(root))


def list_leaf_folders(root: Path) -> list[Path]:
    """Folders with no sub-folders, in the same order as list_folders_depth_first.

    These are the folders where files go: for a course file that is e.g.
    'a. Course Syllabus/Current', never 'a. Course Syllabus' or 'Course file' themselves.
    A root without sub-folders is returned on its own.
    """
    return [
        folder
        for folder in list_folders_depth_first(root)
        if not any(child.is_dir() for child in folder.iterdir())
    ]


# Files Windows or Office leave behind; they do not make a folder complete.
IGNORED_FILES = {"desktop.ini", "thumbs.db", ".ds_store"}


def real_files(folder: Path) -> list[Path]:
    """The files in a folder that count: not hidden system files or Office lock files (~$...)."""
    return [
        path
        for path in folder.iterdir()
        if path.is_file()
        and path.name.lower() not in IGNORED_FILES
        and not path.name.startswith("~$")
        and not path.name.startswith(".")
    ]


def check_course_file(root: Path, log=None) -> dict[str, object]:
    """Which folders where files go are still empty.

    Returns {"root", "folders": [(folder, file count)], "empty": [folder]}, in folder order.
    """
    logger = log or (lambda message: None)
    root = Path(root)
    folders = []
    for folder in list_leaf_folders(root):
        count = len(real_files(folder))
        folders.append((folder, count))
        relative = folder.relative_to(root) if folder != root else Path(root.name)
        logger(f"{'EMPTY  ' if count == 0 else 'ok     '} {relative}" + (f"  ({count} file(s))" if count else ""))
    empty = [folder for folder, count in folders if count == 0]
    logger(f"{len(folders) - len(empty)} of {len(folders)} folder(s) have files; {len(empty)} empty.")
    return {"root": root, "folders": folders, "empty": empty}


def copy_files_to_folder(files: tuple[str, ...], folder: Path) -> list[Path]:
    copied = []
    for file_name in files:
        source = Path(file_name)
        if not source.exists() or not source.is_file():
            continue
        target = _available_target(folder / source.name, source.parent.name)
        shutil.copy2(source, target)
        copied.append(target)
    return copied


def _available_target(path: Path, source_folder_name: str = "") -> Path:
    if not path.exists():
        return path

    prefix = safe_name(source_folder_name)
    if prefix:
        prefixed = path.with_name(f"{prefix} - {path.name}")
        if not prefixed.exists():
            return prefixed

    for index in range(2, 1000):
        candidate = path.with_name(f"{path.stem}_{index}{path.suffix}")
        if not candidate.exists():
            return candidate
    raise ProcessingError(f"Could not create a unique filename for {path.name}.")


def _walk_folders(folder: Path) -> list[Path]:
    folders = [folder]
    children = sorted((path for path in folder.iterdir() if path.is_dir()), key=_folder_name)
    for child in children:
        folders.extend(_walk_folders(child))
    return folders


def _folder_name(path: Path) -> str:
    return path.name.lower()
