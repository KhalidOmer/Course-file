from __future__ import annotations

import shutil
from pathlib import Path

from processor import ProcessingError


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

    prefix = _safe_name(source_folder_name)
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


def _safe_name(value: str) -> str:
    cleaned = "".join(char if char not in '<>:"/\\|?*' else "-" for char in value.strip())
    return " ".join(cleaned.split())
