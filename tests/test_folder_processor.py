from zipfile import ZipFile

from folder_processor import create_folder_structure_from_zip


def test_folders_created_without_file_contents(tmp_path):
    archive = tmp_path / "course.zip"
    with ZipFile(archive, "w") as zf:
        zf.writestr("Course file/a. Syllabus/", "")
        zf.writestr("Course file/b. Exams/Exam 1/ignored.txt", "not copied")
    result = create_folder_structure_from_zip(archive, tmp_path / "out")
    root = tmp_path / "out" / "course_folder_structure"
    assert (root / "Course file" / "b. Exams" / "Exam 1").is_dir()
    assert not any(path.is_file() for path in root.rglob("*"))
    assert result["output_path"] == str(root)


def test_absolute_and_parent_paths_stay_inside_output(tmp_path):
    archive = tmp_path / "bad.zip"
    with ZipFile(archive, "w") as zf:
        zf.writestr("/etc/evil/", "")
        zf.writestr("C:/Windows/evil/", "")
        zf.writestr("../escape/", "")
        zf.writestr("ok/", "")
    create_folder_structure_from_zip(archive, tmp_path / "out")
    root = tmp_path / "out" / "bad_folder_structure"
    assert (root / "etc" / "evil").is_dir()
    assert (root / "Windows" / "evil").is_dir()
    assert not (tmp_path / "escape").exists()
    assert (root / "ok").is_dir()


def test_windows_invalid_characters_are_replaced(tmp_path):
    archive = tmp_path / "names.zip"
    with ZipFile(archive, "w") as zf:
        zf.writestr("Exam: 1?/", "")
        zf.writestr("Notes. /", "")
    create_folder_structure_from_zip(archive, tmp_path / "out")
    root = tmp_path / "out" / "names_folder_structure"
    assert (root / "Exam- 1-").is_dir()
    assert (root / "Notes").is_dir()


# --- Course folder: <output>\<course name>\Course file\... -----------------------------------

import pytest

from folder_processor import CourseFolderExistsError, course_folder_name
from processor import ProcessingError


def _course_zip(tmp_path):
    archive = tmp_path / "Course_file.zip"
    with ZipFile(archive, "w") as zf:
        zf.writestr("Course file/a. Course Syllabus/Current/", "")
        zf.writestr("Course file/e. Graded Work/Exam 1/High/paper.pdf", "not copied")
    return archive


def test_course_folder_holds_the_zip_structure(tmp_path):
    out = tmp_path / "out"
    result = create_folder_structure_from_zip(_course_zip(tmp_path), out, None, "MTH100")
    root = out / "MTH100"
    assert result["output_path"] == str(root)
    assert (root / "Course file" / "a. Course Syllabus" / "Current").is_dir()
    assert (root / "Course file" / "e. Graded Work" / "Exam 1" / "High").is_dir()
    assert [p.name for p in root.iterdir()] == ["Course file"]
    assert not any(path.is_file() for path in root.rglob("*"))
    assert not (out / "Course_file_folder_structure").exists()


def test_existing_course_folder_is_never_reused(tmp_path):
    out = tmp_path / "out"
    (out / "MTH100").mkdir(parents=True)
    keep = out / "MTH100" / "notes.txt"
    keep.write_text("mine")
    with pytest.raises(CourseFolderExistsError, match="already exists"):
        create_folder_structure_from_zip(_course_zip(tmp_path), out, None, "MTH100")
    assert keep.read_text() == "mine" and [p.name for p in (out / "MTH100").iterdir()] == ["notes.txt"]

    name = course_folder_name("MTH100", "Fall", "2026-27")
    result = create_folder_structure_from_zip(_course_zip(tmp_path), out, None, name)
    assert result["output_path"] == str(out / "MTH100 Fall 2026-27")
    assert (out / "MTH100 Fall 2026-27" / "Course file" / "a. Course Syllabus").is_dir()


def test_bad_zip_leaves_no_empty_course_folder(tmp_path):
    bad = tmp_path / "broken.zip"
    bad.write_bytes(b"not a zip")
    with pytest.raises(ProcessingError, match="not a valid ZIP"):
        create_folder_structure_from_zip(bad, tmp_path / "out", None, "MTH100")
    assert not (tmp_path / "out" / "MTH100").exists()


@pytest.mark.parametrize(
    "parts, expected",
    [
        (("MTH100",), "MTH100"),
        ((" MTH100(R) ", "Fall", "2025/26"), "MTH100(R) Fall 2025-26"),
        (("MTB 101", " Spring ", "2025-26"), "MTB 101 Spring 2025-26"),
        (("MTH100: Calculus?",), "MTH100- Calculus-"),
    ],
)
def test_course_folder_names(parts, expected):
    assert course_folder_name(*parts) == expected


@pytest.mark.parametrize("course", ["", "   ", "CON", "..", "///"])
def test_unusable_course_names_are_refused(course):
    with pytest.raises(ProcessingError):
        course_folder_name(course)
