from pathlib import Path
from zipfile import ZipFile

from folder_content_processor import list_leaf_folders
from folder_processor import create_folder_structure_from_zip


def test_only_folders_where_files_go_are_asked(tmp_path):
    archive = tmp_path / "Course_file.zip"
    with ZipFile(archive, "w") as zf:
        for folder in ("a. Course Syllabus/Current", "a. Course Syllabus/Previous",
                       "b. All Instructional Materials", "c. Assessments/Exam 1", "c. Assessments/Final Exam",
                       "e. Graded Work/Exam 1/High", "e. Graded Work/Exam 1/Low", "g. Comprehensive Review"):
            zf.writestr(f"Course file/{folder}/", "")
    root = Path(create_folder_structure_from_zip(archive, tmp_path / "out", None, "MTH100")["output_path"])
    asked = [str(p.relative_to(root / "Course file")).replace("\\", "/") for p in list_leaf_folders(root)]
    assert asked == [
        "a. Course Syllabus/Current", "a. Course Syllabus/Previous", "b. All Instructional Materials",
        "c. Assessments/Exam 1", "c. Assessments/Final Exam",
        "e. Graded Work/Exam 1/High", "e. Graded Work/Exam 1/Low", "g. Comprehensive Review",
    ]


def test_folder_without_subfolders_is_asked_itself(tmp_path):
    assert list_leaf_folders(tmp_path) == [tmp_path]


def test_check_course_file_ignores_system_and_lock_files(tmp_path):
    from folder_content_processor import check_course_file

    for name in ("full", "junk", "empty"):
        (tmp_path / name).mkdir()
    (tmp_path / "full" / "Exam 1.pdf").write_text("x")
    for junk in ("desktop.ini", "Thumbs.db", "~$Exam.docx", ".hidden"):
        (tmp_path / "junk" / junk).write_text("x")
    result = check_course_file(tmp_path)
    assert [folder.name for folder in result["empty"]] == ["empty", "junk"]
    assert [(folder.name, count) for folder, count in result["folders"]] == [("empty", 0), ("full", 1), ("junk", 0)]
