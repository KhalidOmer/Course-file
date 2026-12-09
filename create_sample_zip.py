from __future__ import annotations

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


def main() -> None:
    output = Path("sample_course_structure.zip")
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        archive.writestr("Course file/a. Syllabus/", "")
        archive.writestr("Course file/b. Exams/Exam 1/", "")
        archive.writestr("Course file/b. Exams/Exam 1/ignored-file.txt", "not copied")
        archive.writestr("Course file/b. Exams/Exam 2/ignored-file.txt", "not copied")
        archive.writestr("Course file/g. Comprehensive review/", "")

    print(output.resolve())


if __name__ == "__main__":
    main()
