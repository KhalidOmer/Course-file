"""Create a synthetic LMS grade export shaped like the real MTH100 export (no real students)."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook

HEADERS = [
    "Last Name",
    "First Name",
    "Username",
    "Student ID",
    "Final Exam [Total Pts: 30 Score] |900001",
    "Exam 2 [Total Pts: 25 Score] |900002",
    "Exam 1 [Total Pts: 25 Score] |900003",
    "Homework 1 [Total Pts: 20 Score] |900004",
    "Homework 2 [Total Pts: 10 Score] |900005",
    "Homework 3 [Total Pts: 12 Score] |900006",
]

# Scores are stored as text, as the real LMS export does. Blank = not submitted / not taken.
STUDENTS = [
    ["Hassan", "Lina", "1001", "1001", "27", "20", "22.5", "18", "9", "12"],
    ["Saleh", "Omar", "1002", "1002", "15", "12", "10", "10", None, "6"],
    ["Khan", "Sara", "1003", "1003", None, "18", "19", "20", "10", "12"],
]


def build_sample_grades(output: Path, students: list[list[object]] | None = None) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Grades"
    sheet.append(HEADERS)
    for row in students or STUDENTS:
        sheet.append(row)
    workbook.save(output)
    return output


def main() -> None:
    print(build_sample_grades(Path("sample_grades_detailed.xlsx")).resolve())


if __name__ == "__main__":
    main()
