"""Create a synthetic syllabus shaped like the MTH100 syllabus (no real course data)."""
from __future__ import annotations

from pathlib import Path

from docx import Document

ASSESSMENT_ROWS = [
    ("CLO1: Perform sample operations", "PLO1: Sample program outcome", "Exam-1", "Chapter R.", "25%"),
    ("CLO2: Solve sample equations", "PLO1: Sample program outcome", "Exam-2", "Chapters 1, 5.", "25%"),
    ("CLO3: Graph sample functions", "PLO1: Sample program outcome", "Final Exam", "Chapters 2, 4.", "15%"),
    ("CLO4: Solve sample systems", "PLO1: Sample program outcome", "Final Exam", "Chapter 12.", "15%"),
    ("CLO5: Practise independently", "PLO1: Sample program outcome", "Homework", "All chapters.", "20%"),
]

GRADING_KEY = [
    ("Satisfactory -S", "60 and above"),
    ("Unsatisfactory -US", "Less than 60"),
    ("Incomplete - I", "Incomplete"),
]


def build_sample_syllabus(output: Path) -> Path:
    document = Document()
    document.add_heading("SAMPLE100 Synthetic Syllabus", level=1)
    document.add_paragraph("Synthetic test document. Course learning outcomes are CLO1 to CLO5.")

    table = document.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    for cell, text in zip(
        table.rows[0].cells,
        (
            "Course Outcome",
            "Relevant Program Learning Outcome",
            "Assessment Tool(s)*",
            "Description",
            "Weight of the Assessment",
        ),
    ):
        cell.text = text
    for row in ASSESSMENT_ROWS:
        for cell, text in zip(table.add_row().cells, row):
            cell.text = text

    document.add_paragraph("Grading key")
    key = document.add_table(rows=1, cols=2)
    key.style = "Table Grid"
    key.rows[0].cells[0].text = "Grade"
    key.rows[0].cells[1].text = "Percentage"
    for grade, percentage in GRADING_KEY:
        cells = key.add_row().cells
        cells[0].text = grade
        cells[1].text = percentage

    document.save(output)
    return output


def main() -> None:
    print(build_sample_syllabus(Path("sample_syllabus.docx")).resolve())


if __name__ == "__main__":
    main()
