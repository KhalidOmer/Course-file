from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from syllabus_processor import process_syllabus_file


def _mapping_rows(path):
    sheet = load_workbook(path)["Mapping"]
    headers = [cell.value for cell in sheet[1]]
    return {row[0]: dict(zip(headers, row)) for row in sheet.iter_rows(min_row=2, values_only=True)}


def _syllabus(path: Path, rows):
    document = Document()
    table = document.add_table(rows=1, cols=5)
    for cell, text in zip(
        table.rows[0].cells,
        ("Course Outcome", "PLO", "Assessment Tool(s)*", "Description", "Weight of the Assessment"),
    ):
        cell.text = text
    for row in rows:
        for cell, text in zip(table.add_row().cells, row):
            cell.text = text
    document.save(path)
    return path


def test_final_exam_split_over_two_clo_rows_is_added_up(samples):
    rows = _mapping_rows(samples["mapping"])
    assert rows["Final Exam"]["Weight"] == 30  # 15% (CLO3) + 15% (CLO4)
    assert rows["Final Exam"]["LO Weights"] == "LO3: 15, LO4: 15"
    assert rows["Final Exam"]["Learning Outcomes"] == "LO3, LO4"
    assert rows["Exam 1"]["Weight"] == 25 and rows["Homework"]["Weight"] == 20
    assert all(row["Confidence"] == "Detected" for row in rows.values())


def test_rows_that_repeat_the_full_weight_are_not_double_counted(tmp_path):
    syllabus = _syllabus(
        tmp_path / "s.docx",
        [
            ("CLO1", "PLO1", "Exam 1", "", "25%"),
            ("CLO2", "PLO1", "Exam 2", "", "25%"),
            ("CLO3", "PLO1", "Final Exam", "", "30%"),
            ("CLO4", "PLO1", "Final Exam", "", "30%"),
            ("CLO5", "PLO1", "Homework", "", "20%"),
        ],
    )
    rows = _mapping_rows(process_syllabus_file(syllabus, tmp_path / "out")["output_path"])
    assert rows["Final Exam"]["Weight"] == 30
    assert not rows["Final Exam"]["LO Weights"]


def test_weights_not_adding_to_100_are_flagged(tmp_path):
    syllabus = _syllabus(
        tmp_path / "s.docx",
        [("CLO1", "PLO1", "Exam 1", "", "25%"), ("CLO2", "PLO1", "Exam 2", "", "25%")],
    )
    rows = _mapping_rows(process_syllabus_file(syllabus, tmp_path / "out")["output_path"])
    assert rows["Exam 1"]["Confidence"].startswith("Needs review")


def test_mapping_output_is_not_overwritten(samples):
    again = process_syllabus_file(samples["syllabus"], samples["mapping"].parent)
    assert Path(again["output_path"]) != samples["mapping"]
