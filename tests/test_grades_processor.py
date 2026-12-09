from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from grades_processor import _load_grades_workbook, process_grades_file
from processor import ProcessingError


def _rows(path):
    sheet = load_workbook(path)["Processed Grades"]
    headers = [cell.value for cell in sheet[1]]
    return {row[0]: dict(zip(headers, row)) for row in sheet.iter_rows(min_row=2, values_only=True)}


def _workbook(path: Path, headers, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    return path


def _mapping(path: Path, rows, headers=("Assessment", "Learning Outcomes", "Weight")):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Mapping"
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    return path


def test_sample_values_match_hand_calculation(samples):
    rows = _rows(samples["processed"])
    lina, omar, sara = rows["1001"], rows["1002"], rows["1003"]

    # Exams: header max equals the syllabus weight, so the score is unchanged.
    assert lina["Exam 1"] == 22.5 and lina["Exam 2"] == 20 and lina["Final Exam"] == 27
    # Homework, equal weight: (18/20 + 9/10 + 12/12) / 3 = 0.93333 -> x 20 = 18.67
    assert lina["Homework"] == 18.67
    # Omar skipped Homework 2: left out, so (10/20 + 6/12) / 2 = 0.5 -> x 20 = 10
    assert omar["Homework"] == 10
    # Sara has no final: blank, not zero.
    assert sara["Final Exam"] in (None, "")
    assert sara["Homework"] == 20


def test_scales_sheet_documents_each_assessment(samples):
    sheet = load_workbook(samples["processed"])["Scales"]
    scales = {row[0]: row for row in sheet.iter_rows(min_row=2, values_only=True)}
    assert scales["Homework"][1] == 20
    assert scales["Final Exam"][1] == 30
    assert scales["Final Exam"][3] == 1  # Sara's blank final
    assert scales["Homework"][3] == 1  # Omar's blank homework


def test_maximum_is_never_guessed_from_top_score(tmp_path):
    grades = _workbook(
        tmp_path / "g.xlsx",
        ["ID", "First Name", "Last Name", "Exam 1"],
        [[1, "A", "Top", 22], [2, "B", "Mid", 11]],
    )
    mapping = _mapping(tmp_path / "m.xlsx", [("Exam 1", "LO1", 25)])
    with pytest.raises(ProcessingError, match="Exam 1.*no maximum"):
        process_grades_file(grades, tmp_path / "out", mapping)


def test_mapping_max_points_is_used_when_header_has_none(tmp_path):
    grades = _workbook(
        tmp_path / "g.xlsx",
        ["ID", "First Name", "Last Name", "Exam 1"],
        [[1, "A", "Top", 22], [2, "B", "Mid", 11]],
    )
    mapping = _mapping(
        tmp_path / "m.xlsx",
        [("Exam 1", "LO1", 25, 25)],
        headers=("Assessment", "Learning Outcomes", "Weight", "Max Points"),
    )
    rows = _rows(process_grades_file(grades, tmp_path / "out", mapping)["output_path"])
    assert rows[1]["Exam 1"] == 22  # not inflated to 25
    assert rows[2]["Exam 1"] == 11


def test_without_mapping_no_weight_is_invented(tmp_path):
    grades = _workbook(
        tmp_path / "g.xlsx",
        ["ID", "First Name", "Last Name", "HW 1 /10", "HW 2 /20", "Exam 1"],
        [[1, "A", "B", 8, 18, 17]],
    )
    rows = _rows(process_grades_file(grades, tmp_path / "out", None)["output_path"])
    # (8/10 + 18/20) / 2 = 0.85, scaled to the combined maximum 30 -> 25.5
    assert rows[1]["Homework"] == 25.5
    assert rows[1]["Exam 1"] == 17  # single column, no weight: raw copy


def test_quiz_1_does_not_absorb_quiz_10(tmp_path):
    grades = _workbook(
        tmp_path / "g.xlsx",
        ["ID", "First Name", "Last Name", "Quiz 1 /10", "Quiz 10 /10", "Quiz 11 /10"],
        [[1, "A", "B", 10, 0, 0]],
    )
    mapping = _mapping(tmp_path / "m.xlsx", [("Quiz 1", "LO1", 5)])
    rows = _rows(process_grades_file(grades, tmp_path / "out", mapping)["output_path"])
    assert rows[1]["Quiz 1"] == 5  # 10/10 x 5, Quiz 10 and 11 ignored


def test_category_total_columns_are_not_averaged_in(tmp_path):
    grades = _workbook(
        tmp_path / "g.xlsx",
        ["ID", "First Name", "Last Name", "Homework 1 /10", "Homework Total /10"],
        [[1, "A", "B", 10, 0]],
    )
    mapping = _mapping(tmp_path / "m.xlsx", [("Homework", "LO1", 20)])
    rows = _rows(process_grades_file(grades, tmp_path / "out", mapping)["output_path"])
    assert rows[1]["Homework"] == 20


@pytest.mark.parametrize(
    "encoding",
    ["utf-8", "utf-16", "utf-8-sig", "cp1252"],
)
def test_lms_text_export_decoding(tmp_path, encoding):
    text = "ID\tFirst Name\tLast Name\tExam 1\n1\tAli\tSaïd\t20\n"
    data = text.encode(encoding)
    if encoding == "utf-8" and len(data) % 2:
        text += "\n"
        data = text.encode(encoding)
    assert encoding != "utf-8" or len(data) % 2 == 0  # the case that used to decode as garbage
    path = tmp_path / "export.xls"
    path.write_bytes(data)
    sheet = _load_grades_workbook(path).active
    assert sheet["A1"].value == "ID"
    assert sheet["C2"].value == "Saïd"


def test_binary_xls_gets_clear_message(tmp_path):
    path = tmp_path / "old.xls"
    path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 100)
    with pytest.raises(ProcessingError, match="save it as .xlsx"):
        process_grades_file(path, tmp_path / "out", None)


def test_existing_output_is_not_overwritten(samples):
    again = process_grades_file(samples["grades"], samples["processed"].parent, samples["mapping"])
    assert Path(again["output_path"]) != samples["processed"]
    assert samples["processed"].exists()
