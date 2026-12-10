"""End-to-end run on a real class: MTH100 Winter, with names, IDs and staff anonymised.

The files in tests/fixtures/mth100_winter are the real syllabus, LMS grade export and CRC
template (rebuilt with tests/make_mth100_fixtures.py). The expected numbers below were worked out
by hand from the grade export, not by the app:

- Exam 1, Exam 2 and the Final are out of 25, 25 and 30, the same as their syllabus weights,
  so they are copied as they are.
- Homework = 20 x the average of the four homework percentages (out of 21, 17, 12 and 12),
  rounded to 2 decimals. Student02: (21/21 + 17/17 + 11.25/12 + 0/12) / 4 x 20 = 14.69.
- The Final is split by hand in the manual-scores file; this test uses LO3 = half of it,
  LO4 = the rest.
- Total out of 100. S from 60, otherwise US, written as U (the template counts U).
- Student01, 03 and 12 have no Final: LO3/LO4 and the letter stay blank (flagged).
"""
from pathlib import Path

import pytest
from openpyxl import load_workbook

import crc_writer
from crc_writer import write_crc_file
from grades_processor import process_grades_file
from processor import ProcessingError
from syllabus_processor import process_syllabus_file

FIXTURES = Path(__file__).resolve().parent / "fixtures" / "mth100_winter"

# ID: (Exam 1, Exam 2, Final or None, Homework, Total, Letter)
EXPECTED = {
    "900001": (6.5, 0, None, 0, 6.5, None),
    "900002": (4.5, 17, 7.5, 14.69, 43.69, "U"),
    "900003": (12, 5, None, 0, 17, None),
    "900004": (6, 21, 27, 14.47, 68.47, "S"),
    "900005": (14.5, 21, 24.5, 20, 80, "S"),
    "900006": (6, 5, 0, 0, 11, "U"),
    "900007": (14, 15.5, 24, 16.01, 69.51, "S"),
    "900008": (17.5, 17, 28, 19.64, 82.14, "S"),
    "900009": (18, 13, 15.5, 19.29, 65.79, "S"),
    "900010": (4.5, 6, 23, 15, 48.5, "U"),
    "900011": (0, 0, 20, 17.25, 37.25, "U"),
    "900012": (16, 10.5, None, 18.5, 45, None),
    "900013": (12, 12, 25, 19.71, 68.71, "S"),
}
FIRST_ROW, LAST_ROW = 6, 38  # the template's student block


def _split_final(manual: Path) -> None:
    workbook = load_workbook(manual)
    sheet = workbook["Manual Scores"]
    headers = [cell.value for cell in sheet[1]]
    source = headers.index("Final Exam Source Grade") + 1
    lo3 = headers.index("Final Exam LO3 Manual Score") + 1
    lo4 = headers.index("Final Exam LO4 Manual Score") + 1
    for row in range(2, sheet.max_row + 1):
        final = sheet.cell(row, source).value
        if final is not None:
            sheet.cell(row, lo3).value = round(final / 2, 2)
            sheet.cell(row, lo4).value = round(final - round(final / 2, 2), 2)
    workbook.save(manual)


@pytest.mark.filterwarnings("ignore:Data Validation extension")
@pytest.mark.parametrize("through_excel", [False, True], ids=["openpyxl", "excel"])
def test_mth100_winter_end_to_end(tmp_path, monkeypatch, through_excel):
    if through_excel:
        pytest.importorskip("win32com.client")
        monkeypatch.setattr(crc_writer, "USE_EXCEL", True)
    syllabus = FIXTURES / "MTH100(R) Syllabus.docx"
    template = FIXTURES / "CRC_MTH100(R)_Winter (1).xlsx"

    mapping = Path(process_syllabus_file(syllabus, tmp_path)["output_path"])
    processed = Path(process_grades_file(FIXTURES / "grades detailed.xlsx", tmp_path, mapping)["output_path"])
    first = write_crc_file(processed, mapping, template, tmp_path, None, syllabus)
    assert first["manual_required"] is True
    manual = Path(first["output_path"])
    _split_final(manual)

    logs: list[str] = []
    result = write_crc_file(processed, mapping, template, tmp_path, manual, syllabus, logs.append, {"US": "U"})
    if through_excel and not any(line.startswith("Saved through Excel") for line in logs):
        pytest.skip("Microsoft Excel is not available on this computer.")
    assert any(line.startswith("Check passed: read back 13 student row(s)") for line in logs)
    assert len(result["flagged"]) == 3

    sheet = load_workbook(result["output_path"])["Grade Sheet"]
    calculated = load_workbook(result["output_path"], data_only=True)["Grade Sheet"]
    for offset, (student_id, (exam1, exam2, final, homework, total, letter)) in enumerate(EXPECTED.items()):
        row = FIRST_ROW + offset
        number = offset + 1
        values = [sheet.cell(row, column).value for column in range(1, 12)]  # A..K
        assert str(values[3]) == student_id, f"row {row}"
        assert values[1:3] == [f"Student{number:02d}", f"Family{number:02d}"]
        lo3 = None if final is None else round(final / 2, 2)
        lo4 = None if final is None else round(final - lo3, 2)
        for got, want in zip(values[4:9], (exam1, exam2, lo3, lo4, homework)):
            assert got == (None if want is None else pytest.approx(want, abs=0.005)), f"row {row}: {values}"
        assert values[9] == f"=SUM(E{row}:I{row})"
        assert values[10] == letter, f"row {row}: {values}"
        if through_excel:  # Excel has calculated the total already
            assert calculated.cell(row, 10).value == pytest.approx(total, abs=0.005)

    for row in range(FIRST_ROW + len(EXPECTED), LAST_ROW + 1):
        assert all(sheet.cell(row, column).value in (None, "") for column in range(2, 12)), f"row {row}"

    # CLO sheet: empty student cells stay blank, so the LO averages use only real scores
    clo = load_workbook(result["output_path"])["CLO sheet"]
    assert clo["E6"].value == "=IF('Grade Sheet'!E6=\"\",\"\",'Grade Sheet'!E6)"
    assert clo["I38"].value == "=IF('Grade Sheet'!I38=\"\",\"\",'Grade Sheet'!I38)"
    assert clo["E39"].value == "=AVERAGE(E6:E38)"  # the template's own formulas are left alone
    if through_excel:
        clo_values = load_workbook(result["output_path"], data_only=True)["CLO sheet"]
        exam1 = [scores[0] for scores in EXPECTED.values()]
        finals = [scores[2] / 2 for scores in EXPECTED.values() if scores[2] is not None]
        assert clo_values["E39"].value == pytest.approx(sum(exam1) / len(exam1), abs=0.01)
        assert clo_values["G39"].value == pytest.approx(sum(finals) / len(finals), abs=0.01)
        assert clo_values["E30"].value in (None, "")


def _first_run(tmp_path):
    syllabus = FIXTURES / "MTH100(R) Syllabus.docx"
    template = FIXTURES / "CRC_MTH100(R)_Winter (1).xlsx"
    mapping = Path(process_syllabus_file(syllabus, tmp_path)["output_path"])
    processed = Path(process_grades_file(FIXTURES / "grades detailed.xlsx", tmp_path, mapping)["output_path"])
    first = write_crc_file(processed, mapping, template, tmp_path, None, syllabus)
    return (processed, mapping, template, tmp_path), syllabus, Path(first["output_path"])


def _fill_questions(manual: Path, los=("LO3", "LO3", "LO4")) -> None:
    """Final Exam marks per question: Q1 + Q2 make LO3 (half the Final), Q3 is LO4."""
    workbook = load_workbook(manual)
    sheet = workbook["Final Exam questions"]
    for column, lo in zip((4, 5, 6), los):
        sheet.cell(2, column).value = lo
    finals = {str(k): v[2] for k, v in EXPECTED.items()}
    for row in range(3, sheet.max_row + 1):
        final = finals[str(sheet.cell(row, 1).value)]
        if final is None:
            continue
        lo3 = round(final / 2, 2)
        sheet.cell(row, 4).value = 2 if lo3 >= 2 else 0
        sheet.cell(row, 5).value = round(lo3 - sheet.cell(row, 4).value, 2)
        sheet.cell(row, 6).value = round(final - lo3, 2)
    workbook.save(manual)


@pytest.mark.filterwarnings("ignore:Data Validation extension")
def test_final_exam_split_by_lo_from_question_marks(tmp_path):
    args, syllabus, manual = _first_run(tmp_path)
    workbook = load_workbook(manual)
    assert "Final Exam questions" in workbook.sheetnames
    assert workbook["Final Exam questions"]["C2"].value == "(LO3, LO4)"
    _fill_questions(manual)

    logs: list[str] = []
    result = write_crc_file(*args, manual, syllabus, logs.append, {"US": "U"})
    assert any(line.startswith("Check passed: read back 13 student row(s)") for line in logs)
    sheet = load_workbook(result["output_path"])["Grade Sheet"]
    for offset, (exam1, exam2, final, homework, total, letter) in enumerate(EXPECTED.values()):
        row = FIRST_ROW + offset
        lo3 = None if final is None else round(final / 2, 2)
        lo4 = None if final is None else round(final - lo3, 2)
        assert sheet.cell(row, 7).value == (None if lo3 is None else pytest.approx(lo3, abs=0.005))
        assert sheet.cell(row, 8).value == (None if lo4 is None else pytest.approx(lo4, abs=0.005))
        assert sheet.cell(row, 11).value == letter


@pytest.mark.filterwarnings("ignore:Data Validation extension")
def test_question_marks_need_a_known_lo(tmp_path):
    args, syllabus, manual = _first_run(tmp_path)
    _fill_questions(manual, los=("LO3", "LO9", None))
    with pytest.raises(ProcessingError) as error:
        write_crc_file(*args, manual, syllabus, None, {"US": "U"})
    message = str(error.value)
    assert "Q2 has LO 'LO9'; use one of LO3, LO4" in message
    assert "Q3 has marks but no LO in row 2" in message
