import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import crc_writer
from crc_writer import (
    _letter_for_score,
    _parse_grade_key_row,
    read_crc_layout,
    template_counted_letters,
    write_crc_file,
)
from processor import ProcessingError

# Hand split of each final exam (CRC columns G = LO3, H = LO4, max 15 each).
FINAL_SPLIT = {"1001": (14, 13), "1002": (9, 6)}  # 14+13 = 27, 9+6 = 15; Sara (1003) has no final


def _fill_manual(path: Path, split=FINAL_SPLIT, id_as_text=False):
    workbook = load_workbook(path)
    sheet = workbook["Manual Scores"]
    headers = [cell.value for cell in sheet[1]]
    lo3 = headers.index("Final Exam LO3 Manual Score") + 1
    lo4 = headers.index("Final Exam LO4 Manual Score") + 1
    for row in range(2, sheet.max_row + 1):
        student_id = str(sheet.cell(row, 1).value)
        if id_as_text:
            sheet.cell(row, 1).value = f" {student_id} "
        if student_id in split:
            sheet.cell(row, lo3).value, sheet.cell(row, lo4).value = split[student_id]
    workbook.save(path)
    return path


def _run(samples, manual=None, letter_map=None, crc=None):
    return write_crc_file(
        samples["processed"],
        samples["mapping"],
        crc or samples["crc"],
        samples["dir"] / "crc_out",
        manual,
        samples["syllabus"],
        None,
        letter_map,
    )


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def test_layout_is_read_from_the_template(samples):
    layout = read_crc_layout(samples["crc"])
    assert layout.sheet_name == "Grade Sheet"
    assert [(t.column_letter, t.assessment, t.lo, t.max_points) for t in layout.targets] == [
        ("E", "Exam 1", "LO1", 25),
        ("F", "Exam 2", "LO2", 25),
        ("G", "Final Exam", "LO3", 15),
        ("H", "Final Exam", "LO4", 15),
        ("I", "Homework", "LO5", 20),
    ]
    assert (layout.total_col, layout.letter_col) == (10, 11)
    assert (layout.first_student_row, layout.last_student_row, layout.capacity) == (6, 15, 10)


def test_template_counted_letters(samples):
    assert template_counted_letters(samples["crc"]) == ["S", "U", "W", "WA", "I"]


def test_full_flow_matches_hand_calculation(samples):
    before = _sha(samples["crc"])
    first = _run(samples)
    assert first["manual_required"] is True
    manual = Path(first["output_path"])
    guide = load_workbook(manual)["Instructions"]
    assert any(row[0] == "Final Exam LO3 Manual Score" and row[2] == 15 for row in guide.iter_rows(values_only=True))

    _fill_manual(manual)
    result = _run(samples, manual, letter_map={"US": "U"})
    assert result["manual_required"] is False
    assert _sha(samples["crc"]) == before  # template untouched

    sheet = load_workbook(result["output_path"])["Grade Sheet"]
    rows = {sheet.cell(r, 4).value: r for r in range(6, 9)}
    lina, omar, sara = rows["1001"], rows["1002"], rows["1003"]

    # Lina: 22.5 + 20 + 14 + 13 + 18.67 = 88.17 -> S
    assert [sheet.cell(lina, c).value for c in range(5, 10)] == [22.5, 20, 14, 13, 18.67]
    assert sheet.cell(lina, 10).value == f"=SUM(E{lina}:I{lina})"
    assert sheet.cell(lina, 11).value == "S"
    # Omar: 10 + 12 + 9 + 6 + 10 = 47 -> below 60 -> "US" written as "U" per the letter choice
    assert [sheet.cell(omar, c).value for c in range(5, 10)] == [10, 12, 9, 6, 10]
    assert sheet.cell(omar, 11).value == "U"
    # Sara: no final -> LO3/LO4 blank, letter blank, flagged
    assert sheet.cell(sara, 7).value is None and sheet.cell(sara, 8).value is None
    assert sheet.cell(sara, 11).value is None
    assert len(result["flagged"]) == 1 and "1003" in result["flagged"][0]
    # Footer untouched
    assert sheet["A16"].value == "Average" and sheet["E16"].value == "=AVERAGE(E6:E15)"


def test_stale_rows_and_letters_are_cleared(samples, tmp_path):
    crc = samples["crc"]
    workbook = load_workbook(crc)
    sheet = workbook["Grade Sheet"]
    for row in range(6, 16):
        sheet.cell(row, 2).value, sheet.cell(row, 4).value = "Old", 9000 + row
        sheet.cell(row, 5).value, sheet.cell(row, 11).value = 5, "S"
    stale = tmp_path / "reused_template.xlsx"
    workbook.save(stale)

    manual = Path(_run(samples, crc=stale)["output_path"])
    _fill_manual(manual)
    sheet = load_workbook(_run(samples, manual, crc=stale)["output_path"])["Grade Sheet"]
    for row in range(9, 16):  # rows after the 3 real students
        assert all(sheet.cell(row, c).value is None for c in (2, 4, 5, 11))
    assert sheet["A15"].value == 10  # template numbering kept


def test_no_grading_key_clears_letters(samples):
    manual = Path(_run(samples)["output_path"])
    _fill_manual(manual)
    result = write_crc_file(
        samples["processed"], samples["mapping"], samples["crc"], samples["dir"] / "crc_out", manual, None
    )
    sheet = load_workbook(result["output_path"])["Grade Sheet"]
    assert all(sheet.cell(r, 11).value is None for r in range(6, 16))


def test_manual_split_must_add_up(samples):
    manual = Path(_run(samples)["output_path"])
    _fill_manual(manual, {"1001": (14, 12), "1002": (9, 6)})  # 26, but the final is 27
    with pytest.raises(ProcessingError, match="add up to 26"):
        _run(samples, manual)


def test_manual_score_above_crc_maximum_is_rejected(samples):
    manual = Path(_run(samples)["output_path"])
    _fill_manual(manual, {"1001": (16, 11), "1002": (9, 6)})  # 16 > 15
    with pytest.raises(ProcessingError, match="outside the CRC range 0-15"):
        _run(samples, manual)


def test_ids_typed_as_text_still_match(samples):
    manual = Path(_run(samples)["output_path"])
    _fill_manual(manual, id_as_text=True)
    assert _run(samples, manual)["manual_required"] is False


def test_too_many_students_for_template_is_refused(samples, tmp_path):
    small = crc_writer_template(tmp_path, capacity=2)
    with pytest.raises(ProcessingError, match="room for 2 students"):
        _run(samples, crc=small)
    assert not (samples["dir"] / "crc_out").exists() or not any((samples["dir"] / "crc_out").glob("*_filled*"))


def crc_writer_template(tmp_path, capacity):
    from create_sample_crc import build_sample_crc

    return build_sample_crc(tmp_path / f"crc_{capacity}.xlsx", capacity=capacity)


def test_other_assessment_names_work_end_to_end(tmp_path):
    processed = tmp_path / "p.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ID", "First Name", "Last Name", "Quiz 1", "Midterm"])
    sheet.append([1, "A", "B", 8, 30])
    workbook.save(processed)

    mapping = tmp_path / "m.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Mapping"
    sheet.append(["Assessment", "Learning Outcomes", "Weight"])
    sheet.append(["Quiz 1", "LO1", 10])
    sheet.append(["Midterm Exam", "LO2", 40])
    workbook.save(mapping)

    crc = tmp_path / "crc.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Grade Sheet"
    sheet["C3"], sheet["D3"], sheet["E3"] = "Quiz-1", "Mid-term", "Total"
    sheet["C4"], sheet["D4"] = "CLO 1", "CLO 2"
    sheet["A5"], sheet["B5"], sheet["F5"] = "First Name", "Last Name", "Student ID"
    sheet["C5"], sheet["D5"] = 10, 40
    workbook.save(crc)

    result = write_crc_file(processed, mapping, crc, tmp_path / "out")
    out = load_workbook(result["output_path"]).active
    assert (out["C6"].value, out["D6"].value, out["E6"].value) == (8, 30, "=SUM(C6:D6)")


@pytest.mark.parametrize(
    "grade, percentage, letter",
    [
        ("A", "90 and above", "A"),
        ("B+", "85 - 89", "B+"),
        ("A-", "88 - 89", "A-"),
        ("Very Good - B+", "85 - 89", "B+"),
        ("Satisfactory -S", "60 and above", "S"),
        ("Unsatisfactory -US", "Less than 60", "US"),
    ],
)
def test_grade_letters_keep_plus_and_minus(grade, percentage, letter):
    assert _parse_grade_key_row(grade, percentage)["letter"] == letter


@pytest.mark.parametrize("score, letter", [(90, "A"), (89.5, "B+"), (85, "B+"), (84.99, "B"), (59.99, "F")])
def test_scores_between_bands_get_the_lower_band(score, letter):
    key = [
        _parse_grade_key_row("Excellent - A", "90 - 100"),
        _parse_grade_key_row("Very Good - B+", "85 - 89"),
        _parse_grade_key_row("Good - B", "60 - 84"),
        _parse_grade_key_row("Fail - F", "Less than 60"),
    ]
    assert _letter_for_score(score, key) == letter


def _filled_run(samples, logs=None):
    manual = Path(_run(samples)["output_path"])
    _fill_manual(manual)
    return write_crc_file(
        samples["processed"], samples["mapping"], samples["crc"], samples["dir"] / "crc_out",
        manual, samples["syllabus"], (logs.append if logs is not None else None), None,
    )


def test_read_back_check_passes_on_a_correct_file(samples):
    logs = []
    result = _filled_run(samples, logs)
    assert Path(result["output_path"]).exists()
    assert any(line.startswith("Check passed: read back 3 student row(s)") for line in logs)


@pytest.mark.parametrize(
    "cell, value, message",
    [
        ("E6", 1, "Exam 1 is"),                       # wrong LO score
        ("J6", "=SUM(E6:H6)", "Total formula"),       # total leaves out a column
        ("K6", "Z", "the letter is 'Z'"),             # wrong letter
        ("D7", "9999", "the ID in the CRC"),          # rows shifted / wrong student
        ("B12", "Old student", "should be empty"),    # leftover data in an unused row
    ],
)
def test_read_back_check_catches_a_wrong_file_and_removes_it(samples, monkeypatch, cell, value, message):
    original = crc_writer._write_filled_crc

    def write_then_break(template, output_path, *args):
        original(template, output_path, *args)
        workbook = load_workbook(output_path)
        workbook["Grade Sheet"][cell] = value
        workbook.save(output_path)

    monkeypatch.setattr(crc_writer, "_write_filled_crc", write_then_break)
    with pytest.raises(ProcessingError, match="did not match the processed grades") as error:
        _filled_run(samples)
    assert message in str(error.value)
    assert not list((samples["dir"] / "crc_out").glob("*_filled*"))


def test_falls_back_to_openpyxl_when_excel_is_unavailable(samples, monkeypatch):
    def no_excel(*args):
        raise crc_writer.ExcelUnavailable("Microsoft Excel could not be started")

    monkeypatch.setattr(crc_writer, "USE_EXCEL", True)
    monkeypatch.setattr(crc_writer, "_save_with_excel", no_excel)
    logs = []
    result = _filled_run(samples, logs)
    assert Path(result["output_path"]).exists()
    assert any(line.startswith("Excel could not be used (Microsoft Excel could not be started)") for line in logs)
    assert any(line.startswith("Check passed") for line in logs)


def test_excel_keeps_template_features_and_calculates_totals(samples, monkeypatch):
    pytest.importorskip("win32com.client")
    from openpyxl.worksheet.datavalidation import DataValidation

    # Give the template a drop-down list and print settings, the parts openpyxl rebuilds.
    template = load_workbook(samples["crc"])
    sheet = template["Grade Sheet"]
    drop_down = DataValidation(type="list", formula1='"Fall,Winter,Spring,Summer"')
    drop_down.add("M1")
    sheet.add_data_validation(drop_down)
    sheet.page_setup.orientation = "landscape"
    template.save(samples["crc"])
    before = _sha(samples["crc"])

    monkeypatch.setattr(crc_writer, "USE_EXCEL", True)
    logs = []
    try:
        result = _filled_run(samples, logs)
    except ProcessingError as exc:
        pytest.fail(str(exc))
    if not any(line.startswith("Saved through Excel") for line in logs):
        pytest.skip("Microsoft Excel is not available on this computer.")

    assert _sha(samples["crc"]) == before  # the template itself is never changed
    filled = load_workbook(result["output_path"])["Grade Sheet"]
    assert any("M1" in str(dv.sqref) for dv in filled.data_validations.dataValidation)
    assert filled.page_setup.orientation == "landscape"
    totals = load_workbook(result["output_path"], data_only=True)["Grade Sheet"]
    assert isinstance(totals["J6"].value, (int, float))  # calculated, no need to open in Excel
    assert any(line.startswith("Check passed") for line in logs)
