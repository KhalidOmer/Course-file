from openpyxl import Workbook

from crc_writer import read_crc_layout
from folder_auto_fill_processor import auto_fill_folder_content
from grades_processor import _extract_points_from_header


def test_lms_total_points_win_over_a_date_in_the_header():
    assert _extract_points_from_header("Quiz 1 10/12 [Total Pts: 25 Score] |651691") == 25
    assert _extract_points_from_header("Exam 1 /25") == 25
    assert _extract_points_from_header("Exam 1 out of 30") == 30


def test_student_named_max_does_not_end_the_crc_block(tmp_path):
    # First Name in column A, no row-number column; the footer label sits in column A too.
    wb = Workbook()
    ws = wb.active
    ws.title = "Grade Sheet"
    ws.append(["", "", "", "Exam 1"])
    ws.append(["", "", "", "LO 1"])
    ws.append(["First Name", "Last Name", "ID", 25, "Total", "Letter"])
    for row in range(5):
        ws.append(["Max" if row == 1 else f"S{row}", "Old", 1000 + row])
    ws.append(["Average"])
    path = tmp_path / "crc.xlsx"
    wb.save(path)

    layout = read_crc_layout(path)
    assert (layout.first_student_row, layout.last_student_row) == (4, 8)


def test_file_matching_two_rules_is_copied_once(tmp_path):
    root = tmp_path / "MTH100"
    folder = root / "e. Graded Work" / "Exam 1"
    folder.mkdir(parents=True)
    source = tmp_path / "source"
    source.mkdir()
    (source / "Exam 1 graded work.pdf").write_bytes(b"x")

    result = auto_fill_folder_content(root, source)

    assert sorted(p.name for p in folder.iterdir() if p.is_file()) == ["Exam 1 graded work.pdf"]
    assert result["copied_files"] == 2  # once in "e. Graded Work", once in "Exam 1"
