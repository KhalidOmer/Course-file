from pathlib import Path

import pytest
from pypdf import PdfReader

from create_sample_pdf import build_sample_pdf
from pdf_tools import (
    SplitPart,
    combine_pdfs,
    describe_pages,
    graded_work_exams,
    parse_page_ranges,
    sample_folders,
    split_pdf,
)
from processor import ProcessingError

# 12-page scan: High p1-4, Average p5-7, Low p8-12
LABELS = [f"{who} p{n}" for who, count in (("High", 4), ("Average", 3), ("Low", 5)) for n in range(1, count + 1)]


def _texts(path):
    return [page.extract_text().strip() for page in PdfReader(str(path)).pages]


@pytest.fixture
def scan(tmp_path):
    return build_sample_pdf(tmp_path / "Exam 1 samples.pdf", LABELS)


@pytest.fixture
def course(tmp_path):
    root = tmp_path / "MTH100" / "Course file"
    for exam in ("Exam 1", "Exam 2", "Final"):
        for level in ("High", "Average", "Low"):
            (root / "e. Graded Work" / exam / level).mkdir(parents=True)
    return tmp_path / "MTH100"


@pytest.mark.parametrize(
    "text, expected",
    [("1-4", [0, 1, 2, 3]), ("5", [4]), ("1-2, 7, 9 - 10", [0, 1, 6, 8, 9]), ("3 to 4", [2, 3]),
     ("2-3, 3-4", [1, 2, 3]), ("8–10", [7, 8, 9])],
)
def test_page_ranges(text, expected):
    assert parse_page_ranges(text, 12) == expected


@pytest.mark.parametrize("text, message", [("", "No pages"), ("0-2", "pages 1 to 12"), ("11-13", "pages 1 to 12"),
                                            ("5-3", "after the last"), ("a-b", "not a page")])
def test_bad_page_ranges(text, message):
    with pytest.raises(ProcessingError, match=message):
        parse_page_ranges(text, 12)


def test_describe_pages():
    assert describe_pages([0, 1, 2, 6, 8, 9]) == "1-3, 7, 9-10"


def test_split_into_high_average_low(scan, course):
    before = scan.read_bytes()
    exams = graded_work_exams(course)
    assert list(exams) == ["Exam 1", "Exam 2", "Final"]
    assert sample_folders(exams["Exam 1"]) == ["High", "Average", "Low"]
    notes = []
    parts = [SplitPart("High", "1-4", exams["Exam 1"] / "High"),
             SplitPart("Average", "5-7", exams["Exam 1"] / "Average"),
             SplitPart("Low", "8-12", exams["Exam 1"] / "Low")]
    outputs = split_pdf(scan, parts, notes.append)
    assert [p.name for p in outputs] == ["Exam 1 samples - High.pdf", "Exam 1 samples - Average.pdf",
                                         "Exam 1 samples - Low.pdf"]
    assert _texts(outputs[0]) == LABELS[0:4]
    assert _texts(outputs[1]) == LABELS[4:7]
    assert _texts(outputs[2]) == LABELS[7:12]
    assert outputs[2].parent == exams["Exam 1"] / "Low"
    assert scan.read_bytes() == before  # source untouched
    assert not any("not in any part" in n for n in notes)


def test_split_mistake_saves_nothing(scan, course):
    folder = course / "Course file" / "e. Graded Work" / "Exam 1"
    parts = [SplitPart("High", "1-4", folder / "High"), SplitPart("Low", "8-15", folder / "Low")]
    with pytest.raises(ProcessingError, match="Low.*pages 1 to 12"):
        split_pdf(scan, parts)
    assert not any(p.is_file() for p in course.rglob("*"))


def test_split_reports_unused_and_never_overwrites(scan, tmp_path):
    notes = []
    first = split_pdf(scan, [SplitPart("High", "1-4", tmp_path / "out")], notes.append)
    second = split_pdf(scan, [SplitPart("High", "1-4", tmp_path / "out")], notes.append)
    assert first[0] != second[0] and first[0].exists()
    assert any("not in any part (not saved): 5-12" in n for n in notes)


def test_combine_in_order(tmp_path):
    a = build_sample_pdf(tmp_path / "a.pdf", ["A1", "A2"])
    b = build_sample_pdf(tmp_path / "b.pdf", ["B1"])
    out = combine_pdfs([b, a], tmp_path / "joined")
    assert out.name == "joined.pdf"
    assert _texts(out) == ["B1", "A1", "A2"]
    again = combine_pdfs([a, b], tmp_path / "joined.pdf")
    assert again.name == "joined_2.pdf" and _texts(out) == ["B1", "A1", "A2"]


def test_not_a_pdf_is_explained(tmp_path):
    bad = tmp_path / "fake.pdf"
    bad.write_text("hello")
    with pytest.raises(ProcessingError, match="could not be read"):
        split_pdf(bad, [SplitPart("High", "1", tmp_path)])
    with pytest.raises(ProcessingError, match="at least two"):
        combine_pdfs([bad], tmp_path / "x.pdf")


def test_preview_renders_pages(scan):
    from pdf_tools import PdfPreview
    preview = PdfPreview(scan)
    image = preview.render(0, 150)
    preview.close()
    assert preview.page_count == 12 and image.width == 150


def test_split_with_free_file_names(scan, tmp_path):
    parts = [SplitPart("Contract intro", "1-2", tmp_path), SplitPart("Signed terms.pdf", "3", tmp_path)]
    outputs = split_pdf(scan, parts, prefix=False)
    assert [p.name for p in outputs] == ["Contract intro.pdf", "Signed terms.pdf"]
    assert _texts(outputs[1]) == LABELS[2:3]
