import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from create_sample_crc import build_sample_crc  # noqa: E402
from create_sample_grades import build_sample_grades  # noqa: E402
from create_sample_syllabus import build_sample_syllabus  # noqa: E402
from grades_processor import process_grades_file  # noqa: E402
from syllabus_processor import process_syllabus_file  # noqa: E402


@pytest.fixture(autouse=True)
def save_without_excel(monkeypatch):
    """Tests save with openpyxl so they run fast and without Excel; the Excel tests opt back in."""
    import crc_writer

    monkeypatch.setattr(crc_writer, "USE_EXCEL", False)


@pytest.fixture
def samples(tmp_path):
    """Synthetic inputs plus a mapping and processed grades, each in a fresh folder."""
    inputs = tmp_path / "inputs"
    inputs.mkdir()
    syllabus = build_sample_syllabus(inputs / "sample_syllabus.docx")
    grades = build_sample_grades(inputs / "sample_grades_detailed.xlsx")
    crc = build_sample_crc(inputs / "sample_crc_template.xlsx")
    mapping = Path(process_syllabus_file(syllabus, tmp_path / "mapping")["output_path"])
    processed = Path(process_grades_file(grades, tmp_path / "grades", mapping)["output_path"])
    return {
        "dir": tmp_path,
        "syllabus": syllabus,
        "grades": grades,
        "crc": crc,
        "mapping": mapping,
        "processed": processed,
    }
