"""Build the anonymised MTH100 Winter test files from the real ones (run by hand, once).

    python tests/make_mth100_fixtures.py "C:/path/to/folder with the real files"

The real folder must hold 'MTH100(R) Syllabus.docx', 'grades detailed.xlsx' and
'CRC_MTH100(R)_Winter (1).xlsx'. Student names, usernames and IDs, the instructor's name and
email, the faculty list and the document authors are replaced inside every text part of each
file; everything else (tables, drop-down lists, charts, print settings) is copied byte for byte.
The script then searches the copies for every original value and stops if one is left.
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

OUT = Path(__file__).resolve().parent / "fixtures" / "mth100_winter"
SYLLABUS, GRADES, CRC = "MTH100(R) Syllabus.docx", "grades detailed.xlsx", "CRC_MTH100(R)_Winter (1).xlsx"


def main(real: Path) -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    replacements: dict[str, str] = {}

    # Students: names, usernames and IDs from the grade export.
    grades = load_workbook(real / GRADES)
    sheet = grades.active
    headers = [str(cell.value) for cell in sheet[1]]
    cols = {name: headers.index(name) + 1 for name in ("Last Name", "First Name", "Username", "Student ID")}
    for number, row in enumerate(range(2, sheet.max_row + 1), start=1):
        fake_id = str(900000 + number)
        for name, fake in (
            ("Last Name", f"Family{number:02d}"),
            ("First Name", f"Student{number:02d}"),
            ("Username", fake_id),
            ("Student ID", fake_id),
        ):
            cell = sheet.cell(row, cols[name])
            if cell.value not in (None, ""):
                replacements[str(cell.value).strip()] = fake
                cell.value = fake
    for row in range(2, sheet.max_row + 1):  # last-access times are not needed
        sheet.cell(row, headers.index("Last Access") + 1).value = "2026-01-01 00:00:00"
    grades.properties.creator = grades.properties.lastModifiedBy = None
    grades.save(OUT / GRADES)

    # Staff: the faculty list in the CRC template, plus instructor and authors anywhere.
    crc = load_workbook(real / CRC)
    staff = []
    if "Sheet1" in crc.sheetnames:
        staff = [str(c.value).strip() for c in crc["Sheet1"]["A"] if isinstance(c.value, str) and c.value.strip()]
    staff += [str(crc["Grade Sheet"]["F2"].value or "").strip()]
    staff += _people_in_properties(real / CRC) + _people_in_properties(real / SYLLABUS)
    staff += _syllabus_people(real / SYLLABUS)
    # Student names only appear in the grade export, so only staff names and emails are
    # replaced in the syllabus and template (a short name like "Ali" must not touch other text).
    staff_replacements: dict[str, str] = {}
    for number, name in enumerate(dict.fromkeys(n for n in staff if n), start=1):
        staff_replacements[name] = f"Faculty {number:02d}"
    for email in _emails(real / SYLLABUS):
        staff_replacements[email] = "instructor@example.edu"
    replacements.update(staff_replacements)

    for name in (SYLLABUS, CRC):
        _rewrite_zip(real / name, OUT / name, staff_replacements)

    _verify(replacements)
    print(f"Wrote {OUT} ({len(replacements)} values replaced; none left).")


def _people_in_properties(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as archive:
        core = archive.read("docProps/core.xml").decode("utf-8")
    return [m.strip() for m in re.findall(r"<(?:dc:creator|cp:lastModifiedBy)>([^<]*)<", core) if m.strip()]


def _syllabus_people(path: Path) -> list[str]:
    from docx import Document

    names = []
    for table in Document(path).tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            if cells and re.match(r"faculty.?s name", cells[0], re.IGNORECASE):
                names += [cell for cell in cells[1:] if cell]
    return names


def _emails(path: Path) -> set[str]:
    with zipfile.ZipFile(path) as archive:
        text = " ".join(archive.read(n).decode("utf-8", "ignore") for n in archive.namelist() if n.endswith(".xml"))
    return set(re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", text)) - {"instructor@example.edu"}


def _rewrite_zip(source: Path, target: Path, replacements: dict[str, str]) -> None:
    ordered = sorted(replacements.items(), key=lambda item: len(item[0]), reverse=True)
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename.endswith(".xml"):
                # Only text between tags is changed, never tag or attribute names.
                def swap(match: re.Match) -> str:
                    text = match.group(1)
                    for old, new in ordered:
                        text = text.replace(escape(old), escape(new))
                    return f">{text}<"

                data = re.sub(r">([^<]+)<", swap, data.decode("utf-8")).encode("utf-8")
            dst.writestr(info, data)


def _verify(replacements: dict[str, str]) -> None:
    left = []
    for path in OUT.iterdir():
        with zipfile.ZipFile(path) as archive:
            raw = " ".join(archive.read(n).decode("utf-8", "ignore") for n in archive.namelist())
        text = " | ".join(re.findall(r">([^<]+)<", raw))  # cell and paragraph text, not markup
        left += [
            f"{path.name}: {old!r}"
            for old in replacements
            if re.search(rf"(?<!\w){re.escape(escape(old))}(?!\w)", text)
        ]
        left += [f"{path.name}: email {e!r}" for e in re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", raw)
                 if e != "instructor@example.edu"]
    if left:
        raise SystemExit("Personal data left in the copies:\n" + "\n".join(left))


if __name__ == "__main__":
    main(Path(sys.argv[1]))
