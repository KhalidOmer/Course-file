"""Create a synthetic CRC template laid out like the real MTH100 CRC 'Grade Sheet'.

Layout copied from the real template (values are synthetic):
- row 3: assessment names (Final Exam merged over two LO columns), Total merged J3:K4
- row 4: LO labels
- row 5: S.#, First Name, Last Name, ID, maximum points per LO column, =SUM total, Letter
- rows 6..(5+capacity): numbered student rows
- below: Average and % Satisfactory rows, then a grade-count table using COUNTIF on column K
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook


def build_sample_crc(output: Path, capacity: int = 10) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Grade Sheet"
    first, last = 6, 5 + capacity

    sheet["E1"], sheet["F1"] = "Semester", "Sample term"
    sheet["B2"], sheet["C2"] = "Course:", "SAMPLE100"
    sheet["B3"], sheet["C3"] = "Section:", 1
    for column, value in zip("EFGI", ("Exam-1", "Exam-2", "Final Exam", "Home Work Assignment")):
        sheet[f"{column}3"] = value
    sheet.merge_cells("G3:H3")
    sheet["J3"] = "Total Grades "
    sheet.merge_cells("J3:K4")
    for column, value in zip("EFGHI", ("LO 1", "LO 2", "LO 3", "LO 4", "LO 5")):
        sheet[f"{column}4"] = value
    for column, value in zip("ABCD", ("S.#", "First Name", "Last Name", " ID")):
        sheet[f"{column}5"] = value
    for column, value in zip("EFGHI", (25, 25, 15, 15, 20)):
        sheet[f"{column}5"] = value
    sheet["J5"] = "=SUM(E5:I5)"
    sheet["K5"] = "Letter"

    for offset, row in enumerate(range(first, last + 1), start=1):
        sheet[f"A{row}"] = offset

    average, satisfactory = last + 1, last + 2
    sheet[f"A{average}"] = "Average"
    sheet[f"A{satisfactory}"] = "% Satisfactory"
    for column in "EFGHI":
        sheet[f"{column}{average}"] = f"=AVERAGE({column}{first}:{column}{last})"
        sheet[f"{column}{satisfactory}"] = f"={column}{average}/{column}5"

    table = last + 6
    sheet[f"B{table}"], sheet[f"C{table}"] = "Grade", "#"
    sheet[f"B{table + 1}"] = "S"
    sheet[f"C{table + 1}"] = f"=COUNTIF(K${first}:K${last}, B{table + 1})"
    sheet[f"B{table + 2}"] = "U"
    sheet[f"C{table + 2}"] = f"=COUNTIF(K${first}:K${last}, B{table + 2})"
    sheet[f"B{table + 3}"] = "W/WA/I/IP"
    sheet[f"C{table + 3}"] = (
        f'=COUNTIF(K${first}:K${last}, "W")+COUNTIF(K${first}:K${last}, "WA")'
        f'+COUNTIF(K${first}:K${last},"I")'
    )

    workbook.save(output)
    return output


def main() -> None:
    print(build_sample_crc(Path("sample_crc_template.xlsx")).resolve())


if __name__ == "__main__":
    main()
