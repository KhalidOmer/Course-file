from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook


def main() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Courses"
    sheet.append(["Course Code", "Course Name", "Outcome", "Description", "Instructor"])
    sheet.append(
        [
            "CRC101",
            "Clinical Research Basics",
            "Explain the core stages of a clinical research course file.",
            "Introductory course file generated from the sample workbook.",
            "Dr. Sample",
        ]
    )
    sheet.append(
        [
            "CRC202",
            "Advanced Documentation",
            "Prepare documentation based on workbook outcomes.",
            "Second sample row for testing folder and Word creation.",
            "Dr. Example",
        ]
    )

    output = Path("sample_course_file.xlsx")
    workbook.save(output)
    print(output.resolve())


if __name__ == "__main__":
    main()
