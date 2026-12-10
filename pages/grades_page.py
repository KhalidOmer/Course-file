"""Grade Processing: turn the LMS grade export into one clean column per assessment."""
from __future__ import annotations

from tkinter import messagebox

from grades_processor import process_grades_file
from pages.base import EXCEL_FILES, Field, Page


class GradesPage(Page):
    fields = (
        Field("grades", "Grades workbook", "file", "Choose grades workbook", tuple(EXCEL_FILES)),
        Field("mapping", "Syllabus mapping", "file", "Choose syllabus mapping workbook", tuple(EXCEL_FILES)),
        Field("output", "Output folder", "folder", "Choose grades output folder"),
    )
    button_text = "Process Grades"
    initial_status = "Choose a grades workbook and output folder."

    def start(self) -> None:
        grades = self.require_file("grades", "Missing grades workbook", "Please choose a valid grades workbook.")
        if grades is None:
            return
        mapping = self.optional_path("mapping")
        if mapping and not mapping.is_file():
            messagebox.showerror("Missing syllabus mapping", "Please choose a valid syllabus mapping workbook.")
            return
        output = self.require_output("output")
        if output is None:
            return
        self.run(
            "Processing grades...",
            lambda log: process_grades_file(grades, output, mapping, log),
            self._done,
            "Grade processing failed.",
            "Grade processing failed",
        )

    def _done(self, result: dict[str, object]) -> None:
        self.status.set(f"Done: {result['students']} students, {result['assessments']} assessment columns.")
        messagebox.showinfo("Grades processed", f"Processed grade file created:\n{result['output_path']}")
