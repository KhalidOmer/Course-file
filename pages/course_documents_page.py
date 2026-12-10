"""Course Documents: create Word files from a simple Excel workbook."""
from __future__ import annotations

from tkinter import messagebox

from pages.base import EXCEL_FILES, Field, Page
from processor import process_course_file


class CourseDocumentsPage(Page):
    fields = (
        Field("excel", "Excel file", "file", "Choose Excel file", tuple(EXCEL_FILES)),
        Field("output", "Output folder", "folder", "Choose output folder"),
    )
    button_text = "Process Excel"
    initial_status = "Choose an Excel file and an output folder."
    form_top = 8

    def start(self) -> None:
        excel = self.require_file("excel", "Missing Excel file", "Please choose a valid Excel file.")
        if excel is None:
            return
        output = self.require_output("output")
        if output is None:
            return
        self.run(
            "Processing...",
            lambda log: process_course_file(excel, output, log),
            self._done,
            "Processing failed.",
            "Processing failed",
        )

    def _done(self, result: dict[str, int]) -> None:
        self.status.set(f"Done: {result['folders']} folders and {result['documents']} Word files.")
        messagebox.showinfo("Processing complete", "Course files were created successfully.")
