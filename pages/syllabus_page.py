"""Syllabus Mapping: read the syllabus and draft the assessment, weight and LO mapping."""
from __future__ import annotations

from tkinter import messagebox

from pages.base import WORD_FILES, Field, Page
from syllabus_processor import process_syllabus_file


class SyllabusPage(Page):
    fields = (
        Field("syllabus", "Syllabus DOCX", "file", "Choose syllabus DOCX", tuple(WORD_FILES)),
        Field("output", "Output folder", "folder", "Choose syllabus mapping output folder"),
    )
    button_text = "Create Mapping"
    initial_status = "Choose a DOCX syllabus and output folder."

    def start(self) -> None:
        syllabus = self.require_file("syllabus", "Missing syllabus", "Please choose a valid DOCX syllabus.")
        if syllabus is None:
            return
        output = self.require_output("output")
        if output is None:
            return
        self.run(
            "Reading syllabus...",
            lambda log: process_syllabus_file(syllabus, output, log),
            self._done,
            "Syllabus mapping failed.",
            "Syllabus mapping failed",
        )

    def _done(self, result: dict[str, object]) -> None:
        self.status.set(f"Done: {result['detected']} of {result['assessments']} assessments mapped.")
        messagebox.showinfo("Syllabus mapping created", f"Syllabus mapping file created:\n{result['output_path']}")
