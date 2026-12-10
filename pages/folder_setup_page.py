"""Folder Setup: create the course folder from a ZIP, then upload the files into each folder."""
from __future__ import annotations

from pathlib import Path
from tkinter import messagebox

from folder_processor import create_folder_structure_from_zip
from pages.base import ZIP_FILES, Field, Page
from pages.course_folder import check_course_name, resolve_course_folder


class FolderSetupPage(Page):
    fields = (
        Field("course", "Course name", hint="e.g. MTH100"),
        Field("zip", "ZIP file (optional)", "file", "Choose a ZIP of an earlier course file", tuple(ZIP_FILES)),
        Field("output", "Output folder", "folder", "Choose folder structure output folder"),
    )
    button_text = "Create Folders"
    initial_status = "Type the course name and choose an output folder. A ZIP of an earlier course file is optional."

    def start(self) -> None:
        if not check_course_name(self.vars["course"].get()):
            return
        zip_path = self.optional_path("zip")  # none: the standard course file folders
        if zip_path and not zip_path.is_file():
            messagebox.showerror("Missing ZIP file", "Please choose a valid ZIP file, or leave it empty.")
            return
        output = self.require_output("output")
        if output is None:
            return
        course_folder = resolve_course_folder(self.app, self.vars["course"].get(), output)
        if course_folder is None:
            return
        self.run(
            f"Creating {course_folder}...",
            lambda log: create_folder_structure_from_zip(zip_path, output, log, course_folder),
            self._done,
            "Folder setup failed.",
            "Folder setup failed",
        )

    def _done(self, result: dict[str, object]) -> None:
        self.status.set(f"Done: {result['folders']} folders created.")
        self.log(f"Folder structure ready: {result['output_path']}")
        self.app.pages["pdf"].set_course_folder(result["output_path"])
        messagebox.showinfo(
            "Folders created",
            f"Created {result['folders']} folders in:\n{result['output_path']}\n\n"
            "Next, a file picker opens for each folder in turn. Choose the files for that "
            "folder, or press Cancel to skip it.",
        )
        self.app.pages["content"].start_prompts(Path(str(result["output_path"])))
