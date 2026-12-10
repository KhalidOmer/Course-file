"""Course File Wizard: create the course folders, auto-fill known files, then add the rest."""
from __future__ import annotations

from pathlib import Path
from tkinter import messagebox

from folder_auto_fill_processor import auto_fill_folder_content
from folder_processor import create_folder_structure_from_zip
from pages.base import ZIP_FILES, Field, Page
from pages.course_folder import check_course_name, resolve_course_folder


class WizardPage(Page):
    fields = (
        Field("course", "Course name", hint="e.g. MTH100"),
        Field("zip", "ZIP file (optional)", "file", "Choose a ZIP of an earlier course file", tuple(ZIP_FILES)),
        Field("output", "Output folder", "folder", "Choose wizard output folder"),
        Field("source", "Source files folder", "folder", "Choose source files folder"),
    )
    button_text = "Run Wizard"
    initial_status = "Type the course name and choose an output folder. The ZIP and source files folder are optional."
    field_gap = 10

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
        source = self.optional_path("source")
        if source and not source.is_dir():
            messagebox.showerror("Missing source folder", "Please choose a valid source folder.")
            return
        course_folder = resolve_course_folder(self.app, self.vars["course"].get(), output)
        if course_folder is None:
            return

        def work(log):
            folder_result = create_folder_structure_from_zip(zip_path, output, log, course_folder)
            auto_result = None
            if source:
                log("Starting automatic content placement...")
                auto_result = auto_fill_folder_content(Path(str(folder_result["output_path"])), source, log)
            return folder_result, auto_result

        self.run(
            f"Running course file wizard for {course_folder}...",
            work,
            self._done,
            "Course file wizard failed.",
            "Course file wizard failed",
        )

    def _done(self, results: tuple[dict[str, object], dict[str, int] | None]) -> None:
        folder_result, auto_result = results
        folder_root = str(folder_result["output_path"])
        self.app.pages["pdf"].set_course_folder(folder_root)
        copied = auto_result["copied_files"] if auto_result else 0
        self.status.set(f"Done: created {folder_result['folders']} folders, auto-copied {copied} file(s).")
        self.log(f"Folder structure ready: {folder_root}")
        if auto_result:
            self.log(
                f"Auto fill copied {auto_result['copied_files']} file(s) "
                f"into {auto_result['matched_folders']} folder(s)."
            )
        self.app.pages["content"].start_prompts(Path(folder_root))
