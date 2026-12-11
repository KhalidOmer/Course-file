"""Build Course File: the whole course file on one page.

1. Create the folders (the standard ones, or those of an earlier course file's ZIP), or continue
   with a course folder that already exists.
2. Copy the files from the user's files folder into the matching folders, by their names.
3. Open a file picker for each folder that is still empty.
4. Check which folders are still empty.
"""
from __future__ import annotations

from pathlib import Path
from tkinter import filedialog, messagebox

from folder_auto_fill_processor import auto_fill_folder_content
from folder_content_processor import check_course_file, copy_files_to_folder
from folder_processor import create_folder_structure_from_zip
from pages.base import ZIP_FILES, Field, open_path
from pages.course_folder import check_course_name, choose_course_folder
from pages.steps import StepsPage

STEPS = (
    ("create", "1. Create the folders", "The standard course-file folders, or those of an earlier course file (ZIP)."),
    ("fill", "2. Put your files in place", "Files in your files folder are copied into the matching folders by their names."),
    ("add", "3. Add the rest", "A file picker opens for each folder that is still empty. Cancel skips a folder."),
    ("check", "4. Check", "Lists the folders that are still empty."),
)


class BuildCourseFilePage(StepsPage):
    fields = (
        Field("course", "Course name", hint="e.g. MTH100"),
        Field("output", "Save in", "folder", "Choose where to create the course folder"),
        Field("source", "Your files (optional)", "folder", "Choose the folder with your syllabus, exams, answer keys..."),
        Field("zip", "Earlier course file (optional)", "file", "Choose a ZIP of an earlier course file", tuple(ZIP_FILES)),
    )
    button_text = "Build Course File"
    initial_status = (
        "Type the course name and choose where to save it. Your files folder and an earlier "
        "course file are optional."
    )
    field_gap = 10
    log_height = 6
    steps = STEPS
    accent_buttons = ("Add files folder by folder",)

    def _reset(self) -> None:
        self.root: Path | None = None
        super()._reset()

    # ------------------------------------------------------------------ start

    def start(self) -> None:
        if not check_course_name(self.vars["course"].get()):
            return
        output = self.require_output("output")
        if output is None:
            return
        source = self.optional_path("source")
        if source and not source.is_dir():
            messagebox.showerror("Missing files folder", "Please choose a valid folder with your files, or leave it empty.")
            return
        zip_path = self.optional_path("zip")
        if zip_path and not zip_path.is_file():
            messagebox.showerror("Missing ZIP file", "Please choose a valid ZIP file, or leave it empty.")
            return
        choice = choose_course_folder(self.app, self.vars["course"].get(), output)
        if choice is None:
            return
        name, existing = choice

        self._reset()
        self.clear_log()
        self.source = source
        self.root = output / name
        if existing:
            self.log(f"Continuing with the existing course folder: {self.root}")
            self._set_step("create", "done", f"Using the existing folder {name}; nothing in it was changed.", str(self.root))
            self._folders_ready()
            return
        self._set_step("create", "running", f"Creating {name}...")
        self.run(
            f"Step 1 of 4: creating {name}...",
            lambda log: create_folder_structure_from_zip(zip_path, output, log, name),
            self._created,
            "Stopped at step 1.",
            "Could not create the folders",
            clear=False,
            on_failed=lambda: self._failed_at("create"),
        )

    def _created(self, result: dict[str, object]) -> None:
        source = "the earlier course file" if self.optional_path("zip") else "the standard course file"
        self._set_step("create", "done", f"Created {result['folders']} folders, as in {source}.", str(self.root))
        self._folders_ready()

    def _folders_ready(self) -> None:
        self.app.pages["pdf"].set_course_folder(self.root)
        self.app.pages["check"].vars["root"].set(str(self.root))
        if self.source is None:
            self._set_step("fill", "waiting", "Skipped: no files folder chosen.")
            self._offer_add()
            return
        self._set_step("fill", "running", "Copying your files...")
        root, source = self.root, self.source
        self.run(
            "Step 2 of 4: putting your files in place...",
            lambda log: auto_fill_folder_content(root, source, log),
            self._filled,
            "Stopped at step 2.",
            "Could not copy your files",
            clear=False,
            on_failed=lambda: self._failed_at("fill"),
        )

    def _filled(self, result: dict[str, int]) -> None:
        left = result.get("not_placed", 0)
        self._set_step(
            "fill",
            "done",
            f"Placed {result['copied_files']} of your {result['source_files']} file(s)."
            + (f" {left} did not fit one folder (listed in the log); add those in step 3." if left else ""),
        )
        self._offer_add()

    # ------------------------------------------------------------------ step 3

    def _offer_add(self) -> None:
        empty = check_course_file(self.root)["empty"]
        if not empty:
            self._set_step("add", "done", "Nothing to add: every folder already has files.")
            self._step_check()
            return
        self._set_step("add", "action", f"{len(empty)} folder(s) are still empty.")
        self.status.set("Waiting for you: add the rest of the files.")
        self._show_next(
            f"{len(empty)} folder(s) are still empty. Add their files now? A file picker opens for each "
            "one in turn; press Cancel in it to skip a folder.",
            (("Add files folder by folder", self._step_add), ("Skip to the check", self._skip_add)),
        )

    def _skip_add(self) -> None:
        self._show_next("")
        self._set_step("add", "waiting", "Skipped. You can add files later from the check.")
        self._step_check()

    def _step_add(self) -> None:
        self._show_next("")
        self.button.configure(state="disabled")
        self._set_step("add", "running", "Adding files folder by folder...")
        root = self.root
        copied_count = filled_count = skipped_count = 0
        try:
            folders = check_course_file(root)["empty"]
            last_dir = ""
            for index, folder in enumerate(folders, start=1):
                relative = folder.relative_to(root) if folder != root else Path(root.name)
                self.status.set(f"Folder {index} of {len(folders)}: {relative}")
                self.log(f"[{index}/{len(folders)}] {relative}")
                self.update_idletasks()
                files = filedialog.askopenfilenames(
                    parent=self.app,
                    title=f"({index} of {len(folders)}) Files for: {relative}   - Cancel to skip",
                    initialdir=last_dir or None,
                    filetypes=[("All files", "*.*")],
                )
                if not files:
                    skipped_count += 1
                    self.log("    skipped")
                    continue
                last_dir = str(Path(files[0]).parent)
                copied = copy_files_to_folder(tuple(files), folder)
                copied_count += len(copied)
                filled_count += 1
                for target in copied:
                    self.log(f"    copied: {target.name}")
        except Exception as exc:  # e.g. a folder was removed meanwhile; there is no console to show it
            self.button.configure(state="normal")
            self.log(str(exc))
            self._failed_at("add")
            self.status.set("Stopped at step 3.")
            messagebox.showerror("Could not add the files", str(exc))
            return
        self.button.configure(state="normal")
        self._set_step(
            "add", "done", f"Added {copied_count} file(s) to {filled_count} folder(s); skipped {skipped_count}."
        )
        self._step_check()

    # ------------------------------------------------------------------ step 4

    def _step_check(self) -> None:
        self._set_step("check", "running", "Checking the folders...")
        root = self.root
        self.run(
            "Step 4 of 4: checking the folders...",
            lambda log: check_course_file(root, log),
            self._checked,
            "Stopped at step 4.",
            "Could not check the folders",
            clear=False,
            on_failed=lambda: self._failed_at("check"),
        )

    def _checked(self, result: dict[str, object]) -> None:
        root = self.root
        total, empty = len(result["folders"]), list(result["empty"])
        open_root = ("Open the course folder", lambda: open_path(root))
        if not empty:
            self._set_step("check", "done", f"Complete: all {total} folders have files.")
            self.status.set("Done: the course file is complete.")
            self._show_next(f"The course file is complete: {root}", (open_root,))
            return
        self._set_step("check", "action", f"{total - len(empty)} of {total} folders have files; {len(empty)} still empty.")
        self.status.set(f"Done: {len(empty)} folder(s) still empty.")
        shown = "\n".join(f"  •  {folder.relative_to(root)}" for folder in empty[:5])
        more = f"\n  ...and {len(empty) - 5} more." if len(empty) > 5 else ""
        self._show_next(
            f"These folders are still empty:\n{shown}{more}",
            (
                ("Show the empty folders", lambda: self.app.pages["check"].check(root)),
                ("Add files folder by folder", self._step_add),
                open_root,
            ),
        )
