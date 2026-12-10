"""Prepare CRC: the whole CRC workflow on one page.

The user chooses four things once (syllabus, grade export, CRC template, output folder). The
page then maps the syllabus, processes the grades and fills the CRC, handing each file to the
next step itself. It stops only when the user has to do something in Excel: fill in learning
outcomes the syllabus did not give, or split a mark by LO (manual scores). Then a Continue
button picks up from there.
"""
from __future__ import annotations

from pathlib import Path
from tkinter import messagebox, ttk

from crc_writer import write_crc_file
from grades_processor import process_grades_file
from pages.base import EXCEL_FILES, WORD_FILES, Field, Page, open_path, show_in_folder
from pages.crc_writer_page import ask_letter_map, choose_letters
from syllabus_processor import process_syllabus_file
from theme import ACCENT, MUTED

STEPS = (
    ("mapping", "1. Read the syllabus", "Finds each assessment, its weight and its learning outcomes."),
    ("grades", "2. Process the grades", "One clean column per assessment, scaled as in the syllabus."),
    ("crc", "3. Fill the CRC", "Writes a copy of the CRC template and checks it against the grades."),
)
# state: (symbol, colour)
LOOK = {
    "waiting": ("○", MUTED),
    "running": ("…", ACCENT),
    "done": ("✓", "#1E7B34"),
    "action": ("!", "#B26A00"),
    "failed": ("✗", "#B00020"),
}


class PrepareCrcPage(Page):
    fields = (
        Field("syllabus", "Syllabus", "file", "Choose the course syllabus (DOCX)", tuple(WORD_FILES)),
        Field("grades", "Grades from the LMS", "file", "Choose the grade export from the LMS", tuple(EXCEL_FILES)),
        Field("crc", "CRC template", "file", "Choose the empty CRC workbook", tuple(EXCEL_FILES)),
        Field("output", "Save results in", "folder", "Choose where to save the results"),
    )
    button_text = "Prepare CRC"
    initial_status = "Choose the four files above, then press Prepare CRC."
    log_height = 6

    # ------------------------------------------------------------------ layout

    def build_extra(self) -> ttk.Frame:
        panel = ttk.Frame(self, padding=(22, 10, 22, 0))
        panel.columnconfigure(1, weight=1)
        self.rows: dict[str, dict[str, object]] = {}
        for index, (key, title, help_text) in enumerate(STEPS):
            icon = ttk.Label(panel, width=2, font=("Segoe UI", 14, "bold"))
            icon.grid(row=index, column=0, sticky="nw", pady=4)
            text = ttk.Frame(panel)
            text.grid(row=index, column=1, sticky="ew", pady=4)
            ttk.Label(text, text=title, font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
            detail = ttk.Label(text, text=help_text, style="Muted.TLabel", wraplength=700, justify="left")
            detail.grid(row=1, column=0, sticky="w")
            open_button = ttk.Button(panel, text="Open")
            open_button.grid(row=index, column=2, sticky="e", padx=(10, 0))
            self.rows[key] = {"icon": icon, "detail": detail, "open": open_button, "help": help_text}

        # what to do next: a message and up to three buttons, shown only when needed
        self.next_box = ttk.Frame(panel, padding=(0, 12, 0, 0))
        self.next_box.grid(row=len(STEPS), column=0, columnspan=3, sticky="ew")
        self.next_box.columnconfigure(0, weight=1)
        self.next_text = ttk.Label(self.next_box, wraplength=760, justify="left", font=("Segoe UI", 10, "bold"))
        self.next_text.grid(row=0, column=0, columnspan=4, sticky="w")
        self.next_buttons = ttk.Frame(self.next_box)
        self.next_buttons.grid(row=1, column=0, sticky="w", pady=(8, 0))

        self._reset()
        return panel

    def _set_step(self, key: str, state: str, detail: str | None = None, file: str | None = None) -> None:
        row = self.rows[key]
        symbol, colour = LOOK[state]
        row["icon"].configure(text=symbol, foreground=colour)
        row["detail"].configure(text=detail or row["help"])
        if file:
            row["open"].configure(command=lambda: open_path(file))
            row["open"].grid()
        else:
            row["open"].grid_remove()

    def _show_next(self, message: str, buttons: tuple[tuple[str, object], ...] = ()) -> None:
        for child in self.next_buttons.winfo_children():
            child.destroy()
        self.next_text.configure(text=message)
        for column, (text, command) in enumerate(buttons):
            style = "Accent.TButton" if text in ("Continue", "Open the CRC") else "TButton"
            ttk.Button(self.next_buttons, text=text, command=command, style=style).grid(
                row=0, column=column, padx=(0, 8)
            )
        if message:
            self.next_box.grid()
        else:
            self.next_box.grid_remove()

    def _reset(self) -> None:
        self.mapping = self.processed = self.manual = None
        for key, _title, _help in STEPS:
            self._set_step(key, "waiting")
        self._show_next("")

    # ------------------------------------------------------------------ running

    def start(self) -> None:
        syllabus = self.require_file("syllabus", "Missing syllabus", "Please choose the course syllabus (DOCX).")
        if syllabus is None:
            return
        grades = self.require_file("grades", "Missing grades", "Please choose the grade export from the LMS.")
        if grades is None:
            return
        crc = self.require_file("crc", "Missing CRC template", "Please choose the CRC workbook.")
        if crc is None:
            return
        output = self.require_output("output")
        if output is None:
            return
        self.inputs = {"syllabus": syllabus, "grades": grades, "crc": crc, "output": output}
        self._reset()
        self.clear_log()
        self._step_mapping()

    def _failed_at(self, key: str) -> None:
        self._set_step(key, "failed", "Stopped here. The reason is in the log below.")

    def _step_mapping(self) -> None:
        self._set_step("mapping", "running", "Reading the syllabus...")
        self.run(
            "Step 1 of 3: reading the syllabus...",
            lambda log: process_syllabus_file(self.inputs["syllabus"], self.inputs["output"], log),
            self._mapping_done,
            "Stopped at step 1.",
            "Could not read the syllabus",
            clear=False,
            on_failed=lambda: self._failed_at("mapping"),
        )

    def _mapping_done(self, result: dict[str, object]) -> None:
        self.mapping = Path(str(result["output_path"]))
        to_review = list(result.get("to_review") or [])
        found = f"Found {result['assessments']} assessment(s)"
        if to_review:
            self._set_step("mapping", "action", f"{found}; {len(to_review)} to check.", str(self.mapping))
            self.status.set("Waiting for you: check the syllabus mapping.")
            self._show_next(
                f"Please check these in the mapping file: {', '.join(to_review)}. The syllabus did not "
                "give all their learning outcomes (LOs) or weights clearly; the Confidence column says "
                "what is missing. Fix those rows, save and close the file, then press Continue.",
                (("Open mapping file", lambda: open_path(self.mapping)), ("Continue", self._continue_grades)),
            )
            return
        self._set_step("mapping", "done", f"{found}, each with its weight and learning outcomes.", str(self.mapping))
        self._step_grades()

    def _continue_grades(self) -> None:
        self._show_next("")
        self._set_step("mapping", "done", "Mapping checked by you.", str(self.mapping))
        self._step_grades()

    def _step_grades(self) -> None:
        self._set_step("grades", "running", "Processing the grades...")
        self.run(
            "Step 2 of 3: processing the grades...",
            lambda log: process_grades_file(self.inputs["grades"], self.inputs["output"], self.mapping, log),
            self._grades_done,
            "Stopped at step 2.",
            "Could not process the grades",
            clear=False,
            on_failed=lambda: self._failed_at("grades"),
        )

    def _grades_done(self, result: dict[str, object]) -> None:
        self.processed = Path(str(result["output_path"]))
        self._set_step(
            "grades",
            "done",
            f"{result['students']} students, {result['assessments']} assessment columns.",
            str(self.processed),
        )
        self._step_crc()

    def _step_crc(self) -> None:
        letter_map = choose_letters(self, self.inputs["crc"], self.inputs["syllabus"], self.manual)
        if letter_map is None:
            self._set_step("crc", "waiting", "Cancelled before writing the CRC.")
            self._show_next("The CRC was not written. Press Continue when you are ready.", (("Continue", self._step_crc),))
            return
        self._set_step("crc", "running", "Filling the CRC...")
        inputs = self.inputs
        self.run(
            "Step 3 of 3: filling the CRC...",
            lambda log: write_crc_file(
                self.processed, self.mapping, inputs["crc"], inputs["output"], self.manual,
                inputs["syllabus"], log, letter_map,
            ),
            self._crc_done,
            "Stopped at step 3.",
            "Could not fill the CRC",
            clear=False,
            on_failed=lambda: self._failed_at("crc"),
        )

    def ask_letter_map(self, syllabus_letters, template_letters):
        return ask_letter_map(self.app, syllabus_letters, template_letters)

    def _crc_done(self, result: dict[str, object]) -> None:
        path = str(result["output_path"])
        if result["manual_required"]:
            self.manual = Path(path)
            self._set_step(
                "crc", "action", f"{result['manual_targets']} CRC column(s) need scores split by LO.", path
            )
            self.status.set("Waiting for you: scores to split by LO.")
            self._show_next(
                "Some assessments count towards more than one LO in the CRC, so their marks must be "
                "split by LO. Open the manual scores file and either fill in the yellow cells, or "
                "type each question's LO and the marks per question on the 'questions' sheet (the "
                "app adds them up). Save and close it, then press Continue.",
                (("Open manual scores file", lambda: open_path(path)), ("Continue", self._continue_crc)),
            )
            return

        flagged = list(result.get("flagged") or [])
        detail = f"Filled for {result['students']} students and checked against the grades."
        self._set_step("crc", "done", detail, path)
        self.status.set(
            f"Done: CRC filled for {result['students']} students" + (f", {len(flagged)} flagged." if flagged else ".")
        )
        message = "The CRC is ready."
        if flagged:
            shown = "\n".join(f"  •  {item}" for item in flagged[:6])
            more = f"\n  ...and {len(flagged) - 6} more (see the log)." if len(flagged) > 6 else ""
            message += (
                f" {len(flagged)} student(s) are missing an assessment, so their letter was left blank. "
                f"Enter I, W, etc. yourself:\n{shown}{more}"
            )
        self._show_next(
            message, (("Open the CRC", lambda: open_path(path)), ("Show in folder", lambda: show_in_folder(path)))
        )

    def _continue_crc(self) -> None:
        self._show_next("")
        self._step_crc()
