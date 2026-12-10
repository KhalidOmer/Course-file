"""CRC Writer: fill a copy of the CRC workbook with the processed grades."""
from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from crc_writer import crc_needs_manual_scores, grade_key_letters, template_counted_letters, write_crc_file
from pages.base import EXCEL_FILES, WORD_FILES, Field, Page, center_dialog
from processor import ProcessingError


class CrcWriterPage(Page):
    fields = (
        Field("grades", "Processed grades", "file", "Choose processed grades workbook", tuple(EXCEL_FILES)),
        Field("mapping", "Syllabus mapping", "file", "Choose syllabus mapping workbook", tuple(EXCEL_FILES)),
        Field("crc", "CRC workbook", "file", "Choose CRC workbook", tuple(EXCEL_FILES)),
        Field("manual", "Manual scores", "file", "Choose manual scores workbook, if already created", tuple(EXCEL_FILES)),
        Field("syllabus", "Syllabus DOCX", "file", "Choose syllabus DOCX for grading key", tuple(WORD_FILES)),
        Field("output", "Output folder", "folder", "Choose CRC writer output folder"),
    )
    button_text = "Write CRC"
    initial_status = "Choose processed grades, mapping, CRC workbook, and output folder."
    field_gap = 10
    log_height = 10

    def start(self) -> None:
        grades = self.require_file("grades", "Missing grades", "Please choose a valid processed grades workbook.")
        if grades is None:
            return
        mapping = self.require_file("mapping", "Missing mapping", "Please choose a valid syllabus mapping workbook.")
        if mapping is None:
            return
        crc = self.require_file("crc", "Missing CRC workbook", "Please choose a valid CRC workbook.")
        if crc is None:
            return
        manual = self.optional_path("manual")
        if manual and not manual.is_file():
            messagebox.showerror("Missing manual scores", "Please choose a valid manual scores workbook.")
            return
        syllabus = self.optional_path("syllabus")
        if syllabus and not syllabus.is_file():
            messagebox.showerror("Missing syllabus", "Please choose a valid syllabus DOCX.")
            return
        output = self.require_output("output")
        if output is None:
            return

        letter_map = choose_letters(self, crc, syllabus, manual)
        if letter_map is None:
            return

        self.run(
            "Writing CRC workflow...",
            lambda log: write_crc_file(grades, mapping, crc, output, manual, syllabus, log, letter_map),
            self._done,
            "CRC writer failed.",
            "CRC writer failed",
        )

    def ask_letter_map(
        self, syllabus_letters: list[tuple[str, str]], template_letters: list[str]
    ) -> dict[str, str] | None:
        return ask_letter_map(self.app, syllabus_letters, template_letters)

    def _done(self, result: dict[str, object]) -> None:
        if result["manual_required"]:
            self.status.set(f"Manual scores needed for {result['manual_targets']} target columns.")
            messagebox.showinfo(
                "Manual scores needed",
                "A manual-entry workbook was created. Fill it, then run this tab again "
                f"with that file selected:\n{result['output_path']}",
            )
            return
        flagged = list(result.get("flagged") or [])
        self.status.set(
            f"Done: filled CRC for {result['students']} students" + (f", {len(flagged)} flagged." if flagged else ".")
        )
        message = f"Filled CRC workbook created:\n{result['output_path']}"
        if flagged:
            shown = "\n".join(flagged[:10])
            more = f"\n...and {len(flagged) - 10} more (see log)." if len(flagged) > 10 else ""
            message += (
                "\n\nThese students are missing an assessment, so their letter was left "
                f"blank. Enter I, W, etc. yourself:\n{shown}{more}"
            )
        messagebox.showinfo("CRC workbook created", message)


def choose_letters(page: Page, crc: Path, syllabus: Path | None, manual: Path | None) -> dict[str, str] | None:
    """The letter map for this run: asked only when the syllabus has a grading key and letters
    will be written now. Returns None if the user cancelled or something failed (already shown)."""
    if not syllabus:
        return {}
    try:
        will_write_letters = manual is not None or not crc_needs_manual_scores(crc)
        if not will_write_letters:
            return {}
        choice = page.ask_letter_map(grade_key_letters(syllabus), template_counted_letters(crc))
    except ProcessingError as exc:
        messagebox.showerror("CRC writer failed", str(exc))
        return None
    except Exception as exc:  # e.g. a damaged .docx; there is no console to show it
        messagebox.showerror("CRC writer failed", f"Unexpected error: {exc}")
        return None
    if choice is None:
        page.status.set("Cancelled.")
    return choice


def ask_letter_map(
    app: tk.Tk, syllabus_letters: list[tuple[str, str]], template_letters: list[str]
) -> dict[str, str] | None:
    """Ask which letter to write for each syllabus grade, showing what the template counts.

    Returns {syllabus letter: letter to write}, or None if the user cancels.
    """
    if not syllabus_letters:
        return {}

    dialog = tk.Toplevel(app)
    dialog.title("Letters for this course")
    dialog.transient(app)
    dialog.grab_set()
    dialog.resizable(False, False)
    frame = ttk.Frame(dialog, padding=20)
    frame.grid(row=0, column=0, sticky="nsew")

    counted = ", ".join(template_letters) if template_letters else "none found"
    ttk.Label(
        frame, text="Which letter should be written in the CRC Letter column?", font=("Segoe UI", 12, "bold")
    ).grid(row=0, column=0, columnspan=3, sticky="w")
    ttk.Label(frame, text=f"The CRC template's grade count looks for: {counted}", wraplength=440).grid(
        row=1, column=0, columnspan=3, sticky="w", pady=(6, 12)
    )

    variables: dict[str, tk.StringVar] = {}
    for index, (letter, description) in enumerate(syllabus_letters, start=2):
        ttk.Label(frame, text=f"Syllabus: {letter}  ({description})").grid(
            row=index, column=0, sticky="w", padx=(0, 12), pady=3
        )
        variable = tk.StringVar(value=letter)
        options = [letter] + [item for item in template_letters if item != letter]
        ttk.Combobox(frame, textvariable=variable, values=options, width=8).grid(
            row=index, column=1, sticky="w", pady=3
        )
        if template_letters and letter not in template_letters:
            ttk.Label(frame, text="not counted by the template", foreground="#B00020").grid(
                row=index, column=2, sticky="w", padx=(10, 0)
            )
        variables[letter] = variable

    result: dict[str, dict[str, str] | None] = {"value": None}

    def accept() -> None:
        result["value"] = {letter: (variable.get().strip() or letter) for letter, variable in variables.items()}
        dialog.destroy()

    buttons = ttk.Frame(frame)
    buttons.grid(row=len(syllabus_letters) + 2, column=0, columnspan=3, sticky="e", pady=(14, 0))
    ttk.Button(buttons, text="Cancel", command=dialog.destroy).grid(row=0, column=0, padx=(0, 8))
    ttk.Button(buttons, text="Write CRC", command=accept).grid(row=0, column=1)

    center_dialog(dialog, app)
    app.wait_window(dialog)
    return result["value"]
