"""The course folder name, shared by Folder Setup and the Course File Wizard.

If "MTH100" already exists in the output folder it is never reused: the user is asked for the
semester and academic year, e.g. "MTH100 Fall 2026-27".
"""
from __future__ import annotations

import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import messagebox, ttk

from folder_processor import course_folder_name
from pages.base import center_dialog
from processor import ProcessingError

# Offered in the "course folder already exists" dialog; any other text can be typed.
SEMESTERS = ("Fall", "Winter", "Spring", "Summer")


def check_course_name(course: str) -> bool:
    try:
        course_folder_name(course)
    except ProcessingError as exc:
        messagebox.showerror("Course name", str(exc))
        return False
    return True


def resolve_course_folder(app: tk.Tk, course: str, output: Path) -> str | None:
    """Folder name for the course; if it is taken, ask for the semester and academic year.

    Returns None if the user cancels.
    """
    course = course.strip()
    name = course_folder_name(course)
    if not (output / name).exists():
        return name
    return _ask_semester_year(app, course, output, name)


def choose_course_folder(app: tk.Tk, course: str, output: Path) -> tuple[str, bool] | None:
    """The course folder to build: (folder name, True if it already exists and is continued).

    If "MTH100" is already in the output folder, the user chooses to continue with it (add
    files, check it) or to make a new one named with the semester and academic year.
    Returns None if the user cancels.
    """
    course = course.strip()
    name = course_folder_name(course)
    if not (output / name).exists():
        return name, False
    choice = _ask_continue_or_new(app, name, output)
    if choice == "continue":
        return name, True
    if choice == "new":
        new_name = _ask_semester_year(app, course, output, name)
        return (new_name, False) if new_name else None
    return None


def _ask_continue_or_new(app: tk.Tk, name: str, output: Path) -> str | None:
    dialog = tk.Toplevel(app)
    dialog.title("Course folder already exists")
    dialog.transient(app)
    dialog.grab_set()
    dialog.resizable(False, False)
    frame = ttk.Frame(dialog, padding=20)
    frame.grid(row=0, column=0, sticky="nsew")
    ttk.Label(frame, text=f'"{name}" already exists in {output}.', font=("Segoe UI", 12, "bold"), wraplength=460).grid(
        row=0, column=0, columnspan=3, sticky="w"
    )
    ttk.Label(
        frame,
        text="Continue with it to add files and check it, or make a new course folder for another "
        "semester. Nothing in the existing folder is changed or removed.",
        wraplength=460,
    ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 14))
    result: dict[str, str | None] = {"value": None}

    def pick(value: str) -> None:
        result["value"] = value
        dialog.destroy()

    ttk.Button(frame, text="Cancel", command=dialog.destroy).grid(row=2, column=0, sticky="w")
    ttk.Button(frame, text="New folder for another semester", command=lambda: pick("new")).grid(
        row=2, column=1, padx=(8, 8)
    )
    ttk.Button(frame, text=f"Continue with {name}", style="Accent.TButton", command=lambda: pick("continue")).grid(
        row=2, column=2
    )
    frame.columnconfigure(0, weight=1)
    dialog.bind("<Escape>", lambda _event: dialog.destroy())
    center_dialog(dialog, app)
    app.wait_window(dialog)
    return result["value"]


def _ask_semester_year(app: tk.Tk, course: str, output: Path, taken: str) -> str | None:
    dialog = tk.Toplevel(app)
    dialog.title("Course folder already exists")
    dialog.transient(app)
    dialog.grab_set()
    dialog.resizable(False, False)
    frame = ttk.Frame(dialog, padding=20)
    frame.grid(row=0, column=0, sticky="nsew")

    ttk.Label(
        frame,
        text=f'"{taken}" already exists in the output folder.',
        font=("Segoe UI", 12, "bold"),
        wraplength=440,
    ).grid(row=0, column=0, columnspan=2, sticky="w")
    ttk.Label(
        frame,
        text="It will be left as it is. Choose the semester and academic year to add to the new folder's name.",
        wraplength=440,
    ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 12))

    today = date.today()
    start = today.year if today.month >= 8 else today.year - 1
    years = [f"{year}-{(year + 1) % 100:02d}" for year in (start + 1, start, start - 1)]
    semester = tk.StringVar()
    academic_year = tk.StringVar(value=years[1])

    ttk.Label(frame, text="Semester").grid(row=2, column=0, sticky="w", padx=(0, 12), pady=3)
    semester_box = ttk.Combobox(frame, textvariable=semester, values=SEMESTERS, width=18)
    semester_box.grid(row=2, column=1, sticky="w", pady=3)
    ttk.Label(frame, text="Academic year").grid(row=3, column=0, sticky="w", padx=(0, 12), pady=3)
    ttk.Combobox(frame, textvariable=academic_year, values=years, width=18).grid(row=3, column=1, sticky="w", pady=3)

    preview = ttk.Label(frame, wraplength=440)
    preview.grid(row=4, column=0, columnspan=2, sticky="w", pady=(12, 0))

    buttons = ttk.Frame(frame)
    buttons.grid(row=5, column=0, columnspan=2, sticky="e", pady=(14, 0))
    ttk.Button(buttons, text="Cancel", command=dialog.destroy).grid(row=0, column=0, padx=(0, 8))
    create_button = ttk.Button(buttons, text="Create Folder")
    create_button.grid(row=0, column=1)

    state: dict[str, str | None] = {"candidate": None, "value": None}

    def refresh(*_args: object) -> None:
        state["candidate"] = None
        create_button.state(["disabled"])
        if not semester.get().strip() or not academic_year.get().strip():
            preview.configure(text="Choose the semester and academic year.", foreground="")
            return
        try:
            name = course_folder_name(course, semester.get(), academic_year.get())
        except ProcessingError as exc:
            preview.configure(text=str(exc), foreground="#B00020")
            return
        if (output / name).exists():
            preview.configure(
                text=f'"{name}" also exists. Choose another semester or academic year.', foreground="#B00020"
            )
            return
        state["candidate"] = name
        preview.configure(text=f"New folder: {name}", foreground="")
        create_button.state(["!disabled"])

    def accept(*_args: object) -> None:
        if state["candidate"]:
            state["value"] = state["candidate"]
            dialog.destroy()

    create_button.configure(command=accept)
    semester.trace_add("write", refresh)
    academic_year.trace_add("write", refresh)
    dialog.bind("<Return>", accept)
    dialog.bind("<Escape>", lambda _event: dialog.destroy())
    refresh()
    semester_box.focus_set()

    center_dialog(dialog, app)
    app.wait_window(dialog)
    return state["value"]
