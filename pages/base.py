"""What every page has: a form of fields, a log, a status line and one action button.

A page lists its fields and implements start(); run() does the rest (disable the button, clear
the log, run the work in the background, then report success or the error).
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
import tkinter as tk
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from processor import ProcessingError

EXCEL_FILES = [("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
WORD_FILES = [("Word files", "*.docx"), ("All files", "*.*")]
ZIP_FILES = [("ZIP files", "*.zip"), ("All files", "*.*")]


@dataclass(frozen=True)
class Field:
    name: str  # key in page.vars
    label: str
    browse: str | None = None  # "file", "folder" or None (typed only)
    title: str = ""  # title of the file or folder picker
    filetypes: tuple = ()
    hint: str = ""  # grey text shown instead of a Browse button


class Page(ttk.Frame):
    fields: tuple[Field, ...] = ()
    button_text = ""
    initial_status = ""
    form_top = 14  # space above the form
    field_gap = 12  # space between fields
    log_height = 12

    def __init__(self, parent: tk.Widget, app: tk.Tk) -> None:
        super().__init__(parent)
        self.app = app
        self.vars = {field.name: tk.StringVar() for field in self.fields}
        self.status = tk.StringVar(value=self.initial_status)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        form = ttk.Frame(self, padding=(22, self.form_top, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)
        for row, field in enumerate(self.fields):
            pady = (0 if row == 0 else self.field_gap, 0)
            ttk.Label(form, text=field.label).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=pady)
            ttk.Entry(form, textvariable=self.vars[field.name]).grid(row=row, column=1, sticky="ew", pady=pady)
            if field.browse:
                ttk.Button(form, text="Browse", command=lambda f=field: self._browse(f)).grid(
                    row=row, column=2, padx=(10, 0), pady=pady
                )
            elif field.hint:
                ttk.Label(form, text=field.hint, foreground="#666666").grid(
                    row=row, column=2, sticky="w", padx=(10, 0), pady=pady
                )

        extra = self.build_extra()
        if extra is not None:
            extra.grid(row=1, column=0, sticky="ew")

        body = ttk.Frame(self, padding=(22, 12, 22, 12))
        body.grid(row=2, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        self.log_box = tk.Text(body, height=self.log_height, wrap="word", state="disabled")
        self.log_box.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(body, command=self.log_box.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_box.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(self, padding=(22, 4, 22, 18))
        actions.grid(row=3, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)
        ttk.Label(actions, textvariable=self.status).grid(row=0, column=0, sticky="w")
        self.button = ttk.Button(actions, text=self.button_text, command=self.start)
        self.button.grid(row=0, column=1, sticky="e")

    # ------------------------------------------------------------------ to implement

    def start(self) -> None:
        raise NotImplementedError

    def build_extra(self) -> ttk.Frame | None:
        """Optional part between the form and the log."""
        return None

    # ------------------------------------------------------------------ fields

    def _browse(self, field: Field) -> None:
        if field.browse == "folder":
            path = filedialog.askdirectory(title=field.title)
        else:
            path = filedialog.askopenfilename(title=field.title, filetypes=list(field.filetypes))
        if path:
            self.vars[field.name].set(path)

    def optional_path(self, name: str) -> Path | None:
        text = self.vars[name].get().strip()
        return Path(text) if text else None

    def require_file(self, name: str, title: str, message: str) -> Path | None:
        path = self.optional_path(name)
        if path is None or not path.is_file():
            messagebox.showerror(title, message)
            return None
        return path

    def require_folder(self, name: str, title: str, message: str) -> Path | None:
        path = self.optional_path(name)
        if path is None or not path.is_dir():
            messagebox.showerror(title, message)
            return None
        return path

    def require_output(self, name: str) -> Path | None:
        path = self.optional_path(name)
        if path is None:
            messagebox.showerror("Missing output folder", "Please choose an output folder.")
        return path

    # ------------------------------------------------------------------ log

    def log(self, message: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", message + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def log_from_thread(self, message: str) -> None:
        self.after(0, self.log, message)

    def clear_log(self) -> None:
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    # ------------------------------------------------------------------ running

    def run(
        self,
        working_status: str,
        work: Callable[[Callable[[str], None]], object],
        on_done: Callable[[object], None],
        failed_status: str,
        error_title: str,
        clear: bool = True,
        on_failed: Callable[[], None] | None = None,
    ) -> None:
        """Run work(log) in the background; then on_done(result), or show the error."""
        self.button.configure(state="disabled")
        if clear:
            self.clear_log()
        self.status.set(working_status)

        def target() -> None:
            try:
                result = work(self.log_from_thread)
            except ProcessingError as exc:
                self.after(0, self._failed, str(exc), failed_status, error_title, on_failed)
            except Exception as exc:
                self.after(0, self._failed, f"Unexpected error: {exc}", failed_status, error_title, on_failed)
            else:
                self.after(0, self._succeeded, on_done, result)

        threading.Thread(target=target, daemon=True).start()

    def _succeeded(self, on_done: Callable[[object], None], result: object) -> None:
        self.button.configure(state="normal")
        on_done(result)

    def _failed(
        self, message: str, failed_status: str, error_title: str, on_failed: Callable[[], None] | None = None
    ) -> None:
        self.button.configure(state="normal")
        self.status.set(failed_status)
        self.log(message)
        if on_failed:
            on_failed()
        messagebox.showerror(error_title, message)


def center_dialog(dialog: tk.Toplevel, over: tk.Misc) -> None:
    dialog.update_idletasks()
    x = over.winfo_rootx() + (over.winfo_width() - dialog.winfo_width()) // 2
    y = over.winfo_rooty() + (over.winfo_height() - dialog.winfo_height()) // 2
    dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")


def open_path(path: str | Path) -> None:
    """Open a file or folder with its usual program (Excel for .xlsx)."""
    if sys.platform == "win32":
        os.startfile(str(path))  # noqa: S606 - the user's own output file
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])


def show_in_folder(path: str | Path) -> None:
    """Open the folder that holds the file, with the file selected."""
    if sys.platform == "win32":
        subprocess.Popen(f'explorer /select,"{Path(path)}"')
    else:
        open_path(Path(path).parent)
