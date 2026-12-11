"""Check Course File: go through every folder of a course file and list the empty ones.

From the report the user can open an empty folder or add files to it straight away; the
check then runs again.
"""
from __future__ import annotations

import re
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from folder_content_processor import check_course_file, copy_files_to_folder
from pages.base import Field, Page, open_path
from theme import ACCENT, BORDER, MUTED


class CheckCourseFilePage(Page):
    fields = (Field("root", "Course folder", "folder", "Choose the course folder to check, e.g. MTH100"),)
    button_text = "Check"
    initial_status = "Choose a course folder, then press Check."
    log_height = 6

    def build_extra(self) -> ttk.Frame:
        panel = ttk.Frame(self, padding=(22, 8, 22, 0))
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(2, weight=1)

        self.summary = ttk.Label(panel, font=("Segoe UI", 13, "bold"))
        self.summary.grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Style(self).configure(
            "Check.Horizontal.TProgressbar", background=ACCENT, troughcolor=BORDER, bordercolor=BORDER, thickness=10
        )
        self.progress = ttk.Progressbar(panel, maximum=1, value=0, style="Check.Horizontal.TProgressbar")
        self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(6, 10))

        self.table = ttk.Treeview(panel, columns=("section",), height=9, selectmode="browse")
        self.table.heading("#0", text="Empty folder")
        self.table.heading("section", text="Section")
        self.table.column("#0", width=430, stretch=True)
        self.table.column("section", width=260, stretch=True)
        self.table.grid(row=2, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(panel, command=self.table.yview)
        scrollbar.grid(row=2, column=1, sticky="ns")
        self.table.configure(yscrollcommand=scrollbar.set)
        self.table.bind("<Double-1>", lambda _event: self._open_selected())
        self.table.bind("<<TreeviewSelect>>", lambda _event: self._sync_buttons())

        actions = ttk.Frame(panel)
        actions.grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))
        self.add_button = ttk.Button(actions, text="Add files to this folder", command=self._add_files)
        self.add_button.grid(row=0, column=0, padx=(0, 8))
        self.open_button = ttk.Button(actions, text="Open folder", command=self._open_selected)
        self.open_button.grid(row=0, column=1)
        ttk.Label(actions, text="Double-click a folder to open it.", foreground=MUTED).grid(
            row=0, column=2, padx=(12, 0)
        )

        self.root_checked: Path | None = None
        self.empty: list[Path] = []
        self._show(None)
        return panel

    # ------------------------------------------------------------------ running

    def start(self) -> None:
        root = self.require_folder("root", "Missing course folder", "Please choose the course folder to check.")
        if root is None:
            return
        self.run(
            "Checking folders...",
            lambda log: check_course_file(root, log),
            self._done,
            "Check failed.",
            "Check failed",
        )

    def check(self, root: Path) -> None:
        """Check a course folder (used after Folder Content has gone through it)."""
        self.vars["root"].set(str(root))
        self.app.show_page("check")
        self.start()

    def _done(self, result: dict[str, object]) -> None:
        self._show(result)
        empty = len(result["empty"])
        self.status.set(
            "Complete: every folder has at least one file." if not empty
            else f"{empty} folder(s) still empty. Add files, then press Check again."
        )

    # ------------------------------------------------------------------ report

    def _show(self, result: dict[str, object] | None) -> None:
        self.table.delete(*self.table.get_children())
        if result is None:
            self.root_checked, self.empty = None, []
            self.summary.configure(text="Not checked yet", foreground=MUTED)
            self.progress.configure(value=0)
            self._sync_buttons()
            return
        root = Path(str(result["root"]))
        folders = list(result["folders"])
        self.root_checked, self.empty = root, list(result["empty"])
        done = len(folders) - len(self.empty)
        self.progress.configure(maximum=max(len(folders), 1), value=done)
        if not self.empty:
            self.summary.configure(text=f"✓ Complete: all {len(folders)} folders have files", foreground="#1E7B34")
        else:
            self.summary.configure(
                text=f"{done} of {len(folders)} folders have files: {len(self.empty)} still empty",
                foreground="#B26A00",
            )
        for folder in self.empty:
            relative = folder.relative_to(root) if folder != root else Path(root.name)
            parts = relative.parts
            section = next((part for part in parts if re.match(r"^[a-z]\.\s", part, re.IGNORECASE)), "")
            self.table.insert("", "end", iid=str(folder), text=str(relative), values=(section or parts[0],))
        if self.empty:
            first = str(self.empty[0])
            self.table.selection_set(first)
            self.table.focus(first)
        self._sync_buttons()

    def _selected(self) -> Path | None:
        selection = self.table.selection()
        return Path(selection[0]) if selection else None

    def _sync_buttons(self) -> None:
        state = ["!disabled"] if self._selected() else ["disabled"]
        self.add_button.state(state)
        self.open_button.state(state)

    def _open_selected(self) -> None:
        folder = self._selected()
        if folder is not None:
            open_path(folder)

    def _add_files(self) -> None:
        folder = self._selected()
        if folder is None or self.root_checked is None:
            return
        relative = folder.relative_to(self.root_checked)
        files = filedialog.askopenfilenames(
            parent=self.app, title=f"Add files to: {relative}", filetypes=[("All files", "*.*")]
        )
        if not files:
            return
        try:
            copied = copy_files_to_folder(tuple(files), folder)
        except Exception as exc:  # e.g. no permission; there is no console to show it
            messagebox.showerror("Could not add files", str(exc))
            return
        self.log(f"Added {len(copied)} file(s) to {relative}.")
        self.start()
