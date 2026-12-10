"""Folder Auto Fill: copy files into the course folders automatically, by their names."""
from __future__ import annotations

from tkinter import messagebox

from folder_auto_fill_processor import auto_fill_folder_content
from pages.base import Field, Page


class AutoFillPage(Page):
    fields = (
        Field("root", "Folder root", "folder", "Choose folder structure root"),
        Field("source", "Source files folder", "folder", "Choose source folder containing files"),
    )
    button_text = "Auto Fill"
    initial_status = "Choose a folder structure root and a source folder containing files."

    def start(self) -> None:
        root = self.require_folder("root", "Missing folder root", "Please choose a valid folder root.")
        if root is None:
            return
        source = self.require_folder("source", "Missing source folder", "Please choose a valid source folder.")
        if source is None:
            return
        self.run(
            "Auto filling folders...",
            lambda log: auto_fill_folder_content(root, source, log),
            self._done,
            "Auto fill failed.",
            "Auto fill failed",
        )

    def _done(self, result: dict[str, int]) -> None:
        self.status.set(f"Done: copied {result['copied_files']} file(s) into {result['matched_folders']} folder(s).")
        messagebox.showinfo(
            "Auto fill complete",
            f"Copied {result['copied_files']} file(s).\n"
            f"Matched {result['matched_folders']} folder(s).\n"
            f"Scanned {result['source_files']} source file(s).",
        )
