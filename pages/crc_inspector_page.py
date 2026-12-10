"""CRC Inspector: report how a CRC workbook is laid out."""
from __future__ import annotations

from tkinter import messagebox

from crc_inspector import inspect_crc_file
from pages.base import EXCEL_FILES, Field, Page


class CrcInspectorPage(Page):
    fields = (
        Field("crc", "CRC workbook", "file", "Choose CRC workbook", tuple(EXCEL_FILES)),
        Field("output", "Output folder", "folder", "Choose CRC inspection output folder"),
    )
    button_text = "Inspect CRC"
    initial_status = "Choose a CRC workbook and output folder."

    def start(self) -> None:
        crc = self.require_file("crc", "Missing CRC workbook", "Please choose a valid CRC workbook.")
        if crc is None:
            return
        output = self.require_output("output")
        if output is None:
            return
        self.run(
            "Inspecting CRC workbook...",
            lambda log: inspect_crc_file(crc, output, log),
            self._done,
            "CRC inspection failed.",
            "CRC inspection failed",
        )

    def _done(self, result: dict[str, object]) -> None:
        self.status.set(f"Done: {result['sheets']} sheets, {result['lo_hits']} LO labels found.")
        messagebox.showinfo("CRC inspection created", f"CRC inspection report created:\n{result['output_path']}")
