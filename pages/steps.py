"""A page whose work runs as numbered steps, each shown as waiting, running, done, waiting for
the user or failed, with an Open button for the file it made, and a box below for what to do
next (a message and a few buttons)."""
from __future__ import annotations

from tkinter import ttk

from pages.base import Page, open_path
from theme import ACCENT, MUTED

# state: (symbol, colour)
LOOK = {
    "waiting": ("○", MUTED),
    "running": ("…", ACCENT),
    "done": ("✓", "#1E7B34"),
    "action": ("!", "#B26A00"),
    "failed": ("✗", "#B00020"),
}


class StepsPage(Page):
    steps: tuple[tuple[str, str, str], ...] = ()  # (key, title, help text)
    accent_buttons: tuple[str, ...] = ("Continue",)  # next-box buttons drawn as the main action

    def build_extra(self) -> ttk.Frame:
        panel = ttk.Frame(self, padding=(22, 10, 22, 0))
        panel.columnconfigure(1, weight=1)
        self.rows: dict[str, dict[str, object]] = {}
        for index, (key, title, help_text) in enumerate(self.steps):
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

        self.next_box = ttk.Frame(panel, padding=(0, 12, 0, 0))
        self.next_box.grid(row=len(self.steps), column=0, columnspan=3, sticky="ew")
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
            style = "Accent.TButton" if text in self.accent_buttons else "TButton"
            ttk.Button(self.next_buttons, text=text, command=command, style=style).grid(
                row=0, column=column, padx=(0, 8)
            )
        if message:
            self.next_box.grid()
        else:
            self.next_box.grid_remove()

    def _reset(self) -> None:
        for key, _title, _help in self.steps:
            self._set_step(key, "waiting")
        self._show_next("")

    def _failed_at(self, key: str) -> None:
        self._set_step(key, "failed", "Stopped here. The reason is in the log below.")
