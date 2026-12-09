"""Colours, fonts and widget styles for the Course File app (Tkinter / ttk)."""

from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import font as tkfont
from tkinter import ttk

ASSETS = Path(__file__).resolve().parent / "assets"

# Palette
SIDEBAR = "#16324F"
SIDEBAR_HOVER = "#1F4468"
SIDEBAR_ACTIVE = "#2A5A86"
SIDEBAR_TEXT = "#D6E2EE"
SIDEBAR_MUTED = "#8FA8C0"
BACKGROUND = "#F3F6F9"
SURFACE = "#FFFFFF"
BORDER = "#D5DDE5"
TEXT = "#1E2A36"
MUTED = "#5F6F7F"
ACCENT = "#0F7B8A"
ACCENT_HOVER = "#0C6773"
ACCENT_PRESSED = "#0A5660"
DISABLED = "#A9B6C2"


def _family(root: tk.Misc) -> str:
    available = set(tkfont.families(root))
    for name in ("Segoe UI", "Helvetica Neue", "Inter", "DejaVu Sans", "Helvetica"):
        if name in available:
            return name
    return tkfont.nametofont("TkDefaultFont").actual("family")


def _mono(root: tk.Misc) -> str:
    available = set(tkfont.families(root))
    for name in ("Consolas", "Cascadia Mono", "DejaVu Sans Mono", "Courier New"):
        if name in available:
            return name
    return "TkFixedFont"


def apply_theme(root: tk.Tk) -> dict[str, tuple]:
    """Style every ttk widget and return the fonts used by the app."""
    family = _family(root)
    mono = _mono(root)
    fonts = {
        "body": (family, 10),
        "small": (family, 9),
        "bold": (family, 10, "bold"),
        "title": (family, 17, "bold"),
        "brand": (family, 16, "bold"),
        "section": (family, 8, "bold"),
        "log": (mono, 9),
    }
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        try:
            tkfont.nametofont(name).configure(family=family, size=10)
        except tk.TclError:
            pass

    root.configure(background=BACKGROUND)
    # Plain Tk widgets (logs, lists, pop-up lists of comboboxes)
    for widget in ("Text", "Listbox"):
        root.option_add(f"*{widget}.background", SURFACE)
        root.option_add(f"*{widget}.foreground", TEXT)
        root.option_add(f"*{widget}.relief", "flat")
        root.option_add(f"*{widget}.borderWidth", 0)
        root.option_add(f"*{widget}.highlightThickness", 1)
        root.option_add(f"*{widget}.highlightBackground", BORDER)
        root.option_add(f"*{widget}.highlightColor", ACCENT)
        root.option_add(f"*{widget}.selectBackground", ACCENT)
        root.option_add(f"*{widget}.selectForeground", "#FFFFFF")
    root.option_add("*Text.font", fonts["log"])
    root.option_add("*Text.padX", 8)
    root.option_add("*Text.padY", 6)
    root.option_add("*Listbox.font", fonts["body"])
    root.option_add("*TCombobox*Listbox.font", fonts["body"])
    root.option_add("*TCombobox*Listbox.highlightThickness", 0)

    style = ttk.Style(root)
    style.theme_use("clam")  # the only built-in theme that takes custom colours everywhere

    style.configure(
        ".",
        background=BACKGROUND,
        foreground=TEXT,
        font=fonts["body"],
        bordercolor=BORDER,
        lightcolor=BACKGROUND,
        darkcolor=BACKGROUND,
        troughcolor=BACKGROUND,
        focuscolor=ACCENT,
        selectbackground=ACCENT,
        selectforeground="#FFFFFF",
        insertcolor=TEXT,
    )
    style.configure("TFrame", background=BACKGROUND)
    style.configure("TLabel", background=BACKGROUND, foreground=TEXT)
    style.configure("Muted.TLabel", foreground=MUTED)
    style.configure("Title.TLabel", font=fonts["title"])
    style.configure("TSeparator", background=BORDER)

    # Buttons
    style.configure(
        "TButton",
        background=SURFACE,
        foreground=TEXT,
        bordercolor=BORDER,
        lightcolor=SURFACE,
        darkcolor=SURFACE,
        padding=(12, 5),
        relief="flat",
    )
    style.map(
        "TButton",
        background=[("disabled", BACKGROUND), ("pressed", "#E3EAF0"), ("active", "#EEF3F7")],
        foreground=[("disabled", DISABLED)],
        bordercolor=[("focus", ACCENT), ("active", "#B9C6D2")],
        lightcolor=[("pressed", "#E3EAF0"), ("active", "#EEF3F7")],
        darkcolor=[("pressed", "#E3EAF0"), ("active", "#EEF3F7")],
    )
    style.configure(
        "Accent.TButton",
        background=ACCENT,
        foreground="#FFFFFF",
        bordercolor=ACCENT,
        lightcolor=ACCENT,
        darkcolor=ACCENT,
        font=fonts["bold"],
        padding=(18, 7),
    )
    style.map(
        "Accent.TButton",
        background=[("disabled", DISABLED), ("pressed", ACCENT_PRESSED), ("active", ACCENT_HOVER)],
        foreground=[("disabled", "#F4F6F8")],
        bordercolor=[("disabled", DISABLED), ("pressed", ACCENT_PRESSED), ("active", ACCENT_HOVER)],
        lightcolor=[("disabled", DISABLED), ("pressed", ACCENT_PRESSED), ("active", ACCENT_HOVER)],
        darkcolor=[("disabled", DISABLED), ("pressed", ACCENT_PRESSED), ("active", ACCENT_HOVER)],
    )

    # Inputs
    for widget in ("TEntry", "TCombobox"):
        style.configure(
            widget,
            fieldbackground=SURFACE,
            background=SURFACE,
            foreground=TEXT,
            bordercolor=BORDER,
            lightcolor=SURFACE,
            darkcolor=SURFACE,
            padding=(6, 4),
            arrowcolor=MUTED,
        )
        style.map(
            widget,
            bordercolor=[("focus", ACCENT)],
            lightcolor=[("focus", ACCENT)],
            fieldbackground=[("disabled", BACKGROUND), ("readonly", SURFACE)],
            foreground=[("disabled", DISABLED)],
        )
    style.configure("TRadiobutton", background=BACKGROUND, indicatorcolor=SURFACE)
    style.map("TRadiobutton", indicatorcolor=[("selected", ACCENT)], background=[("active", BACKGROUND)])

    style.configure(
        "Vertical.TScrollbar",
        background="#DCE3EA",
        troughcolor=BACKGROUND,
        bordercolor=BACKGROUND,
        lightcolor="#DCE3EA",
        darkcolor="#DCE3EA",
        arrowcolor=MUTED,
        gripcount=0,
    )

    # Notebooks: the main one has no tab strip (the sidebar replaces it); others look like pills
    style.configure("TNotebook", background=BACKGROUND, bordercolor=BORDER, tabmargins=(0, 0, 0, 0))
    style.configure(
        "TNotebook.Tab",
        background=BACKGROUND,
        foreground=MUTED,
        bordercolor=BORDER,
        lightcolor=BACKGROUND,
        padding=(14, 6),
        font=fonts["bold"],
    )
    style.map(
        "TNotebook.Tab",
        background=[("selected", SURFACE), ("active", "#E9EEF3")],
        foreground=[("selected", ACCENT)],
        lightcolor=[("selected", SURFACE)],
    )
    style.configure(
        "Pages.TNotebook", background=BACKGROUND, borderwidth=0, padding=0,
        bordercolor=BACKGROUND, lightcolor=BACKGROUND, darkcolor=BACKGROUND,
    )
    style.layout("Pages.TNotebook.Tab", [])
    style.layout("Pages.TNotebook", [("Notebook.client", {"sticky": "nswe"})])

    # Sidebar
    style.configure("Sidebar.TFrame", background=SIDEBAR)
    style.configure("Brand.TLabel", background=SIDEBAR, foreground="#FFFFFF", font=fonts["brand"])
    style.configure("Tagline.TLabel", background=SIDEBAR, foreground=SIDEBAR_MUTED, font=fonts["small"])
    style.configure("Section.TLabel", background=SIDEBAR, foreground=SIDEBAR_MUTED, font=fonts["section"])
    for name, colour in (("Nav.TButton", SIDEBAR), ("NavActive.TButton", SIDEBAR_ACTIVE)):
        style.configure(
            name,
            background=colour,
            foreground="#FFFFFF" if "Active" in name else SIDEBAR_TEXT,
            bordercolor=colour,
            lightcolor=colour,
            darkcolor=colour,
            focuscolor=colour,
            anchor="w",
            padding=(22, 8),
            font=fonts["bold"] if "Active" in name else fonts["body"],
            relief="flat",
        )
        hover = SIDEBAR_ACTIVE if "Active" in name else SIDEBAR_HOVER
        style.map(
            name,
            background=[("pressed", SIDEBAR_ACTIVE), ("active", hover)],
            bordercolor=[("active", hover)],
            lightcolor=[("active", hover)],
            darkcolor=[("active", hover)],
            foreground=[("active", "#FFFFFF")],
        )
    return fonts


def set_window_icon(root: tk.Tk) -> None:
    """Window and taskbar icon (Windows shows the app's own icon, not Python's)."""
    if sys.platform == "win32":
        try:
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CourseFile.App")
        except Exception:
            pass
        ico = ASSETS / "course_file.ico"
        if ico.is_file():
            try:
                root.iconbitmap(default=str(ico))
                return
            except tk.TclError:
                pass
    png = ASSETS / "course_file.png"
    if png.is_file():
        try:
            image = tk.PhotoImage(file=str(png))
            root.iconphoto(True, image)
            root._icon_image = image  # keep a reference
        except tk.TclError:
            pass
