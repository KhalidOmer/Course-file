"""The Course File window: side menu, page area and the startup task chooser.

Each page lives in its own file in pages/; what pages share is in pages/base.py.
"""
from __future__ import annotations

import sys
import tkinter as tk
from tkinter import messagebox, ttk

from pages.auto_fill_page import AutoFillPage
from pages.base import center_dialog
from pages.check_course_file_page import CheckCourseFilePage
from pages.course_documents_page import CourseDocumentsPage
from pages.crc_inspector_page import CrcInspectorPage
from pages.crc_writer_page import CrcWriterPage
from pages.folder_content_page import FolderContentPage
from pages.folder_setup_page import FolderSetupPage
from pages.grades_page import GradesPage
from pages.pdf_tools_page import PdfToolsTab
from pages.prepare_crc_page import PrepareCrcPage
from pages.syllabus_page import SyllabusPage
from pages.wizard_page import WizardPage
from theme import ACCENT, apply_theme, set_window_icon
from version import VERSION


class CourseFileApp(tk.Tk):
    # key: (page class, text in the side menu and tab, description shown above the page).
    # Tab order follows this list.
    PAGES = {
        "wizard": (WizardPage, "Course File Wizard", "Create the course folders, auto-fill known files, then add the rest folder by folder."),
        "folder": (FolderSetupPage, "Folder Setup", "Create the course folder from a ZIP, then upload the files into each folder."),
        "content": (FolderContentPage, "Folder Content", "Go through a course folder and add files to each folder."),
        "auto": (AutoFillPage, "Folder Auto Fill", "Copy files into the course folders automatically, by their names."),
        "check": (CheckCourseFilePage, "Check Course File", "Go through every folder of a course file and list the ones that are still empty."),
        "prepare": (PrepareCrcPage, "Prepare CRC", "Choose the syllabus, the grades and the CRC template once; the three steps then run one after another."),
        "syllabus": (SyllabusPage, "Syllabus Mapping", "Read the syllabus and draft the assessment, weight and LO mapping."),
        "grades": (GradesPage, "Grade Processing", "Turn the LMS grade export into one clean column per assessment."),
        "crc": (CrcInspectorPage, "CRC Inspector", "Report how a CRC workbook is laid out."),
        "writer": (CrcWriterPage, "CRC Writer", "Fill a copy of the CRC workbook with the processed grades."),
        "course": (CourseDocumentsPage, "Course Documents", "Create Word files from a simple Excel workbook."),
        "pdf": (PdfToolsTab, "PDF Tools", "Split graded-work samples into High / Average / Low, or split and combine any PDF."),
    }
    MENU = (
        ("COURSE FILE", ("wizard", "folder", "content", "auto", "check", "pdf")),
        ("CRC", ("prepare",)),
        ("CRC, ONE STEP AT A TIME", ("syllabus", "grades", "crc", "writer")),
        ("OTHER", ("course",)),
    )

    def __init__(self, show_startup_dialog: bool = True) -> None:
        super().__init__()
        self.title(f"Course File {VERSION}")
        self.geometry("1180x720")
        self.minsize(960, 600)
        if sys.platform == "win32":
            try:
                self.state("zoomed")  # open maximised
            except tk.TclError:
                pass
        self._build_ui()
        if show_startup_dialog:
            self.after(250, self._show_startup_task_dialog)

    def _build_ui(self) -> None:
        self.fonts = apply_theme(self)
        set_window_icon(self)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)

        # ---- side menu
        sidebar = ttk.Frame(self, style="Sidebar.TFrame", width=220)
        sidebar.grid(row=0, column=0, sticky="nsw")
        sidebar.grid_propagate(False)
        sidebar.columnconfigure(0, weight=1)
        ttk.Label(sidebar, text="Course File", style="Brand.TLabel").grid(row=0, column=0, sticky="w", padx=22, pady=(24, 0))
        ttk.Label(sidebar, text=f"Course files and CRC  ·  v{VERSION}", style="Tagline.TLabel").grid(
            row=1, column=0, sticky="w", padx=22, pady=(2, 14)
        )
        self._nav_buttons: dict[str, ttk.Button] = {}
        row = 2
        for section, keys in self.MENU:
            ttk.Label(sidebar, text=section, style="Section.TLabel").grid(row=row, column=0, sticky="w", padx=22, pady=(14, 4))
            row += 1
            for key in keys:
                button = ttk.Button(
                    sidebar, text=self.PAGES[key][1], style="Nav.TButton", command=lambda k=key: self.show_page(k)
                )
                button.grid(row=row, column=0, sticky="ew")
                self._nav_buttons[key] = button
                row += 1

        # ---- page area
        main = ttk.Frame(self, padding=(28, 22, 28, 18))
        main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1)
        main.rowconfigure(2, weight=1)
        self.page_title = tk.StringVar()
        self.page_description = tk.StringVar()
        ttk.Label(main, textvariable=self.page_title, style="Title.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(main, textvariable=self.page_description, style="Muted.TLabel").grid(
            row=1, column=0, sticky="w", pady=(2, 10)
        )
        tk.Frame(main, height=2, background=ACCENT).grid(row=1, column=0, sticky="sw", ipadx=24)

        self.tabs = ttk.Notebook(main, style="Pages.TNotebook")
        self.tabs.grid(row=2, column=0, sticky="nsew", pady=(8, 0))
        self.pages: dict[str, ttk.Frame] = {}
        for key, (page_class, title, _description) in self.PAGES.items():
            page = page_class(self.tabs, self)
            self.tabs.add(page, text=title)
            self.pages[key] = page
        self.tabs.bind("<<NotebookTabChanged>>", lambda _e: self._sync_menu())

        pdf = self.pages["pdf"]
        action_buttons = [page.button for page in self.pages.values() if hasattr(page, "button")]
        action_buttons += [pdf.split_button, pdf.general_split_button, pdf.combine_button]
        for button in action_buttons:
            button.configure(style="Accent.TButton")
        self._sync_menu()

    def show_page(self, key: str) -> None:
        self.tabs.select(self.pages[key])

    def _sync_menu(self) -> None:
        """Highlight the menu entry of the page on show and update the page heading."""
        current = self.tabs.select()
        for key, page in self.pages.items():
            active = str(page) == current
            self._nav_buttons[key].configure(style="NavActive.TButton" if active else "Nav.TButton")
            if active:
                self.page_title.set(self.PAGES[key][1])
                self.page_description.set(self.PAGES[key][2])

    def _show_startup_task_dialog(self) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Choose Task")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)

        frame = ttk.Frame(dialog, padding=22)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, text="What do you want to do?", font=("Segoe UI", 14, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(
            frame, text="Choose a workflow to start. You can still use any tab afterward.", wraplength=420
        ).grid(row=1, column=0, sticky="w", pady=(6, 16))
        ttk.Button(frame, text="Prepare CRC", command=lambda: self._choose_startup_task(dialog, "crc")).grid(
            row=2, column=0, sticky="ew", pady=(0, 8)
        )
        ttk.Button(
            frame, text="Prepare All Course Files", command=lambda: self._choose_startup_task(dialog, "course_files")
        ).grid(row=3, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(frame, text="Open Full App", command=dialog.destroy).grid(row=4, column=0, sticky="ew")

        center_dialog(dialog, self)
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def _choose_startup_task(self, dialog: tk.Toplevel, task: str) -> None:
        dialog.destroy()
        if task == "crc":
            self.show_page("prepare")
        elif task == "course_files":
            self.show_page("wizard")
            self.pages["wizard"].status.set(
                "Course files workflow: type the course name, choose ZIP, output folder, and optional source files."
            )
            messagebox.showinfo(
                "Prepare All Course Files",
                "Use the Course File Wizard to create folders, auto-fill recognized files, "
                "and then review folders interactively.",
            )


if __name__ == "__main__":
    CourseFileApp().mainloop()
