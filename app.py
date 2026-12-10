from __future__ import annotations

import sys
import threading
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from crc_inspector import inspect_crc_file
from crc_writer import (
    crc_needs_manual_scores,
    grade_key_letters,
    template_counted_letters,
    write_crc_file,
)
from folder_auto_fill_processor import auto_fill_folder_content
from folder_content_processor import copy_files_to_folder, list_leaf_folders
from folder_processor import (
    CourseFolderExistsError,
    course_folder_name,
    create_folder_structure_from_zip,
)
from grades_processor import process_grades_file
from pdf_tab import PdfToolsTab
from processor import ProcessingError, process_course_file
from syllabus_processor import process_syllabus_file
from theme import ACCENT, apply_theme, set_window_icon


# Offered in the "course folder already exists" dialog; any other text can be typed.
SEMESTERS = ("Fall", "Winter", "Spring", "Summer")


class CourseFileApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Course File")
        self.geometry("1180x720")
        self.minsize(960, 600)
        if sys.platform == "win32":
            try:
                self.state("zoomed")  # open maximised
            except tk.TclError:
                pass

        self.excel_path = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.status_text = tk.StringVar(value="Choose an Excel file and an output folder.")
        self.zip_path = tk.StringVar()
        self.folder_output_dir = tk.StringVar()
        self.folder_course_name = tk.StringVar()
        self.folder_status_text = tk.StringVar(
            value="Type the course name, then choose a ZIP file and output folder."
        )
        self.content_root_dir = tk.StringVar()
        self.content_status_text = tk.StringVar(
            value="Choose a folder structure root, then start the guided content prompts."
        )
        self.auto_root_dir = tk.StringVar()
        self.auto_source_dir = tk.StringVar()
        self.auto_status_text = tk.StringVar(
            value="Choose a folder structure root and a source folder containing files."
        )
        self.wizard_course_name = tk.StringVar()
        self.wizard_zip_path = tk.StringVar()
        self.wizard_output_dir = tk.StringVar()
        self.wizard_source_dir = tk.StringVar()
        self.wizard_status_text = tk.StringVar(
            value="Type the course name, choose a ZIP, output folder, and optional source files folder."
        )
        self.grades_path = tk.StringVar()
        self.grades_mapping_path = tk.StringVar()
        self.grades_output_dir = tk.StringVar()
        self.grades_status_text = tk.StringVar(value="Choose a grades workbook and output folder.")
        self.syllabus_path = tk.StringVar()
        self.syllabus_output_dir = tk.StringVar()
        self.syllabus_status_text = tk.StringVar(
            value="Choose a DOCX syllabus and output folder."
        )
        self.crc_path = tk.StringVar()
        self.crc_output_dir = tk.StringVar()
        self.crc_status_text = tk.StringVar(value="Choose a CRC workbook and output folder.")
        self.writer_grades_path = tk.StringVar()
        self.writer_mapping_path = tk.StringVar()
        self.writer_crc_path = tk.StringVar()
        self.writer_manual_path = tk.StringVar()
        self.writer_syllabus_path = tk.StringVar()
        self.writer_output_dir = tk.StringVar()
        self.writer_status_text = tk.StringVar(
            value="Choose processed grades, mapping, CRC workbook, and output folder."
        )

        self._build_ui()
        self.after(250, self._show_startup_task_dialog)

    # (text in the side menu, description shown above the page)
    PAGES = {
        "wizard": ("Course File Wizard", "Create the course folders, auto-fill known files, then add the rest folder by folder."),
        "folder": ("Folder Setup", "Create the course folder from a ZIP, then upload the files into each folder."),
        "content": ("Folder Content", "Go through a course folder and add files to each folder."),
        "auto": ("Folder Auto Fill", "Copy files into the course folders automatically, by their names."),
        "pdf": ("PDF Tools", "Split graded-work samples into High / Average / Low, or split and combine any PDF."),
        "syllabus": ("Syllabus Mapping", "Read the syllabus and draft the assessment, weight and LO mapping."),
        "grades": ("Grade Processing", "Turn the LMS grade export into one clean column per assessment."),
        "crc": ("CRC Inspector", "Report how a CRC workbook is laid out."),
        "writer": ("CRC Writer", "Fill a copy of the CRC workbook with the processed grades."),
        "course": ("Course Documents", "Create Word files from a simple Excel workbook."),
    }
    MENU = (
        ("COURSE FILE", ("wizard", "folder", "content", "auto", "pdf")),
        ("CRC", ("syllabus", "grades", "crc", "writer")),
        ("OTHER", ("course",)),
    )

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
        ttk.Label(sidebar, text="Course File", style="Brand.TLabel").grid(
            row=0, column=0, sticky="w", padx=22, pady=(24, 0)
        )
        ttk.Label(sidebar, text="Course files and CRC", style="Tagline.TLabel").grid(
            row=1, column=0, sticky="w", padx=22, pady=(2, 14)
        )
        self._nav_buttons: dict[str, ttk.Button] = {}
        row = 2
        for section, keys in self.MENU:
            ttk.Label(sidebar, text=section, style="Section.TLabel").grid(
                row=row, column=0, sticky="w", padx=22, pady=(14, 4)
            )
            row += 1
            for key in keys:
                button = ttk.Button(
                    sidebar, text=self.PAGES[key][0], style="Nav.TButton",
                    command=lambda k=key: self.tabs.select(self._page_frames[k]),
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

        wizard_tab = ttk.Frame(self.tabs)
        folder_tab = ttk.Frame(self.tabs)
        content_tab = ttk.Frame(self.tabs)
        auto_tab = ttk.Frame(self.tabs)
        course_tab = ttk.Frame(self.tabs)
        grades_tab = ttk.Frame(self.tabs)
        syllabus_tab = ttk.Frame(self.tabs)
        crc_tab = ttk.Frame(self.tabs)
        writer_tab = ttk.Frame(self.tabs)
        # The order matters: other code selects pages by number (0 wizard, 2 content, 4 syllabus).
        self.tabs.add(wizard_tab, text="Course File Wizard")
        self.tabs.add(folder_tab, text="Folder Setup")
        self.tabs.add(content_tab, text="Folder Content")
        self.tabs.add(auto_tab, text="Folder Auto Fill")
        self.tabs.add(syllabus_tab, text="Syllabus Mapping")
        self.tabs.add(grades_tab, text="Grade Processing")
        self.tabs.add(crc_tab, text="CRC Inspector")
        self.tabs.add(writer_tab, text="CRC Writer")
        self.tabs.add(course_tab, text="Course Documents")
        self.pdf_tab = PdfToolsTab(self.tabs, self)
        self.tabs.add(self.pdf_tab, text="PDF Tools")
        self._page_frames = {
            "wizard": wizard_tab, "folder": folder_tab, "content": content_tab, "auto": auto_tab,
            "syllabus": syllabus_tab, "grades": grades_tab, "crc": crc_tab, "writer": writer_tab,
            "course": course_tab, "pdf": self.pdf_tab,
        }
        self.tabs.bind("<<NotebookTabChanged>>", lambda _e: self._sync_menu())

        self._build_wizard_tab(wizard_tab)
        self._build_folder_tab(folder_tab)
        self._build_content_tab(content_tab)
        self._build_auto_tab(auto_tab)
        self._build_syllabus_tab(syllabus_tab)
        self._build_grades_tab(grades_tab)
        self._build_crc_tab(crc_tab)
        self._build_writer_tab(writer_tab)
        self._build_course_tab(course_tab)

        for button in (
            self.wizard_button, self.folder_button, self.content_button, self.auto_button,
            self.process_button, self.grades_button, self.syllabus_button, self.crc_button,
            self.writer_button, self.pdf_tab.split_button, self.pdf_tab.general_split_button,
            self.pdf_tab.combine_button,
        ):
            button.configure(style="Accent.TButton")
        self._sync_menu()

    def _sync_menu(self) -> None:
        """Highlight the menu entry of the page on show and update the page heading."""
        current = self.tabs.select()
        for key, frame in self._page_frames.items():
            active = str(frame) == current
            self._nav_buttons[key].configure(style="NavActive.TButton" if active else "Nav.TButton")
            if active:
                self.page_title.set(self.PAGES[key][0])
                self.page_description.set(self.PAGES[key][1])

    def _show_startup_task_dialog(self) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("Choose Task")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)

        frame = ttk.Frame(dialog, padding=22)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)

        ttk.Label(
            frame,
            text="What do you want to do?",
            font=("Segoe UI", 14, "bold"),
        ).grid(row=0, column=0, sticky="w")
        ttk.Label(
            frame,
            text="Choose a workflow to start. You can still use any tab afterward.",
            wraplength=420,
        ).grid(row=1, column=0, sticky="w", pady=(6, 16))

        ttk.Button(
            frame,
            text="Prepare CRC",
            command=lambda: self._choose_startup_task(dialog, "crc"),
        ).grid(row=2, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(
            frame,
            text="Prepare All Course Files",
            command=lambda: self._choose_startup_task(dialog, "course_files"),
        ).grid(row=3, column=0, sticky="ew", pady=(0, 8))
        ttk.Button(
            frame,
            text="Open Full App",
            command=dialog.destroy,
        ).grid(row=4, column=0, sticky="ew")

        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def _choose_startup_task(self, dialog: tk.Toplevel, task: str) -> None:
        dialog.destroy()
        if task == "crc":
            self.tabs.select(4)
            self.syllabus_status_text.set(
                "CRC workflow: map syllabus first, process grades using that mapping, inspect CRC, then write CRC."
            )
            messagebox.showinfo(
                "Prepare CRC",
                "Start with Syllabus Mapping, then use Grade Processing, CRC Inspector, "
                "and CRC Writer.",
            )
        elif task == "course_files":
            self.tabs.select(0)
            self.wizard_status_text.set(
                "Course files workflow: type the course name, choose ZIP, output folder, "
                "and optional source files."
            )
            messagebox.showinfo(
                "Prepare All Course Files",
                "Use the Course File Wizard to create folders, auto-fill recognized files, "
                "and then review folders interactively.",
            )

    def _build_wizard_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        fields = [
            ("Course name", self.wizard_course_name, None),
            ("ZIP file", self.wizard_zip_path, self._choose_wizard_zip),
            ("Output folder", self.wizard_output_dir, self._choose_wizard_output),
            ("Source files folder", self.wizard_source_dir, self._choose_wizard_source),
        ]
        for row, (label, variable, command) in enumerate(fields):
            pady = 0 if row == 0 else 10
            ttk.Label(form, text=label).grid(
                row=row, column=0, sticky="w", padx=(0, 12), pady=(pady, 0)
            )
            ttk.Entry(form, textvariable=variable).grid(
                row=row, column=1, sticky="ew", pady=(pady, 0)
            )
            if command is not None:
                ttk.Button(form, text="Browse", command=command).grid(
                    row=row, column=2, padx=(10, 0), pady=(pady, 0)
                )
            else:
                ttk.Label(form, text="e.g. MTH100", foreground="#666666").grid(
                    row=row, column=2, sticky="w", padx=(10, 0), pady=(pady, 0)
                )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.wizard_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.wizard_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.wizard_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.wizard_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.wizard_status_text).grid(
            row=0, column=0, sticky="w"
        )
        self.wizard_button = ttk.Button(
            actions, text="Run Wizard", command=self._start_course_file_wizard
        )
        self.wizard_button.grid(row=0, column=1, sticky="e")

    def _build_folder_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Course name").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.folder_course_name).grid(row=0, column=1, sticky="ew")
        ttk.Label(form, text="e.g. MTH100", foreground="#666666").grid(
            row=0, column=2, sticky="w", padx=(10, 0)
        )

        ttk.Label(form, text="ZIP file").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.zip_path).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_zip).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        ttk.Label(form, text="Output folder").grid(
            row=2, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.folder_output_dir).grid(
            row=2, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_folder_output).grid(
            row=2, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.folder_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.folder_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.folder_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.folder_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.folder_status_text).grid(row=0, column=0, sticky="w")
        self.folder_button = ttk.Button(
            actions, text="Create Folders", command=self._start_folder_processing
        )
        self.folder_button.grid(row=0, column=1, sticky="e")

    def _build_content_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Folder root").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.content_root_dir).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_content_root).grid(
            row=0, column=2, padx=(10, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.content_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.content_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.content_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.content_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.content_status_text).grid(
            row=0, column=0, sticky="w"
        )
        self.content_button = ttk.Button(
            actions, text="Start Prompts", command=self._start_content_prompts
        )
        self.content_button.grid(row=0, column=1, sticky="e")

    def _build_auto_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Folder root").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.auto_root_dir).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_auto_root).grid(
            row=0, column=2, padx=(10, 0)
        )

        ttk.Label(form, text="Source files folder").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.auto_source_dir).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_auto_source).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.auto_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.auto_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.auto_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.auto_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.auto_status_text).grid(
            row=0, column=0, sticky="w"
        )
        self.auto_button = ttk.Button(
            actions, text="Auto Fill", command=self._start_auto_fill
        )
        self.auto_button.grid(row=0, column=1, sticky="e")

    def _build_course_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 8, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Excel file").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.excel_path).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_excel).grid(
            row=0, column=2, padx=(10, 0)
        )

        ttk.Label(form, text="Output folder").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.output_dir).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_output).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.status_text).grid(row=0, column=0, sticky="w")
        self.process_button = ttk.Button(
            actions, text="Process Excel", command=self._start_processing
        )
        self.process_button.grid(row=0, column=1, sticky="e")

    def _build_grades_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Grades workbook").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.grades_path).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_grades).grid(
            row=0, column=2, padx=(10, 0)
        )

        ttk.Label(form, text="Syllabus mapping").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.grades_mapping_path).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_grades_mapping).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        ttk.Label(form, text="Output folder").grid(
            row=2, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.grades_output_dir).grid(
            row=2, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_grades_output).grid(
            row=2, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.grades_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.grades_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.grades_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.grades_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.grades_status_text).grid(row=0, column=0, sticky="w")
        self.grades_button = ttk.Button(
            actions, text="Process Grades", command=self._start_grades_processing
        )
        self.grades_button.grid(row=0, column=1, sticky="e")

    def _build_syllabus_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="Syllabus DOCX").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.syllabus_path).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_syllabus).grid(
            row=0, column=2, padx=(10, 0)
        )

        ttk.Label(form, text="Output folder").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.syllabus_output_dir).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_syllabus_output).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.syllabus_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.syllabus_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.syllabus_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.syllabus_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.syllabus_status_text).grid(
            row=0, column=0, sticky="w"
        )
        self.syllabus_button = ttk.Button(
            actions, text="Create Mapping", command=self._start_syllabus_processing
        )
        self.syllabus_button.grid(row=0, column=1, sticky="e")

    def _build_crc_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="CRC workbook").grid(row=0, column=0, sticky="w", padx=(0, 12))
        ttk.Entry(form, textvariable=self.crc_path).grid(row=0, column=1, sticky="ew")
        ttk.Button(form, text="Browse", command=self._choose_crc).grid(
            row=0, column=2, padx=(10, 0)
        )

        ttk.Label(form, text="Output folder").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=(12, 0)
        )
        ttk.Entry(form, textvariable=self.crc_output_dir).grid(
            row=1, column=1, sticky="ew", pady=(12, 0)
        )
        ttk.Button(form, text="Browse", command=self._choose_crc_output).grid(
            row=1, column=2, padx=(10, 0), pady=(12, 0)
        )

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.crc_log = tk.Text(body, height=12, wrap="word", state="disabled")
        self.crc_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.crc_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.crc_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.crc_status_text).grid(row=0, column=0, sticky="w")
        self.crc_button = ttk.Button(
            actions, text="Inspect CRC", command=self._start_crc_inspection
        )
        self.crc_button.grid(row=0, column=1, sticky="e")

    def _build_writer_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        form = ttk.Frame(parent, padding=(22, 14, 22, 8))
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        fields = [
            ("Processed grades", self.writer_grades_path, self._choose_writer_grades),
            ("Syllabus mapping", self.writer_mapping_path, self._choose_writer_mapping),
            ("CRC workbook", self.writer_crc_path, self._choose_writer_crc),
            ("Manual scores", self.writer_manual_path, self._choose_writer_manual),
            ("Syllabus DOCX", self.writer_syllabus_path, self._choose_writer_syllabus),
            ("Output folder", self.writer_output_dir, self._choose_writer_output),
        ]
        for row, (label, variable, command) in enumerate(fields):
            ttk.Label(form, text=label).grid(row=row, column=0, sticky="w", padx=(0, 12), pady=(0 if row == 0 else 10, 0))
            ttk.Entry(form, textvariable=variable).grid(row=row, column=1, sticky="ew", pady=(0 if row == 0 else 10, 0))
            ttk.Button(form, text="Browse", command=command).grid(row=row, column=2, padx=(10, 0), pady=(0 if row == 0 else 10, 0))

        body = ttk.Frame(parent, padding=(22, 12, 22, 12))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.writer_log = tk.Text(body, height=10, wrap="word", state="disabled")
        self.writer_log.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(body, command=self.writer_log.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.writer_log.configure(yscrollcommand=scrollbar.set)

        actions = ttk.Frame(parent, padding=(22, 4, 22, 18))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)

        ttk.Label(actions, textvariable=self.writer_status_text).grid(row=0, column=0, sticky="w")
        self.writer_button = ttk.Button(
            actions, text="Write CRC", command=self._start_crc_writer
        )
        self.writer_button.grid(row=0, column=1, sticky="e")

    def _choose_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose Excel file",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.excel_path.set(path)

    def _choose_output(self) -> None:
        path = filedialog.askdirectory(title="Choose output folder")
        if path:
            self.output_dir.set(path)

    def _choose_wizard_zip(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose ZIP file",
            filetypes=[("ZIP files", "*.zip"), ("All files", "*.*")],
        )
        if path:
            self.wizard_zip_path.set(path)

    def _choose_wizard_output(self) -> None:
        path = filedialog.askdirectory(title="Choose wizard output folder")
        if path:
            self.wizard_output_dir.set(path)

    def _choose_wizard_source(self) -> None:
        path = filedialog.askdirectory(title="Choose source files folder")
        if path:
            self.wizard_source_dir.set(path)

    def _choose_zip(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose ZIP file",
            filetypes=[("ZIP files", "*.zip"), ("All files", "*.*")],
        )
        if path:
            self.zip_path.set(path)

    def _choose_folder_output(self) -> None:
        path = filedialog.askdirectory(title="Choose folder structure output folder")
        if path:
            self.folder_output_dir.set(path)

    def _choose_content_root(self) -> None:
        path = filedialog.askdirectory(title="Choose created folder structure root")
        if path:
            self.content_root_dir.set(path)

    def _choose_auto_root(self) -> None:
        path = filedialog.askdirectory(title="Choose folder structure root")
        if path:
            self.auto_root_dir.set(path)

    def _choose_auto_source(self) -> None:
        path = filedialog.askdirectory(title="Choose source folder containing files")
        if path:
            self.auto_source_dir.set(path)

    def _choose_grades(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose grades workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.grades_path.set(path)

    def _choose_grades_mapping(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose syllabus mapping workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.grades_mapping_path.set(path)

    def _choose_grades_output(self) -> None:
        path = filedialog.askdirectory(title="Choose grades output folder")
        if path:
            self.grades_output_dir.set(path)

    def _choose_syllabus(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose syllabus DOCX",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
        )
        if path:
            self.syllabus_path.set(path)

    def _choose_syllabus_output(self) -> None:
        path = filedialog.askdirectory(title="Choose syllabus mapping output folder")
        if path:
            self.syllabus_output_dir.set(path)

    def _choose_crc(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose CRC workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.crc_path.set(path)

    def _choose_crc_output(self) -> None:
        path = filedialog.askdirectory(title="Choose CRC inspection output folder")
        if path:
            self.crc_output_dir.set(path)

    def _choose_writer_grades(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose processed grades workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.writer_grades_path.set(path)

    def _choose_writer_mapping(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose syllabus mapping workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.writer_mapping_path.set(path)

    def _choose_writer_crc(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose CRC workbook",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.writer_crc_path.set(path)

    def _choose_writer_manual(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose manual scores workbook, if already created",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if path:
            self.writer_manual_path.set(path)

    def _choose_writer_syllabus(self) -> None:
        path = filedialog.askopenfilename(
            title="Choose syllabus DOCX for grading key",
            filetypes=[("Word files", "*.docx"), ("All files", "*.*")],
        )
        if path:
            self.writer_syllabus_path.set(path)

    def _choose_writer_output(self) -> None:
        path = filedialog.askdirectory(title="Choose CRC writer output folder")
        if path:
            self.writer_output_dir.set(path)

    @staticmethod
    def _optional_path(variable: tk.StringVar) -> Path | None:
        text = variable.get().strip()
        return Path(text) if text else None

    def _require_file(self, variable: tk.StringVar, title: str, message: str) -> Path | None:
        path = self._optional_path(variable)
        if path is None or not path.is_file():
            messagebox.showerror(title, message)
            return None
        return path

    def _require_folder(self, variable: tk.StringVar, title: str, message: str) -> Path | None:
        path = self._optional_path(variable)
        if path is None or not path.is_dir():
            messagebox.showerror(title, message)
            return None
        return path

    def _require_output(self, variable: tk.StringVar) -> Path | None:
        path = self._optional_path(variable)
        if path is None:
            messagebox.showerror("Missing output folder", "Please choose an output folder.")
            return None
        return path

    def _require_course_name(self, variable: tk.StringVar) -> bool:
        try:
            course_folder_name(variable.get())
        except ProcessingError as exc:
            messagebox.showerror("Course name", str(exc))
            return False
        return True

    def _resolve_course_folder(self, variable: tk.StringVar, output: Path) -> str | None:
        """Folder name for the course; if it is taken, ask for the semester and academic year.

        Returns None if the user cancels.
        """
        course = variable.get().strip()
        name = course_folder_name(course)
        if not (output / name).exists():
            return name
        return self._ask_semester_year(course, output, name)

    def _ask_semester_year(self, course: str, output: Path, taken: str) -> str | None:
        dialog = tk.Toplevel(self)
        dialog.title("Course folder already exists")
        dialog.transient(self)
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
            text="It will be left as it is. Choose the semester and academic year to add "
            "to the new folder's name.",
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
        ttk.Combobox(frame, textvariable=academic_year, values=years, width=18).grid(
            row=3, column=1, sticky="w", pady=3
        )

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
                    text=f'"{name}" also exists. Choose another semester or academic year.',
                    foreground="#B00020",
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

        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.wait_window(dialog)
        return state["value"]

    def _start_processing(self) -> None:
        excel = self._require_file(self.excel_path, "Missing Excel file", "Please choose a valid Excel file.")
        if excel is None:
            return
        output = self._require_output(self.output_dir)
        if output is None:
            return

        self.process_button.configure(state="disabled")
        self._clear_log()
        self.status_text.set("Processing...")

        thread = threading.Thread(
            target=self._process_in_background, args=(excel, output), daemon=True
        )
        thread.start()

    def _process_in_background(self, excel: Path, output: Path) -> None:
        try:
            result = process_course_file(excel, output, self._append_log_from_thread)
        except ProcessingError as exc:
            self.after(0, self._finish_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_successfully, result)

    def _start_folder_processing(self) -> None:
        if not self._require_course_name(self.folder_course_name):
            return
        zip_path = self._require_file(self.zip_path, "Missing ZIP file", "Please choose a valid ZIP file.")
        if zip_path is None:
            return
        output = self._require_output(self.folder_output_dir)
        if output is None:
            return
        course_folder = self._resolve_course_folder(self.folder_course_name, output)
        if course_folder is None:
            return

        self.folder_button.configure(state="disabled")
        self._clear_folder_log()
        self.folder_status_text.set(f"Creating {course_folder}...")

        thread = threading.Thread(
            target=self._process_folder_in_background,
            args=(zip_path, output, course_folder),
            daemon=True,
        )
        thread.start()

    def _process_folder_in_background(self, zip_path: Path, output: Path, course_folder: str) -> None:
        try:
            result = create_folder_structure_from_zip(
                zip_path, output, self._append_folder_log_from_thread, course_folder
            )
        except ProcessingError as exc:
            self.after(0, self._finish_folder_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_folder_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_folder_successfully, result)

    def _start_course_file_wizard(self) -> None:
        if not self._require_course_name(self.wizard_course_name):
            return
        zip_path = self._require_file(
            self.wizard_zip_path, "Missing ZIP file", "Please choose a valid ZIP file."
        )
        if zip_path is None:
            return
        output = self._require_output(self.wizard_output_dir)
        if output is None:
            return
        source = self._optional_path(self.wizard_source_dir)
        if source and not source.is_dir():
            messagebox.showerror("Missing source folder", "Please choose a valid source folder.")
            return
        course_folder = self._resolve_course_folder(self.wizard_course_name, output)
        if course_folder is None:
            return

        self.wizard_button.configure(state="disabled")
        self._clear_wizard_log()
        self.wizard_status_text.set(f"Running course file wizard for {course_folder}...")

        thread = threading.Thread(
            target=self._run_wizard_in_background,
            args=(zip_path, output, source, course_folder),
            daemon=True,
        )
        thread.start()

    def _run_wizard_in_background(
        self, zip_path: Path, output: Path, source: Path | None, course_folder: str
    ) -> None:
        try:
            folder_result = create_folder_structure_from_zip(
                zip_path, output, self._append_wizard_log_from_thread, course_folder
            )
            auto_result = None
            if source:
                self._append_wizard_log_from_thread("Starting automatic content placement...")
                auto_result = auto_fill_folder_content(
                    Path(str(folder_result["output_path"])),
                    source,
                    self._append_wizard_log_from_thread,
                )
        except ProcessingError as exc:
            self.after(0, self._finish_wizard_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_wizard_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_wizard_successfully, folder_result, auto_result)

    def _start_content_prompts(self, root: Path | None = None) -> None:
        """Go through the folders where files go (no sub-folders) and open a file picker for each.

        Folders that only hold other folders (Course file, a. Course Syllabus, e. Graded Work,
        Exam 1 ...) are not asked about. Cancel in the picker skips that folder. Called from the
        Folder Content tab, and automatically after Folder Setup / the Wizard.
        """
        if root is None:
            root = self._require_folder(
                self.content_root_dir, "Missing folder root", "Please choose a valid folder root."
            )
            if root is None:
                return
        else:
            self.content_root_dir.set(str(root))

        self.tabs.select(2)
        self.content_button.configure(state="disabled")
        self._clear_content_log()
        self.content_status_text.set("Walking folders...")

        try:
            folders = list_leaf_folders(root)
            copied_count = 0
            filled_count = 0
            skipped_count = 0
            last_dir = ""
            for index, folder in enumerate(folders, start=1):
                relative = folder.relative_to(root) if folder != root else Path(root.name)
                self.content_status_text.set(f"Folder {index} of {len(folders)}: {relative}")
                self._append_content_log(f"[{index}/{len(folders)}] {relative}")
                self.update_idletasks()

                files = filedialog.askopenfilenames(
                    parent=self,
                    title=f"({index} of {len(folders)}) Upload files for: {relative}   "
                    "- Cancel to skip",
                    initialdir=last_dir or None,
                    filetypes=[("All files", "*.*")],
                )
                if not files:
                    skipped_count += 1
                    self._append_content_log("    skipped")
                    continue

                last_dir = str(Path(files[0]).parent)
                copied = copy_files_to_folder(tuple(files), folder)
                copied_count += len(copied)
                filled_count += 1
                for target in copied:
                    self._append_content_log(f"    copied: {target.name}")

        except ProcessingError as exc:
            self.content_status_text.set("Folder content prompts failed.")
            messagebox.showerror("Folder content failed", str(exc))
        except Exception as exc:
            self.content_status_text.set("Folder content prompts failed.")
            messagebox.showerror("Folder content failed", f"Unexpected error: {exc}")
        else:
            self.content_status_text.set(
                f"Done: copied {copied_count} file(s) into {filled_count} folder(s), "
                f"skipped {skipped_count}."
            )
            messagebox.showinfo(
                "Course file complete",
                f"Copied {copied_count} file(s) into {filled_count} folder(s).\n"
                f"Skipped {skipped_count} folder(s).\n\n{root}",
            )
        finally:
            self.content_button.configure(state="normal")

    def _start_auto_fill(self) -> None:
        root = self._require_folder(
            self.auto_root_dir, "Missing folder root", "Please choose a valid folder root."
        )
        if root is None:
            return
        source = self._require_folder(
            self.auto_source_dir, "Missing source folder", "Please choose a valid source folder."
        )
        if source is None:
            return

        self.auto_button.configure(state="disabled")
        self._clear_auto_log()
        self.auto_status_text.set("Auto filling folders...")

        thread = threading.Thread(
            target=self._auto_fill_in_background, args=(root, source), daemon=True
        )
        thread.start()

    def _auto_fill_in_background(self, root: Path, source: Path) -> None:
        try:
            result = auto_fill_folder_content(root, source, self._append_auto_log_from_thread)
        except ProcessingError as exc:
            self.after(0, self._finish_auto_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_auto_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_auto_successfully, result)

    def _start_grades_processing(self) -> None:
        grades = self._require_file(
            self.grades_path, "Missing grades workbook", "Please choose a valid grades workbook."
        )
        if grades is None:
            return
        mapping = self._optional_path(self.grades_mapping_path)
        if mapping and not mapping.is_file():
            messagebox.showerror(
                "Missing syllabus mapping", "Please choose a valid syllabus mapping workbook."
            )
            return
        output = self._require_output(self.grades_output_dir)
        if output is None:
            return

        self.grades_button.configure(state="disabled")
        self._clear_grades_log()
        self.grades_status_text.set("Processing grades...")

        thread = threading.Thread(
            target=self._process_grades_in_background, args=(grades, output, mapping), daemon=True
        )
        thread.start()

    def _process_grades_in_background(
        self, grades: Path, output: Path, mapping: Path | None
    ) -> None:
        try:
            result = process_grades_file(
                grades, output, mapping, self._append_grades_log_from_thread
            )
        except ProcessingError as exc:
            self.after(0, self._finish_grades_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_grades_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_grades_successfully, result)

    def _start_syllabus_processing(self) -> None:
        syllabus = self._require_file(
            self.syllabus_path, "Missing syllabus", "Please choose a valid DOCX syllabus."
        )
        if syllabus is None:
            return
        output = self._require_output(self.syllabus_output_dir)
        if output is None:
            return

        self.syllabus_button.configure(state="disabled")
        self._clear_syllabus_log()
        self.syllabus_status_text.set("Reading syllabus...")

        thread = threading.Thread(
            target=self._process_syllabus_in_background, args=(syllabus, output), daemon=True
        )
        thread.start()

    def _process_syllabus_in_background(self, syllabus: Path, output: Path) -> None:
        try:
            result = process_syllabus_file(
                syllabus, output, self._append_syllabus_log_from_thread
            )
        except ProcessingError as exc:
            self.after(0, self._finish_syllabus_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_syllabus_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_syllabus_successfully, result)

    def _start_crc_inspection(self) -> None:
        crc = self._require_file(
            self.crc_path, "Missing CRC workbook", "Please choose a valid CRC workbook."
        )
        if crc is None:
            return
        output = self._require_output(self.crc_output_dir)
        if output is None:
            return

        self.crc_button.configure(state="disabled")
        self._clear_crc_log()
        self.crc_status_text.set("Inspecting CRC workbook...")

        thread = threading.Thread(
            target=self._inspect_crc_in_background, args=(crc, output), daemon=True
        )
        thread.start()

    def _inspect_crc_in_background(self, crc: Path, output: Path) -> None:
        try:
            result = inspect_crc_file(crc, output, self._append_crc_log_from_thread)
        except ProcessingError as exc:
            self.after(0, self._finish_crc_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_crc_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_crc_successfully, result)

    def _start_crc_writer(self) -> None:
        grades = self._require_file(
            self.writer_grades_path, "Missing grades", "Please choose a valid processed grades workbook."
        )
        if grades is None:
            return
        mapping = self._require_file(
            self.writer_mapping_path, "Missing mapping", "Please choose a valid syllabus mapping workbook."
        )
        if mapping is None:
            return
        crc = self._require_file(
            self.writer_crc_path, "Missing CRC workbook", "Please choose a valid CRC workbook."
        )
        if crc is None:
            return
        manual = self._optional_path(self.writer_manual_path)
        if manual and not manual.is_file():
            messagebox.showerror("Missing manual scores", "Please choose a valid manual scores workbook.")
            return
        syllabus = self._optional_path(self.writer_syllabus_path)
        if syllabus and not syllabus.is_file():
            messagebox.showerror("Missing syllabus", "Please choose a valid syllabus DOCX.")
            return
        output = self._require_output(self.writer_output_dir)
        if output is None:
            return

        letter_map: dict[str, str] = {}
        if syllabus:
            try:
                will_write_letters = manual is not None or not crc_needs_manual_scores(crc)
                if will_write_letters:
                    choice = self._ask_letter_map(
                        grade_key_letters(syllabus), template_counted_letters(crc)
                    )
                    if choice is None:
                        self.writer_status_text.set("Cancelled.")
                        return
                    letter_map = choice
            except ProcessingError as exc:
                messagebox.showerror("CRC writer failed", str(exc))
                return
            except Exception as exc:  # e.g. a damaged .docx; there is no console to show it
                messagebox.showerror("CRC writer failed", f"Unexpected error: {exc}")
                return

        self.writer_button.configure(state="disabled")
        self._clear_writer_log()
        self.writer_status_text.set("Writing CRC workflow...")

        thread = threading.Thread(
            target=self._write_crc_in_background,
            args=(grades, mapping, crc, output, manual, syllabus, letter_map),
            daemon=True,
        )
        thread.start()

    def _ask_letter_map(
        self, syllabus_letters: list[tuple[str, str]], template_letters: list[str]
    ) -> dict[str, str] | None:
        """Ask which letter to write for each syllabus grade, showing what the template counts.

        Returns {syllabus letter: letter to write}, or None if the user cancels.
        """
        if not syllabus_letters:
            return {}

        dialog = tk.Toplevel(self)
        dialog.title("Letters for this course")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)
        frame = ttk.Frame(dialog, padding=20)
        frame.grid(row=0, column=0, sticky="nsew")

        counted = ", ".join(template_letters) if template_letters else "none found"
        ttk.Label(
            frame,
            text="Which letter should be written in the CRC Letter column?",
            font=("Segoe UI", 12, "bold"),
        ).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(
            frame,
            text=f"The CRC template's grade count looks for: {counted}",
            wraplength=440,
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 12))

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
            result["value"] = {
                letter: (variable.get().strip() or letter) for letter, variable in variables.items()
            }
            dialog.destroy()

        buttons = ttk.Frame(frame)
        buttons.grid(row=len(syllabus_letters) + 2, column=0, columnspan=3, sticky="e", pady=(14, 0))
        ttk.Button(buttons, text="Cancel", command=dialog.destroy).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(buttons, text="Write CRC", command=accept).grid(row=0, column=1)

        dialog.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dialog.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.wait_window(dialog)
        return result["value"]

    def _write_crc_in_background(
        self,
        grades: Path,
        mapping: Path,
        crc: Path,
        output: Path,
        manual: Path | None,
        syllabus: Path | None,
        letter_map: dict[str, str],
    ) -> None:
        try:
            result = write_crc_file(
                grades,
                mapping,
                crc,
                output,
                manual,
                syllabus,
                self._append_writer_log_from_thread,
                letter_map,
            )
        except ProcessingError as exc:
            self.after(0, self._finish_writer_with_error, str(exc))
        except Exception as exc:
            self.after(0, self._finish_writer_with_error, f"Unexpected error: {exc}")
        else:
            self.after(0, self._finish_writer_successfully, result)

    def _append_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_log, message)

    def _append_wizard_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_wizard_log, message)

    def _append_folder_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_folder_log, message)

    def _append_auto_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_auto_log, message)

    def _append_grades_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_grades_log, message)

    def _append_syllabus_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_syllabus_log, message)

    def _append_crc_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_crc_log, message)

    def _append_writer_log_from_thread(self, message: str) -> None:
        self.after(0, self._append_writer_log, message)

    def _append_log(self, message: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _append_wizard_log(self, message: str) -> None:
        self.wizard_log.configure(state="normal")
        self.wizard_log.insert("end", message + "\n")
        self.wizard_log.see("end")
        self.wizard_log.configure(state="disabled")

    def _append_folder_log(self, message: str) -> None:
        self.folder_log.configure(state="normal")
        self.folder_log.insert("end", message + "\n")
        self.folder_log.see("end")
        self.folder_log.configure(state="disabled")

    def _append_content_log(self, message: str) -> None:
        self.content_log.configure(state="normal")
        self.content_log.insert("end", message + "\n")
        self.content_log.see("end")
        self.content_log.configure(state="disabled")

    def _append_auto_log(self, message: str) -> None:
        self.auto_log.configure(state="normal")
        self.auto_log.insert("end", message + "\n")
        self.auto_log.see("end")
        self.auto_log.configure(state="disabled")

    def _append_grades_log(self, message: str) -> None:
        self.grades_log.configure(state="normal")
        self.grades_log.insert("end", message + "\n")
        self.grades_log.see("end")
        self.grades_log.configure(state="disabled")

    def _append_syllabus_log(self, message: str) -> None:
        self.syllabus_log.configure(state="normal")
        self.syllabus_log.insert("end", message + "\n")
        self.syllabus_log.see("end")
        self.syllabus_log.configure(state="disabled")

    def _append_crc_log(self, message: str) -> None:
        self.crc_log.configure(state="normal")
        self.crc_log.insert("end", message + "\n")
        self.crc_log.see("end")
        self.crc_log.configure(state="disabled")

    def _append_writer_log(self, message: str) -> None:
        self.writer_log.configure(state="normal")
        self.writer_log.insert("end", message + "\n")
        self.writer_log.see("end")
        self.writer_log.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _clear_wizard_log(self) -> None:
        self.wizard_log.configure(state="normal")
        self.wizard_log.delete("1.0", "end")
        self.wizard_log.configure(state="disabled")

    def _clear_folder_log(self) -> None:
        self.folder_log.configure(state="normal")
        self.folder_log.delete("1.0", "end")
        self.folder_log.configure(state="disabled")

    def _clear_content_log(self) -> None:
        self.content_log.configure(state="normal")
        self.content_log.delete("1.0", "end")
        self.content_log.configure(state="disabled")

    def _clear_auto_log(self) -> None:
        self.auto_log.configure(state="normal")
        self.auto_log.delete("1.0", "end")
        self.auto_log.configure(state="disabled")

    def _clear_grades_log(self) -> None:
        self.grades_log.configure(state="normal")
        self.grades_log.delete("1.0", "end")
        self.grades_log.configure(state="disabled")

    def _clear_syllabus_log(self) -> None:
        self.syllabus_log.configure(state="normal")
        self.syllabus_log.delete("1.0", "end")
        self.syllabus_log.configure(state="disabled")

    def _clear_crc_log(self) -> None:
        self.crc_log.configure(state="normal")
        self.crc_log.delete("1.0", "end")
        self.crc_log.configure(state="disabled")

    def _clear_writer_log(self) -> None:
        self.writer_log.configure(state="normal")
        self.writer_log.delete("1.0", "end")
        self.writer_log.configure(state="disabled")

    def _finish_successfully(self, result: dict[str, int]) -> None:
        self.process_button.configure(state="normal")
        self.status_text.set(
            f"Done: {result['folders']} folders and {result['documents']} Word files."
        )
        messagebox.showinfo("Processing complete", "Course files were created successfully.")

    def _finish_with_error(self, message: str) -> None:
        self.process_button.configure(state="normal")
        self.status_text.set("Processing failed.")
        self._append_log(message)
        messagebox.showerror("Processing failed", message)

    def _finish_wizard_successfully(
        self, folder_result: dict[str, object], auto_result: dict[str, int] | None
    ) -> None:
        self.wizard_button.configure(state="normal")
        folder_root = str(folder_result["output_path"])
        self.pdf_tab.set_course_folder(folder_root)
        copied = auto_result["copied_files"] if auto_result else 0
        self.wizard_status_text.set(
            f"Done: created {folder_result['folders']} folders, auto-copied {copied} file(s)."
        )
        self._append_wizard_log(f"Folder structure ready: {folder_root}")
        if auto_result:
            self._append_wizard_log(
                f"Auto fill copied {auto_result['copied_files']} file(s) "
                f"into {auto_result['matched_folders']} folder(s)."
            )

        self._start_content_prompts(Path(folder_root))

    def _finish_wizard_with_error(self, message: str) -> None:
        self.wizard_button.configure(state="normal")
        self.wizard_status_text.set("Course file wizard failed.")
        self._append_wizard_log(message)
        messagebox.showerror("Course file wizard failed", message)

    def _finish_folder_successfully(self, result: dict[str, object]) -> None:
        self.folder_button.configure(state="normal")
        self.folder_status_text.set(f"Done: {result['folders']} folders created.")
        self._append_folder_log(f"Folder structure ready: {result['output_path']}")
        self.pdf_tab.set_course_folder(result["output_path"])
        messagebox.showinfo(
            "Folders created",
            f"Created {result['folders']} folders in:\n{result['output_path']}\n\n"
            "Next, a file picker opens for each folder in turn. Choose the files for that "
            "folder, or press Cancel to skip it.",
        )
        self._start_content_prompts(Path(str(result["output_path"])))

    def _finish_folder_with_error(self, message: str) -> None:
        self.folder_button.configure(state="normal")
        self.folder_status_text.set("Folder setup failed.")
        self._append_folder_log(message)
        messagebox.showerror("Folder setup failed", message)

    def _finish_auto_successfully(self, result: dict[str, int]) -> None:
        self.auto_button.configure(state="normal")
        self.auto_status_text.set(
            f"Done: copied {result['copied_files']} file(s) into "
            f"{result['matched_folders']} folder(s)."
        )
        messagebox.showinfo(
            "Auto fill complete",
            f"Copied {result['copied_files']} file(s).\n"
            f"Matched {result['matched_folders']} folder(s).\n"
            f"Scanned {result['source_files']} source file(s).",
        )

    def _finish_auto_with_error(self, message: str) -> None:
        self.auto_button.configure(state="normal")
        self.auto_status_text.set("Auto fill failed.")
        self._append_auto_log(message)
        messagebox.showerror("Auto fill failed", message)

    def _finish_grades_successfully(self, result: dict[str, object]) -> None:
        self.grades_button.configure(state="normal")
        self.grades_status_text.set(
            f"Done: {result['students']} students, "
            f"{result['assessments']} assessment columns."
        )
        messagebox.showinfo(
            "Grades processed",
            f"Processed grade file created:\n{result['output_path']}",
        )

    def _finish_grades_with_error(self, message: str) -> None:
        self.grades_button.configure(state="normal")
        self.grades_status_text.set("Grade processing failed.")
        self._append_grades_log(message)
        messagebox.showerror("Grade processing failed", message)

    def _finish_syllabus_successfully(self, result: dict[str, object]) -> None:
        self.syllabus_button.configure(state="normal")
        self.syllabus_status_text.set(
            f"Done: {result['detected']} of {result['assessments']} assessments mapped."
        )
        messagebox.showinfo(
            "Syllabus mapping created",
            f"Syllabus mapping file created:\n{result['output_path']}",
        )

    def _finish_syllabus_with_error(self, message: str) -> None:
        self.syllabus_button.configure(state="normal")
        self.syllabus_status_text.set("Syllabus mapping failed.")
        self._append_syllabus_log(message)
        messagebox.showerror("Syllabus mapping failed", message)

    def _finish_crc_successfully(self, result: dict[str, object]) -> None:
        self.crc_button.configure(state="normal")
        self.crc_status_text.set(
            f"Done: {result['sheets']} sheets, {result['lo_hits']} LO labels found."
        )
        messagebox.showinfo(
            "CRC inspection created",
            f"CRC inspection report created:\n{result['output_path']}",
        )

    def _finish_crc_with_error(self, message: str) -> None:
        self.crc_button.configure(state="normal")
        self.crc_status_text.set("CRC inspection failed.")
        self._append_crc_log(message)
        messagebox.showerror("CRC inspection failed", message)

    def _finish_writer_successfully(self, result: dict[str, object]) -> None:
        self.writer_button.configure(state="normal")
        if result["manual_required"]:
            self.writer_status_text.set(
                f"Manual scores needed for {result['manual_targets']} target columns."
            )
            messagebox.showinfo(
                "Manual scores needed",
                "A manual-entry workbook was created. Fill it, then run this tab again "
                f"with that file selected:\n{result['output_path']}",
            )
        else:
            flagged = list(result.get("flagged") or [])
            self.writer_status_text.set(
                f"Done: filled CRC for {result['students']} students"
                + (f", {len(flagged)} flagged." if flagged else ".")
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

    def _finish_writer_with_error(self, message: str) -> None:
        self.writer_button.configure(state="normal")
        self.writer_status_text.set("CRC writer failed.")
        self._append_writer_log(message)
        messagebox.showerror("CRC writer failed", message)


if __name__ == "__main__":
    CourseFileApp().mainloop()
