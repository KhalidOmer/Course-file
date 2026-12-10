"""PDF Tools page.

- Graded Work samples: split a scanned PDF into a course's High / Average / Low folders.
- Split a PDF: split any PDF into named parts saved in any folder.
- Combine PDFs: join PDFs in a chosen order.
"""

from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from pdf_tools import (
    PdfPreview,
    SplitPart,
    combine_pdfs,
    graded_work_exams,
    page_count,
    part_file_name,
    parse_page_ranges,
    sample_folders,
    split_pdf,
)
from processor import ProcessingError

THUMB_SIZES = {"Small": 110, "Medium": 170, "Large": 260}
DEFAULT_PARTS = ("High", "Average", "Low")
PDF_TYPES = [("PDF files", "*.pdf"), ("All files", "*.*")]
MUTED = "#5F6F7F"


class PdfToolsTab(ttk.Frame):
    def __init__(self, parent: tk.Widget, app: tk.Tk) -> None:
        super().__init__(parent)
        self.app = app
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        inner = ttk.Notebook(self)
        inner.grid(row=0, column=0, sticky="nsew", padx=8, pady=8)
        self.graded = SplitPanel(inner, app, course_mode=True)
        self.general = SplitPanel(inner, app, course_mode=False)
        combine_frame = ttk.Frame(inner)
        inner.add(self.graded, text="Graded Work samples")
        inner.add(self.general, text="Split a PDF")
        inner.add(combine_frame, text="Combine PDFs")
        self.inner = inner
        self._build_combine(combine_frame)

    @property
    def split_button(self) -> ttk.Button:  # styled by the app
        return self.graded.split_button

    @property
    def general_split_button(self) -> ttk.Button:
        return self.general.split_button

    def set_course_folder(self, folder: Path | str) -> None:
        """Prefill the course folder of the Graded Work page (called after the app creates one)."""
        self.graded.course_dir.set(str(folder))

    # ================================================================ combine
    def _build_combine(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        ttk.Label(
            parent,
            text="Add the PDFs, put them in order, then save them as one PDF. The originals are not changed.",
            padding=(10, 10, 10, 4),
        ).grid(row=0, column=0, columnspan=2, sticky="w")

        self.combine_list = tk.Listbox(parent, selectmode="extended", activestyle="none")
        self.combine_list.grid(row=1, column=0, sticky="nsew", padx=(10, 6), pady=4)
        self._combine_files: list[Path] = []

        buttons = ttk.Frame(parent, padding=(0, 4, 10, 4))
        buttons.grid(row=1, column=1, sticky="n")
        for row, (text, command) in enumerate(
            (
                ("Add PDFs...", self._combine_add),
                ("Move up", lambda: self._combine_move(-1)),
                ("Move down", lambda: self._combine_move(1)),
                ("Remove", self._combine_remove),
                ("Clear", self._combine_clear),
            )
        ):
            ttk.Button(buttons, text=text, command=command, width=14).grid(row=row, column=0, pady=3)

        bottom = ttk.Frame(parent, padding=(10, 6, 10, 10))
        bottom.grid(row=2, column=0, columnspan=2, sticky="ew")
        bottom.columnconfigure(1, weight=1)
        self.combine_out = tk.StringVar()
        ttk.Label(bottom, text="Save as").grid(row=0, column=0, sticky="w", padx=(0, 10))
        ttk.Entry(bottom, textvariable=self.combine_out).grid(row=0, column=1, sticky="ew")
        ttk.Button(bottom, text="Browse", command=self._combine_choose_out).grid(row=0, column=2, padx=(8, 0))
        self.combine_status = tk.StringVar(value="No PDFs added yet.")
        ttk.Label(bottom, textvariable=self.combine_status).grid(row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))
        self.combine_button = ttk.Button(bottom, text="Combine", command=self._start_combine)
        self.combine_button.grid(row=1, column=2, sticky="e", pady=(10, 0))

    def _combine_refresh(self, select: list[int] | None = None) -> None:
        self.combine_list.delete(0, "end")
        total = 0
        for number, path in enumerate(self._combine_files, start=1):
            try:
                pages = page_count(path)
                total += pages
                detail = f"{pages} page(s)"
            except ProcessingError:
                detail = "cannot be read"
            self.combine_list.insert("end", f"{number}.  {path.name}   ({detail})   {path.parent}")
        for index in select or []:
            self.combine_list.selection_set(index)
        count = len(self._combine_files)
        self.combine_status.set(f"{count} PDF(s), {total} page(s) in total." if count else "No PDFs added yet.")

    def _combine_add(self) -> None:
        paths = filedialog.askopenfilenames(title="Choose PDFs to combine", filetypes=PDF_TYPES)
        if paths:
            self._combine_files.extend(Path(path) for path in paths)
            if not self.combine_out.get().strip():
                first = Path(paths[0])
                self.combine_out.set(str(first.with_name(f"{first.stem} combined.pdf")))
            self._combine_refresh()

    def _combine_move(self, step: int) -> None:
        selected = list(self.combine_list.curselection())
        if not selected:
            return
        files = self._combine_files
        order = selected if step < 0 else list(reversed(selected))
        new_selection = []
        for index in order:
            target = index + step
            if 0 <= target < len(files) and target not in new_selection:
                files[index], files[target] = files[target], files[index]
                new_selection.append(target)
            else:
                new_selection.append(index)
        self._combine_refresh(new_selection)

    def _combine_remove(self) -> None:
        for index in sorted(self.combine_list.curselection(), reverse=True):
            del self._combine_files[index]
        self._combine_refresh()

    def _combine_clear(self) -> None:
        self._combine_files.clear()
        self._combine_refresh()

    def _combine_choose_out(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save the combined PDF as", defaultextension=".pdf", filetypes=PDF_TYPES
        )
        if path:
            self.combine_out.set(path)

    def _start_combine(self) -> None:
        if len(self._combine_files) < 2:
            messagebox.showerror("Not enough PDFs", "Add at least two PDFs to combine.")
            return
        out_text = self.combine_out.get().strip()
        if not out_text:
            messagebox.showerror("Missing file name", "Choose where to save the combined PDF.")
            return
        self.combine_button.state(["disabled"])
        self.combine_status.set("Combining...")
        files, output = list(self._combine_files), Path(out_text)

        def worker() -> None:
            try:
                result = combine_pdfs(files, output)
            except ProcessingError as exc:
                self.after(0, self._combine_done, None, str(exc))
            except Exception as exc:
                self.after(0, self._combine_done, None, f"Unexpected error: {exc}")
            else:
                self.after(0, self._combine_done, result, None)

        threading.Thread(target=worker, daemon=True).start()

    def _combine_done(self, result: Path | None, error: str | None) -> None:
        self.combine_button.state(["!disabled"])
        if error:
            self.combine_status.set("Combine failed.")
            messagebox.showerror("Combine failed", error)
            return
        self.combine_status.set(f"Saved {result}")
        messagebox.showinfo("PDFs combined", f"Saved:\n{result}")


class SplitPanel(ttk.Frame):
    """Page viewer + parts. course_mode=True saves into a course's Graded Work folders;
    course_mode=False saves named parts into any folder."""

    def __init__(self, parent: tk.Widget, app: tk.Tk, course_mode: bool) -> None:
        super().__init__(parent)
        self.app = app
        self.course_mode = course_mode
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        self.split_pdf_path = tk.StringVar()
        self.split_info = tk.StringVar(value="Choose the PDF to split.")
        top = ttk.Frame(self, padding=(10, 10, 10, 4))
        top.grid(row=0, column=0, columnspan=2, sticky="ew")
        top.columnconfigure(1, weight=1)
        ttk.Label(top, text="PDF to split").grid(row=0, column=0, sticky="w", padx=(0, 10))
        ttk.Entry(top, textvariable=self.split_pdf_path).grid(row=0, column=1, sticky="ew")
        ttk.Button(top, text="Browse", command=self._choose_split_pdf).grid(row=0, column=2, padx=(8, 0))
        ttk.Label(top, textvariable=self.split_info, foreground=MUTED).grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(4, 0)
        )

        self._build_viewer()
        side = ttk.Frame(self, padding=(6, 4, 10, 10))
        side.grid(row=1, column=1, sticky="ns")
        side.columnconfigure(1, weight=1)
        next_row = self._build_course_target(side) if course_mode else self._build_folder_target(side)
        self._build_parts(side, next_row)

    # ---- viewer (left)
    def _build_viewer(self) -> None:
        viewer = ttk.Frame(self, padding=(10, 4, 6, 10))
        viewer.grid(row=1, column=0, sticky="nsew")
        viewer.columnconfigure(0, weight=1)
        viewer.rowconfigure(1, weight=1)
        bar = ttk.Frame(viewer)
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Label(bar, text="Click a page to enlarge").grid(row=0, column=0, sticky="w")
        self.thumb_size = tk.StringVar(value="Medium")
        size_box = ttk.Combobox(
            bar, textvariable=self.thumb_size, values=list(THUMB_SIZES), width=8, state="readonly"
        )
        size_box.grid(row=0, column=2, sticky="e")
        ttk.Label(bar, text="Size").grid(row=0, column=1, sticky="e", padx=(20, 6))
        bar.columnconfigure(0, weight=1)
        size_box.bind("<<ComboboxSelected>>", lambda _e: self._load_pages())

        self.canvas = tk.Canvas(viewer, background="#E4E9EE", highlightthickness=0)
        self.canvas.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(viewer, command=self.canvas.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scroll.set)
        self.canvas.bind("<Configure>", lambda _e: self._layout_thumbs())
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.canvas.bind(sequence, self._on_wheel)

        self._preview: PdfPreview | None = None
        self._thumbs: list[tuple[int, object]] = []  # (page index, PhotoImage)
        self._render_job: str | None = None
        self._render_generation = 0

    # ---- where the parts go (right, top)
    def _build_course_target(self, side: ttk.Frame) -> int:
        ttk.Label(side, text="Save the parts in the course", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w"
        )
        self.course_dir = tk.StringVar()
        self.exam_name = tk.StringVar()
        self._exams: dict[str, Path] = {}
        ttk.Label(side, text="Course folder").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=(6, 0))
        ttk.Entry(side, textvariable=self.course_dir, width=26).grid(row=1, column=1, sticky="ew", pady=(6, 0))
        ttk.Button(side, text="Browse", command=self._choose_course).grid(row=1, column=2, padx=(6, 0), pady=(6, 0))
        ttk.Label(side, text="Exam").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=(4, 0))
        self.exam_box = ttk.Combobox(side, textvariable=self.exam_name, state="readonly", width=24)
        self.exam_box.grid(row=2, column=1, sticky="ew", pady=(4, 0))
        self.exam_box.bind("<<ComboboxSelected>>", lambda _e: self._refresh_part_names())
        self.course_dir.trace_add("write", lambda *_a: self._refresh_exams())
        ttk.Label(
            side, text="Each part goes into the folder with its name,\ne.g. e. Graded Work\\Exam 1\\High.",
            foreground=MUTED,
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(6, 0))
        return 4

    def _build_folder_target(self, side: ttk.Frame) -> int:
        ttk.Label(side, text="Save the parts in", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w"
        )
        self.split_out_dir = tk.StringVar()
        ttk.Label(side, text="Folder").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=(6, 0))
        ttk.Entry(side, textvariable=self.split_out_dir, width=26).grid(row=1, column=1, sticky="ew", pady=(6, 0))
        ttk.Button(side, text="Browse", command=self._choose_split_out).grid(row=1, column=2, padx=(6, 0), pady=(6, 0))
        self.name_prefix = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            side, text="Start each file name with the PDF's name", variable=self.name_prefix,
            command=self._refresh_name_hint,
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.name_hint = ttk.Label(side, foreground=MUTED)
        self.name_hint.grid(row=3, column=0, columnspan=3, sticky="w", pady=(2, 0))
        self._refresh_name_hint()

        quick = ttk.Frame(side)
        quick.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Label(quick, text="Quick fill: every").grid(row=0, column=0)
        self.every_n = tk.StringVar(value="1")
        ttk.Spinbox(quick, from_=1, to=999, textvariable=self.every_n, width=4).grid(row=0, column=1, padx=4)
        ttk.Label(quick, text="page(s)").grid(row=0, column=2)
        ttk.Button(quick, text="Fill parts", command=self._fill_every_n).grid(row=0, column=3, padx=(8, 0))
        return 5

    def _refresh_name_hint(self) -> None:
        if self.name_prefix.get():
            text = "Folder starts as the PDF's own folder. Files are saved\nas '<PDF name> - <part name>.pdf'."
        else:
            text = "Folder starts as the PDF's own folder. The part name is\nthe whole file name, e.g. 'Signed terms.pdf'."
        self.name_hint.configure(text=text)

    # ---- parts (right, bottom)
    def _build_parts(self, side: ttk.Frame, row: int) -> None:
        ttk.Separator(side).grid(row=row, column=0, columnspan=3, sticky="ew", pady=12)
        ttk.Label(side, text="Parts", font=("Segoe UI", 10, "bold")).grid(row=row + 1, column=0, sticky="w")
        ttk.Label(side, text="Name  |  pages, e.g. 1-4 or 1-3, 7", foreground=MUTED).grid(
            row=row + 1, column=1, columnspan=2, sticky="w"
        )
        self.parts_frame = ttk.Frame(side)
        self.parts_frame.grid(row=row + 2, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        self.parts_frame.columnconfigure(1, weight=1)
        self._part_rows: list[dict[str, object]] = []
        for name in (DEFAULT_PARTS if self.course_mode else ("Part 1", "Part 2")):
            self._add_part_row(name)
        ttk.Button(side, text="+ Add part", command=self._add_part_row).grid(
            row=row + 3, column=0, sticky="w", pady=(6, 0)
        )
        self.split_button = ttk.Button(side, text="Split PDF", command=self._start_split)
        self.split_button.grid(row=row + 4, column=0, columnspan=3, sticky="ew", pady=(14, 6))
        self.split_log = tk.Text(side, height=6, width=44, wrap="word", state="disabled")
        self.split_log.grid(row=row + 5, column=0, columnspan=3, sticky="nsew")
        side.rowconfigure(row + 5, weight=1)

    def _add_part_row(self, name: str = "", pages: str = "") -> None:
        if not name and not self.course_mode:
            name = f"Part {len(self._part_rows) + 1}"
        row = len(self._part_rows)
        name_var, pages_var = tk.StringVar(value=name), tk.StringVar(value=pages)
        if self.course_mode:
            name_box: ttk.Widget = ttk.Combobox(self.parts_frame, textvariable=name_var, width=11)
        else:
            name_box = ttk.Entry(self.parts_frame, textvariable=name_var, width=13)
        name_box.grid(row=row, column=0, sticky="w", pady=2)
        ttk.Entry(self.parts_frame, textvariable=pages_var, width=18).grid(
            row=row, column=1, sticky="ew", padx=(6, 0), pady=2
        )
        record: dict[str, object] = {"name": name_var, "pages": pages_var, "box": name_box}
        remove = ttk.Button(self.parts_frame, text="✕", width=3, command=lambda: self._remove_part_row(record))
        remove.grid(row=row, column=2, padx=(4, 0), pady=2)
        record["widgets"] = [w for w in self.parts_frame.grid_slaves(row=row)]
        self._part_rows.append(record)
        self._refresh_part_names()

    def _remove_part_row(self, record: dict[str, object]) -> None:
        for widget in record["widgets"]:  # type: ignore[union-attr]
            widget.destroy()
        self._part_rows.remove(record)
        for row, item in enumerate(self._part_rows):
            for widget in item["widgets"]:  # type: ignore[union-attr]
                widget.grid_configure(row=row)

    def _clear_part_rows(self) -> None:
        for record in list(self._part_rows):
            self._remove_part_row(record)

    def _fill_every_n(self) -> None:
        """General split: one part per N pages (Part 1 = 1-N, Part 2 = N+1-2N, ...)."""
        if self._preview is None:
            messagebox.showerror("No PDF", "Choose the PDF first.")
            return
        try:
            size = int(self.every_n.get())
            if size < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("Pages per part", "Type a whole number of pages, e.g. 1 or 4.")
            return
        total = self._preview.page_count
        count = -(-total // size)
        if count > 200 and not messagebox.askyesno(
            "Many parts", f"This makes {count} separate PDFs. Continue?"
        ):
            return
        self._clear_part_rows()
        width = len(str(count))
        for number, start in enumerate(range(1, total + 1, size), start=1):
            end = min(start + size - 1, total)
            self._add_part_row(f"Part {number:0{width}d}", f"{start}" if start == end else f"{start}-{end}")

    # ---- choosing files / folders
    def _choose_split_pdf(self) -> None:
        path = filedialog.askopenfilename(title="Choose the PDF to split", filetypes=PDF_TYPES)
        if path:
            self.split_pdf_path.set(path)
            self._load_pages()

    def _choose_course(self) -> None:
        path = filedialog.askdirectory(title="Choose the course folder (e.g. MTH100)")
        if path:
            self.course_dir.set(path)

    def _choose_split_out(self) -> None:
        path = filedialog.askdirectory(title="Choose where to save the parts")
        if path:
            self.split_out_dir.set(path)

    def _refresh_exams(self) -> None:
        text = self.course_dir.get().strip()
        exams = graded_work_exams(Path(text)) if text and Path(text).is_dir() else {}
        self._exams = exams
        self.exam_box.configure(values=list(exams))
        if self.exam_name.get() not in exams:
            self.exam_name.set(next(iter(exams), ""))
        self._refresh_part_names()

    def _exam_folder(self) -> Path | None:
        return self._exams.get(self.exam_name.get()) if self.course_mode else None

    def _refresh_part_names(self) -> None:
        if not self.course_mode:
            return
        exam = self._exam_folder()
        names = (sample_folders(exam) if exam is not None else []) or list(DEFAULT_PARTS)
        for record in getattr(self, "_part_rows", []):
            record["box"].configure(values=names)  # type: ignore[union-attr]

    # ---- viewer
    def _load_pages(self) -> None:
        self._render_generation += 1
        if self._render_job:
            self.after_cancel(self._render_job)
            self._render_job = None
        if self._preview:
            self._preview.close()
            self._preview = None
        self._thumbs = []
        self.canvas.delete("all")

        text = self.split_pdf_path.get().strip()
        if not text:
            return
        try:
            from PIL import ImageTk  # noqa: F401  (checked here so the message is clear)
        except ImportError:
            messagebox.showerror("Missing library", "Page previews need Pillow: pip install -r requirements.txt")
            return
        try:
            self._preview = PdfPreview(Path(text))
        except ProcessingError as exc:
            self.split_info.set(str(exc))
            messagebox.showerror("Cannot open PDF", str(exc))
            return
        if not self.course_mode and not self.split_out_dir.get().strip():
            self.split_out_dir.set(str(Path(text).parent))
        count = self._preview.page_count
        self.split_info.set(f"{Path(text).name}: {count} page(s). Type each part's pages on the right.")
        self._render_next(0, self._render_generation)

    def _render_next(self, index: int, generation: int) -> None:
        """Render one thumbnail per tick so the window stays responsive."""
        self._render_job = None
        if generation != self._render_generation or self._preview is None:
            return
        if index >= self._preview.page_count:
            return
        from PIL import ImageTk

        width = THUMB_SIZES.get(self.thumb_size.get(), 170)
        try:
            image = self._preview.render(index, width)
        except Exception as exc:  # show the error once, keep the pages already drawn
            self.split_info.set(f"Page {index + 1} could not be shown: {exc}")
            return
        self._thumbs.append((index, ImageTk.PhotoImage(image)))
        self._layout_thumbs()
        self._render_job = self.after(1, self._render_next, index + 1, generation)

    def _layout_thumbs(self) -> None:
        if not self._thumbs:
            return
        self.canvas.delete("all")
        width = THUMB_SIZES.get(self.thumb_size.get(), 170)
        gap, label_h = 14, 20
        columns = max(1, (max(self.canvas.winfo_width(), width + 2 * gap) - gap) // (width + gap))
        row_height = 0
        y = gap
        for slot, (index, photo) in enumerate(self._thumbs):
            column = slot % columns
            if column == 0 and slot:
                y += row_height + label_h + gap
                row_height = 0
            x = gap + column * (width + gap)
            tag = f"page{index}"
            self.canvas.create_rectangle(
                x - 1, y - 1, x + photo.width(), y + photo.height(), outline="#B5B5B5", tags=(tag,)
            )
            self.canvas.create_image(x, y, image=photo, anchor="nw", tags=(tag,))
            self.canvas.create_text(
                x + photo.width() // 2, y + photo.height() + 10, text=f"Page {index + 1}",
                font=("Segoe UI", 9, "bold"), tags=(tag,),
            )
            self.canvas.tag_bind(tag, "<Button-1>", lambda _e, i=index: self._show_large(i))
            row_height = max(row_height, photo.height())
        total = y + row_height + label_h + gap
        self.canvas.configure(scrollregion=(0, 0, self.canvas.winfo_width(), total))

    def _on_wheel(self, event: tk.Event) -> None:
        if getattr(event, "num", None) == 4:
            self.canvas.yview_scroll(-3, "units")
        elif getattr(event, "num", None) == 5:
            self.canvas.yview_scroll(3, "units")
        else:
            self.canvas.yview_scroll(int(-event.delta / 40) or (-1 if event.delta > 0 else 1), "units")

    def _show_large(self, index: int) -> None:
        if self._preview is None:
            return
        from PIL import ImageTk

        window = tk.Toplevel(self)
        window.transient(self.app)
        state = {"index": index}
        title = tk.StringVar()
        label = ttk.Label(window)
        label.grid(row=1, column=0, columnspan=3, padx=10, pady=(0, 10))
        bar = ttk.Frame(window, padding=(10, 8))
        bar.grid(row=0, column=0, columnspan=3, sticky="ew")
        bar.columnconfigure(1, weight=1)

        def show() -> None:
            if self._preview is None:
                window.destroy()
                return
            height = max(window.winfo_screenheight() - 220, 400)
            page_width = 700
            image = self._preview.render(state["index"], page_width)
            if image.height > height:
                image = self._preview.render(state["index"], int(page_width * height / image.height))
            photo = ImageTk.PhotoImage(image)
            label.configure(image=photo)
            label.image = photo  # keep a reference
            title.set(f"Page {state['index'] + 1} of {self._preview.page_count}")
            window.title(title.get())

        def move(step: int) -> None:
            if self._preview is None:
                return
            state["index"] = min(max(state["index"] + step, 0), self._preview.page_count - 1)
            show()

        ttk.Button(bar, text="◀ Previous", command=lambda: move(-1)).grid(row=0, column=0)
        ttk.Label(bar, textvariable=title, font=("Segoe UI", 11, "bold")).grid(row=0, column=1)
        ttk.Button(bar, text="Next ▶", command=lambda: move(1)).grid(row=0, column=2)
        window.bind("<Left>", lambda _e: move(-1))
        window.bind("<Right>", lambda _e: move(1))
        window.bind("<Escape>", lambda _e: window.destroy())
        show()

    # ---- split
    def _start_split(self) -> None:
        text = self.split_pdf_path.get().strip()
        if not text or not Path(text).is_file():
            messagebox.showerror("Missing PDF", "Please choose the PDF to split.")
            return
        source = Path(text)

        exam: Path | None = None
        if self.course_mode:
            exam = self._exam_folder()
            if exam is None:
                messagebox.showerror(
                    "Missing exam folder",
                    "Choose the course folder (e.g. MTH100) and the exam. The course folder "
                    "must contain the Graded Work folder created by Folder Setup.\n\n"
                    "For a PDF that is not part of a course file, use 'Split a PDF'.",
                )
                return
        elif not self.split_out_dir.get().strip():
            messagebox.showerror("Missing folder", "Please choose the folder to save the parts in.")
            return

        rows = [
            (str(r["name"].get()).strip(), str(r["pages"].get()).strip())  # type: ignore[union-attr]
            for r in self._part_rows
        ]
        rows = [(name, pages) for name, pages in rows if pages or (self.course_mode and name)]
        if not rows:
            messagebox.showerror("No parts", "Type the pages for at least one part.")
            return
        problems: list[str] = []
        parts: list[SplitPart] = []
        seen: set[str] = set()
        for name, pages in rows:
            if not name:
                problems.append(f"Pages {pages}: the part has no name.")
                continue
            if not pages:
                problems.append(f"{name}: no pages typed (remove the row with ✕ if it is not needed).")
                continue
            key = part_file_name(source, name).lower()
            if not self.course_mode and key in seen:
                problems.append(f'"{name}" is used for two parts. Give each part its own name.')
                continue
            seen.add(key)
            if exam is not None:
                folder = exam / name
                if not folder.is_dir():
                    problems.append(f'{name}: there is no folder "{name}" in {exam}.')
                    continue
            else:
                folder = Path(self.split_out_dir.get().strip())
            parts.append(SplitPart(name, pages, folder))
        if problems:
            messagebox.showerror("Please check the parts", "\n".join(problems[:15]))
            return

        self.split_button.state(["disabled"])
        self._clear(self.split_log)
        prefix = True if self.course_mode else bool(self.name_prefix.get())
        threading.Thread(target=self._split_worker, args=(source, parts, prefix), daemon=True).start()

    def _split_worker(self, source: Path, parts: list[SplitPart], prefix: bool = True) -> None:
        log = lambda message: self.after(0, self._append, self.split_log, message)  # noqa: E731
        try:
            outputs = split_pdf(source, parts, log, prefix)
        except ProcessingError as exc:
            self.after(0, self._split_done, None, str(exc))
        except Exception as exc:
            self.after(0, self._split_done, None, f"Unexpected error: {exc}")
        else:
            self.after(0, self._split_done, outputs, None)

    def _split_done(self, outputs: list[Path] | None, error: str | None) -> None:
        self.split_button.state(["!disabled"])
        if error:
            self._append(self.split_log, error)
            messagebox.showerror("Split failed", error)
            return
        assert outputs is not None
        shown = outputs[:12]
        listing = "\n".join(
            (f"{path.parent.name}\\{path.name}" if self.course_mode else path.name) for path in shown
        )
        more = f"\n...and {len(outputs) - len(shown)} more" if len(outputs) > len(shown) else ""
        where = "" if self.course_mode else f"\n\nin {outputs[0].parent}"
        messagebox.showinfo("PDF split", f"Saved {len(outputs)} file(s):\n{listing}{more}{where}")

    # ---- helpers
    @staticmethod
    def _append(widget: tk.Text, message: str) -> None:
        widget.configure(state="normal")
        widget.insert("end", message + "\n")
        widget.see("end")
        widget.configure(state="disabled")

    @staticmethod
    def _clear(widget: tk.Text) -> None:
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.configure(state="disabled")


__all__ = ["PdfToolsTab", "SplitPanel", "parse_page_ranges"]
