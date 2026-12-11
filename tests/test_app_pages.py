"""Smoke tests for the window: every page is built, refuses empty input, and the main
workflows run through the real pages (in the background thread, as in the app)."""
import time
import tkinter
from pathlib import Path
from tkinter import messagebox

import pytest

import crc_writer
from app import CourseFileApp
from pages.base import Page

FIXTURES = Path(__file__).resolve().parent / "fixtures" / "mth100_winter"


@pytest.fixture(scope="module")
def window():
    # One window for all tests: creating many Tk windows in one process is unreliable on Windows.
    try:
        window = CourseFileApp(show_startup_dialog=False)
    except tkinter.TclError as exc:
        pytest.skip(f"No display for Tk: {exc}")
    window.withdraw()
    yield window
    window.destroy()


@pytest.fixture
def app(window, monkeypatch):
    """The window with every page emptied, and message boxes recorded instead of shown."""
    shown = {"error": [], "info": []}
    monkeypatch.setattr(messagebox, "showerror", lambda title, message, **_: shown["error"].append((title, message)))
    monkeypatch.setattr(messagebox, "showinfo", lambda title, message, **_: shown["info"].append((title, message)))
    for page in window.pages.values():
        if isinstance(page, Page):
            for variable in page.vars.values():
                variable.set("")
            page.status.set(page.initial_status)
            page.clear_log()
    window.show_page("build")
    window.shown = shown
    return window


def _wait(app, page, timeout=60):
    """Run the real main loop (as the app does) until the page's work has finished.

    Background threads may only hand results to Tk while mainloop() runs, so update() is not
    enough here."""
    end = time.monotonic() + timeout

    def check():
        if str(page.button["state"]) != "disabled" or time.monotonic() > end:
            app.quit()
        else:
            app.after(50, check)

    app.after(50, check)
    app.mainloop()
    app.update()
    assert str(page.button["state"]) != "disabled", "page did not finish"


def test_every_page_is_built_in_menu_order(app):
    titles = [app.tabs.tab(tab, "text") for tab in app.tabs.tabs()]
    assert titles == [
        "Build Course File", "Check Course File", "PDF Tools", "Prepare CRC",
        "Syllabus Mapping", "Grade Processing", "CRC Writer", "CRC Inspector",
    ]
    for key in app.pages:
        app._nav_buttons[key].invoke()
        app.update()
        assert app.tabs.select() == str(app.pages[key])
        assert app.page_title.get() == app.PAGES[key][1]


@pytest.mark.parametrize("key", [k for k, v in CourseFileApp.PAGES.items() if issubclass(v[0], Page)])
def test_page_refuses_to_start_with_empty_fields(app, key):
    page = app.pages[key]
    page.button.invoke()
    app.update()
    assert app.shown["error"], f"{key}: no message for empty fields"
    assert str(page.button["state"]) != "disabled"


def test_startup_choice_opens_the_crc_workflow(app):
    dialog = tkinter.Toplevel(app)
    app._choose_startup_task(dialog, "crc")
    assert app.tabs.select() == str(app.pages["prepare"])


@pytest.mark.filterwarnings("ignore:Data Validation extension")
@pytest.mark.parametrize("through_excel", [False, True], ids=["openpyxl", "excel"])
def test_crc_workflow_through_the_pages(app, tmp_path, monkeypatch, through_excel):
    if through_excel:
        pytest.importorskip("win32com.client")
        monkeypatch.setattr(crc_writer, "USE_EXCEL", True)
    syllabus_doc = FIXTURES / "MTH100(R) Syllabus.docx"

    syllabus = app.pages["syllabus"]
    syllabus.vars["syllabus"].set(str(syllabus_doc))
    syllabus.vars["output"].set(str(tmp_path))
    syllabus.button.invoke()
    _wait(app, syllabus)
    assert syllabus.status.get() == "Done: 4 of 4 assessments mapped."
    mapping = next(tmp_path.glob("*_mapping.xlsx"))

    grades = app.pages["grades"]
    grades.vars["grades"].set(str(FIXTURES / "grades detailed.xlsx"))
    grades.vars["mapping"].set(str(mapping))
    grades.vars["output"].set(str(tmp_path))
    grades.button.invoke()
    _wait(app, grades)
    assert grades.status.get() == "Done: 13 students, 4 assessment columns."

    writer = app.pages["writer"]
    for name, value in (
        ("grades", next(tmp_path.glob("*_processed.xlsx"))), ("mapping", mapping),
        ("crc", FIXTURES / "CRC_MTH100(R)_Winter (1).xlsx"), ("syllabus", syllabus_doc), ("output", tmp_path),
    ):
        writer.vars[name].set(str(value))
    writer.button.invoke()
    _wait(app, writer)
    assert writer.status.get() == "Manual scores needed for 2 target columns."

    manual = next(tmp_path.glob("*_manual_scores.xlsx"))
    from test_mth100_real_class import _split_final

    _split_final(manual)
    writer.vars["manual"].set(str(manual))
    monkeypatch.setattr(writer, "ask_letter_map", lambda *_: {"US": "U"})
    writer.button.invoke()
    _wait(app, writer, timeout=120)
    log = writer.log_box.get("1.0", "end")
    assert writer.status.get() == "Done: filled CRC for 13 students, 3 flagged.", log
    assert "Check passed" in log
    if through_excel and "Excel could not be used" in log:
        pytest.skip("Microsoft Excel is not available on this computer.")
    assert ("Saved through Excel" in log) == through_excel, log


def _press(page, text):
    """Press one of the buttons the Prepare CRC page shows under its steps."""
    for button in page.next_buttons.winfo_children():
        if button["text"] == text:
            button.invoke()
            return
    raise AssertionError(f"no {text!r} button; shown: {[b['text'] for b in page.next_buttons.winfo_children()]}")


def _icons(page):
    return [str(page.rows[key]["icon"]["text"]) for key, _title, _help in page.steps]


def _fill_prepare(page, tmp_path):
    page.vars["syllabus"].set(str(FIXTURES / "MTH100(R) Syllabus.docx"))
    page.vars["grades"].set(str(FIXTURES / "grades detailed.xlsx"))
    page.vars["crc"].set(str(FIXTURES / "CRC_MTH100(R)_Winter (1).xlsx"))
    page.vars["output"].set(str(tmp_path))


@pytest.mark.filterwarnings("ignore:Data Validation extension")
def test_prepare_crc_runs_all_steps_and_stops_only_for_manual_scores(app, tmp_path, monkeypatch):
    from test_mth100_real_class import _split_final

    page = app.pages["prepare"]
    monkeypatch.setattr(page, "ask_letter_map", lambda *_: {"US": "U"})
    _fill_prepare(page, tmp_path)
    page.button.invoke()
    _wait(app, page)

    # steps 1 and 2 ran by themselves; step 3 waits for the Final Exam split by LO
    assert _icons(page) == ["✓", "✓", "!"], page.log_box.get("1.0", "end")
    assert page.status.get() == "Waiting for you: scores to split by LO."
    assert page.manual is not None and page.manual.is_file()
    assert page.processed.name.endswith("_processed.xlsx") and page.mapping.name.endswith("_mapping.xlsx")

    _split_final(page.manual)
    _press(page, "Continue")
    _wait(app, page, timeout=120)
    log = page.log_box.get("1.0", "end")
    assert _icons(page) == ["✓", "✓", "✓"], log
    assert page.status.get() == "Done: CRC filled for 13 students, 3 flagged."
    assert "Check passed" in log
    assert [b["text"] for b in page.next_buttons.winfo_children()] == ["Open the CRC", "Show in folder"]
    assert len(list(tmp_path.glob("*_filled.xlsx"))) == 1


def test_prepare_crc_waits_when_the_mapping_needs_checking(app, tmp_path, monkeypatch):
    import pages.prepare_crc_page as prepare
    from syllabus_processor import process_syllabus_file

    def one_missing(*args):
        result = process_syllabus_file(*args)
        return {**result, "to_review": ["Exam 2"]}

    monkeypatch.setattr(prepare, "process_syllabus_file", one_missing)
    page = app.pages["prepare"]
    calls = []
    monkeypatch.setattr(page, "_step_grades", lambda: calls.append("grades"))
    _fill_prepare(page, tmp_path)
    page.button.invoke()
    _wait(app, page)

    assert _icons(page) == ["!", "○", "○"]
    assert calls == []  # nothing runs on until the user says so
    assert "Please check these in the mapping file: Exam 2." in str(page.next_text["text"])
    _press(page, "Continue")
    assert calls == ["grades"] and _icons(page)[0] == "✓"


def test_prepare_crc_marks_the_step_that_failed(app, tmp_path):
    page = app.pages["prepare"]
    _fill_prepare(page, tmp_path)
    page.vars["grades"].set(str(FIXTURES / "MTH100(R) Syllabus.docx"))  # not a workbook
    page.button.invoke()
    _wait(app, page)
    assert _icons(page) == ["✓", "✗", "○"]
    assert page.status.get() == "Stopped at step 2."
    assert app.shown["error"][0][0] == "Could not process the grades"


def test_check_course_file_lists_empty_folders_and_adds_files(app, tmp_path, monkeypatch):
    from tkinter import filedialog

    from folder_processor import create_folder_structure_from_zip

    root = Path(create_folder_structure_from_zip(None, tmp_path, None, "MTH100")["output_path"])
    syllabus = root / "Course file" / "a. Course Syllabus" / "Current"
    (syllabus / "Syllabus.docx").write_text("x")
    (root / "Course file" / "i. SET" / "desktop.ini").write_text("x")  # does not count

    page = app.pages["check"]
    page.vars["root"].set(str(root))
    page.button.invoke()
    _wait(app, page)
    rows = [page.table.item(i, "text") for i in page.table.get_children()]
    assert len(rows) == 23 and str(Path("Course file", "i. SET")) in rows
    assert str(Path("Course file", "a. Course Syllabus", "Current")) not in rows
    assert page.summary["text"] == "1 of 24 folders have files: 23 still empty"
    first = page.table.selection()[0]
    assert page.table.set(first, "section") == "a. Course Syllabus"  # Previous

    note = tmp_path / "note.pdf"
    note.write_text("x")
    monkeypatch.setattr(filedialog, "askopenfilenames", lambda **_: (str(note),))
    page.add_button.invoke()
    _wait(app, page)
    assert (Path(first) / "note.pdf").is_file()
    assert len(page.table.get_children()) == 22


def test_check_course_file_reports_a_complete_course_file(app, tmp_path):
    for name in ("a/one", "b"):
        (tmp_path / name).mkdir(parents=True)
        (tmp_path / name / "file.pdf").write_text("x")
    page = app.pages["check"]
    page.vars["root"].set(str(tmp_path))
    page.button.invoke()
    _wait(app, page)
    assert page.summary["text"] == "✓ Complete: all 2 folders have files"
    assert page.status.get() == "Complete: every folder has at least one file."
    assert "disabled" in page.add_button.state()


def test_build_course_file_runs_all_four_steps(app, tmp_path, monkeypatch):
    from tkinter import filedialog

    source = tmp_path / "my files"
    source.mkdir()
    for name in ("MTH100 Syllabus.docx", "Exam 1.pdf"):
        (source / name).write_text("x")
    extra = tmp_path / "attendance.xlsx"
    extra.write_text("x")
    answers = iter([(str(extra),)])
    monkeypatch.setattr(filedialog, "askopenfilenames", lambda **_: next(answers, ()))

    page = app.pages["build"]
    page.vars["course"].set("MTH100")
    page.vars["output"].set(str(tmp_path / "out"))
    page.vars["source"].set(str(source))
    page.button.invoke()
    _wait(app, page)

    root = tmp_path / "out" / "MTH100"
    assert _icons(page) == ["✓", "✓", "!", "○"], page.log_box.get("1.0", "end")
    assert "Created 32 folders, as in the standard course file." == str(page.rows["create"]["detail"]["text"])
    assert app.pages["check"].vars["root"].get() == str(root)
    assert any(root.rglob("MTH100 Syllabus.docx")) and any(root.rglob("Exam 1.pdf"))

    _press(page, "Add files folder by folder")  # the first folder gets a file, the rest are skipped
    _wait(app, page)
    assert _icons(page) == ["✓", "✓", "✓", "!"]
    assert "Added 1 file(s) to 1 folder(s)" in str(page.rows["add"]["detail"]["text"])
    assert page.status.get().startswith("Done: ") and "still empty" in page.status.get()
    assert [b["text"] for b in page.next_buttons.winfo_children()] == [
        "Show the empty folders", "Add files folder by folder", "Open the course folder",
    ]
    _press(page, "Show the empty folders")
    _wait(app, app.pages["check"])
    assert app.tabs.select() == str(app.pages["check"])


def test_build_course_file_continues_an_existing_folder(app, tmp_path, monkeypatch):
    import pages.build_course_file_page as build

    root = tmp_path / "MTH100"
    for name in ("Course file/a. Syllabus", "Course file/b. Exams"):
        (root / name).mkdir(parents=True)
        (root / name / "file.pdf").write_text("x")
    monkeypatch.setattr(build, "choose_course_folder", lambda *_: ("MTH100", True))

    page = app.pages["build"]
    page.vars["course"].set("MTH100")
    page.vars["output"].set(str(tmp_path))
    page.button.invoke()
    _wait(app, page)
    assert _icons(page) == ["✓", "○", "✓", "✓"]
    assert page.status.get() == "Done: the course file is complete."
    assert sorted(p.name for p in root.rglob("*")) == ["Course file", "a. Syllabus", "b. Exams", "file.pdf", "file.pdf"]
