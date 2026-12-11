# Course File Desktop App

A Windows desktop app (Python + Tkinter) that helps instructors build course-file folders,
process LMS grade exports, map syllabus assessments to learning outcomes, and fill CRC
(Comprehensive Review of the Course) Excel workbooks.

Working blocks:

- Build Course File (create the course-file folders, put your files in place, add the rest,
  check it) and Check Course File (list the folders that are still empty).
- Prepare CRC (syllabus → grades → filled CRC in one run), and its steps on their own:
  Syllabus Mapping (DOCX syllabus → draft assessment / weight / LO mapping).
- Grade Processing (LMS grade export → one clean column per assessment).
- CRC Inspector (report of a CRC workbook's structure).
- CRC Writer (fills a copy of a CRC workbook; manual LO split where needed).
- PDF Tools (split a scanned PDF into High / Average / Low samples, or combine PDFs).

All files are chosen inside the app. Originals are never modified: every block writes new
files, and an existing output is never overwritten (a `_2`, `_3`, ... copy is made instead).

## Start the app

**Once:** install the libraries, then make the desktop icon.

1. Open a command prompt in this folder and run `pip install -r requirements.txt`.
2. Double-click **`Create Desktop Shortcut.bat`**. A **Course File** icon appears on the Desktop.

**Every time after that:** double-click the **Course File** icon. No command prompt is needed. The
window opens maximised.

- Double-clicking **`Course File.pyw`** in this folder does the same.
- If the app cannot start (for example a library is missing), a message says why and the
  details are saved in `startup_error.txt` in this folder.
- If you move this folder, run `Create Desktop Shortcut.bat` again.
- From a command prompt, `python app.py` still works.

Python 3.10 or later is required (tested with 3.12).

## Share the app with colleagues

```powershell
pip install -r requirements.txt pyinstaller
python build_exe.py
```

This creates `dist\Course File <version>.zip`, holding `Course File.exe` (one file, with the
icon; colleagues do not need Python) and `Course File - User Guide.docx`, made from
`USER_GUIDE.md`. Send them the zip. If Windows blocks the unsigned app, they choose
`More info` → `Run anyway`.

It also creates `dist\website\`: a download page (`index.html`, from `website\index.html`,
filled in with the version, date and size) with the zip and the user guide beside it. Upload
the whole folder to a website, for example the department's intranet; any web server that
serves plain files will do.

The version (`version.py`) is shown in the window title and under *Course File* in the menu, so
a reported problem can be matched to a build. Raise it before sharing a new build: the last
number for fixes, the middle one for new features.

## Look

The pages are listed in a side menu, grouped as **Course File** (Build Course File, Check
Course File, PDF Tools), **CRC** (Prepare CRC) and **Advanced** (Syllabus Mapping, Grade
Processing, CRC Writer and CRC Inspector: the steps of Prepare CRC on their own). Colours and fonts are set in
`theme.py`; the icon is in `assets` (redraw it with `python make_icon.py`).

`app.py` holds only the window (side menu, page area, startup chooser). Each page is its own
file in `pages/` (e.g. `pages/crc_writer_page.py`), and `pages/base.py` holds what they share:
the form, log, status line, action button and running the work in the background.
`tests/test_app_pages.py` builds the window and runs the main workflows through the pages.

## Startup Task Chooser

When the app opens it asks what you want to do: `Prepare CRC` (opens the Prepare CRC page),
`Prepare All Course Files` (opens Build Course File) or `Open Full App`. All tabs remain
available either way.

## CRC workflow

The easiest way is the **Prepare CRC** page: choose the syllabus, the grade export from the LMS,
the CRC template and a folder for the results, then press **Prepare CRC**. It runs the steps
below one after another and passes each file on by itself. It stops only when you have
something to do in Excel: check mapping rows the syllabus did not make clear, or split a mark
by LO in the manual-scores file. Then press **Continue**. At the end it shows the flagged
students and buttons to open the CRC or its folder.

The same steps, one page each:

1. **Syllabus Mapping** – choose the syllabus `.docx`. Creates `<syllabus name>_mapping.xlsx`.
2. **Review the mapping.** It is a draft. Check every row whose Confidence is not `Detected`.
3. **Grade Processing** – choose the LMS export and the mapping. Creates
   `<export name>_processed.xlsx`.
4. **CRC Writer** – choose processed grades, mapping, CRC template, syllabus (for the grading
   key) and an output folder. If an assessment covers more than one LO column in the CRC, the
   first run creates `<CRC name>_manual_scores.xlsx` and stops.
5. Fill the yellow cells of the manual-scores workbook (see its `Instructions` sheet). Or let
   the app split by question: on the `<assessment> questions` sheet (e.g. `Final Exam
   questions`), type the LO of each question in row 2 and paste each student's mark per question
   below. The app adds them up per LO; a value typed on `Manual Scores` wins. As always, the LO
   scores must add up to the assessment's grade.
6. Run **CRC Writer** again with the manual-scores workbook selected. The app asks which letter
   to write for each syllabus grade (see *Letters*), then creates `<CRC name>_filled.xlsx`.

## Syllabus Mapping

Reads the syllabus tables and writes a `Mapping` sheet with these columns:

| Column | Meaning |
|---|---|
| Assessment | Canonical name, e.g. `Exam 1`, `Final Exam`, `Homework`, `Quiz 2`, `Midterm` |
| Learning Outcomes | LOs linked to the assessment, e.g. `LO3, LO4` |
| Weight | Syllabus weight of the whole assessment |
| LO Weights | Per-LO split when the syllabus lists the assessment once per CLO, e.g. `LO3: 15, LO4: 15` |
| Max Points | Empty. Optional: fill it to give the maximum raw score of a single-column assessment |
| Confidence | `Detected`, or `Needs review: ...` with the reason |
| Evidence | Syllabus rows the row was built from |

Weights when one assessment appears on several CLO rows (MTH100: Final Exam 15% for CLO3 and
15% for CLO4): the row weights are added up and the total over all assessments is checked
against 100. If adding gives 100 the split is kept in `LO Weights`. If instead taking one row
per assessment gives 100, the rows repeated the full weight and that is used. Otherwise
the rows are marked `Needs review`. The app never invents a weight.

## Grade Processing

Output: a `Processed Grades` sheet (`ID`, `First Name`, `Last Name`, one column per assessment
from the mapping) and a `Scales` sheet that states, for each assessment, what it is out of, how
it was calculated, which source columns were used and how many blank entries were left out.

Rules (confirmed with the course owner):

- **Maximum points are never guessed.** They come from the column header (`Exam 1 /25`,
  `out of 25`, or the LMS form `Exam 1 [Total Pts: 25 Score]`) or, for a single-column
  assessment, from `Max Points` in the mapping. If a score needs scaling and no maximum is
  available, processing stops and lists the columns to fix.
- **Several columns for one assessment** (Homework 1–4) are combined with **equal weight**:
  the average of each column's percentage, scaled to the syllabus weight.
- **Blank (not submitted) entries are left out** of that average, not counted as zero. The log
  and the `Scales` sheet report how many were left out.
- A student with no score at all for an assessment gets a blank, never 0.
- Without a mapping (or without a weight), no weight is invented: a single column is copied as
  is, and several columns are scaled to their combined maximum.
- Columns are matched by assessment name with number boundaries (`Quiz 1` does not pick up
  `Quiz 10`), and category totals such as `Homework Total` are ignored.

Accepted files: `.xlsx`, `.xlsm`, and LMS tab-separated text exports saved as `.xls`
(UTF-8, UTF-16 or Windows-1252). A genuine Excel 97-2003 binary `.xls` must be re-saved as
`.xlsx` first; the app says so.

## CRC Writer

**Saved through Excel.** On a Windows PC with Microsoft Excel, the CRC Writer copies the
template and lets a hidden Excel change only the student cells. Everything else in the template
is kept (drop-down lists, print settings, SharePoint metadata), and the totals and averages are
calculated before the file is saved. If Excel cannot be used, it saves with openpyxl instead and
says so in the log (see *Known limitations*). The template itself is never changed.

The CRC layout is **read from the template**, not assumed:

- the sheet (normally `Grade Sheet`) with a header row containing First Name, Last Name and ID;
- the LO row above it (`LO 1`, `CLO 2`, ...) and the assessment-name row above that (merged
  cells such as `Final Exam` over two LO columns are understood);
- the maximum points under each LO column in the header row (MTH100: 25, 25, 15, 15, 20);
- the `Total` and `Letter` columns;
- the student block, which ends just above the first footer row (`Average`, `% Satisfactory`,
  ...). MTH100 has rows 6–38, so room for 33 students.

What it does:

- Clears every student row in the block first (names, IDs, scores, totals and letters), so
  nothing from an earlier class is left behind. Template numbering is kept.
- Writes each LO score as a number, the total as `=SUM(...)` over the LO columns, and the
  letter from the syllabus grading key.
- Refuses to write, and explains why, when:
  - a score is outside `0..max` for its CRC column;
  - a manual LO split does not add up to the student's assessment grade;
  - there are more students than template rows. Insert rows inside the block in Excel first,
    so the footer formulas grow with it.
- Leaves the LO cells and the letter blank for a student missing a whole assessment, and lists
  them as **flagged** so you can enter `I`, `W`, etc. yourself.
- Works with any assessment names the mapping and CRC share (Quiz, Midterm, Project, ...).
- Matches IDs as text, so `1102864`, `1102864.0` and `" 1102864 "` are the same student.
- **Checks the result before keeping it.** After saving, it reads the filled CRC back and
  compares every student row with the processed grades: ID and names, each assessment's LO
  scores (they must add up to the grade), the Total formula (it must add up exactly the LO
  columns), the letter from the grading key, and that unused rows are empty. If anything
  differs, the file is deleted and the log lists the differences. The log says
  `Check passed` when everything matches.

### Manual LO scores

When one assessment feeds several LO columns (MTH100: Final Exam → LO3 and LO4), the per-LO
split must come from the marked papers, so the app asks for it. The manual-scores workbook has
the `Source Grade` for each assessment and one yellow cell per LO. The `Instructions` sheet
lists each column's CRC target and maximum. Leave the cells blank only when the source grade is
blank.

### Letters

The syllabus grading key is read from the table with `Grade` and `Percentage` headers. Letters
with `+`/`-` are kept, and bands are treated as lower bounds, so 89.5 falls in `85 - 89` rather
than between bands. The percentage is `total / sum of CRC maximum points × 100`.

Before writing, the app asks **which letter to write for each syllabus grade** and shows the
letters the template's own grade count looks for. MTH100: the syllabus says `US`, but the
template's COUNTIF counts `U`. The choice is made per run.

## Folder blocks

- **Check Course File** goes through every folder where files go (folders with no
  sub-folders) and lists the empty ones, with the section each is in. Select one to open it or
  to add files to it; the check then runs again. System files (`desktop.ini`, `Thumbs.db`)
  and Office lock files (`~$...`) do not count.
- **Build Course File** runs four steps, each shown with a tick when done:
  1. **Create the folders.** The folders of a ZIP of an earlier course file (no files), or
     with no ZIP the standard course file (32 folders, from
  `a. Course Syllabus` to `k. Summary of actions for improvement`, listed in
  `folder_processor.DEFAULT_STRUCTURE`). The folders go inside a folder named after the course
  you type in **Course name**:

  ```
  <output folder>\MTH100\Course file\a. Course Syllabus\...
  ```

  If `MTH100` already exists in the output folder, the app asks whether to **continue with
  it** (steps 2 to 4 on the existing folder; nothing in it is changed or removed) or to make a
  **new folder for another semester**. For a new one it asks for the **semester** (Fall, Winter, Spring, Summer, or type another) and the **academic
  year** (e.g. `2026-27`) and creates `MTH100 Fall 2026-27` instead. If that name is taken too,
  it says so and waits for another choice. Cancel creates nothing.

  Absolute or `..` paths inside the ZIP stay inside the output folder, and characters Windows
  does not allow in folder names (in the ZIP or the course name, including `/`, so `2025/26`
  becomes `2025-26`) are replaced with `-`.
  2. **Put your files in place** (optional): each file in **Your files** is copied to the one
     folder that fits its name best: the folder whose path names the most of what the file
     name says (syllabus, previous, CRC/comprehensive review, attendance, Exam 1/2, Final,
     answer key/solution/marking, graded work, mapping, homework) and the fewest other things.
     So `Exam 1.pdf` goes to `c. Assessments\Exam 1` and `Exam 1 Answer Key.pdf` to
     `d. Instructor worked answers and marking\Exam 1`. A file that fits no folder, or several
     equally well, is not copied and is listed in the log.
  3. **Add the rest**: the app goes through the folders that are still empty, in order, and
     opens a file picker for each, titled e.g.
     `(1 of 20) Files for: Course file\a. Course Syllabus\Current`. It first asks whether to
     start, so this step can be skipped and done later. Folders that
  only hold other folders (`Course file`, `a. Course Syllabus`, `c. Assessments`,
  `e. Graded Work`, `Exam 1`, ...) are not asked about, so a file cannot end up beside
  `Current` and `Previous` by mistake. For MTH100 that is 24 prompts. Choose the files for that
  folder, or press **Cancel** to skip it. The picker opens where you last picked files, and the
  files are copied, not moved.
  4. **Check**: lists the folders that are still empty, with buttons to see them in Check
     Course File, add files folder by folder again, or open the course folder.

Copied files never overwrite existing ones (they are renamed instead).

## PDF Tools

Three pages. In each, the original PDFs are never changed, and an existing file is never
overwritten (`_2` is added). Password-protected PDFs must be unlocked first.

In both split pages, every page of the PDF is shown as a small picture with its page number
(Size: Small, Medium, Large). Click a page to see it large; use Previous / Next or the arrow
keys. Type each part's pages as `1-4`, `5-7`, or `1-3, 7`. Everything is checked before anything
is saved: a page that does not exist or a part without a name stops the split and nothing is
written. The log notes pages that are in no part, or in more than one.

**Graded Work samples** – for a scanned PDF holding the High, Average and Low papers.
Choose the course folder (e.g. `MTH100`, filled in automatically after Build Course File) and the
exam (`Exam 1`, `Exam 2`, `Final`, read from `e. Graded Work`). Type the pages for High,
Average and Low and click **Split PDF**. Each part goes into its folder, e.g.
`e. Graded Work\Exam 1\High\<PDF name> - High.pdf`.

**Split a PDF** – for any PDF, not tied to a course. The parts are saved in the PDF's own
folder unless you choose another, as `<PDF name> - <part name>.pdf`. Name each part as you like
(two parts cannot share a name). **Quick fill: every N pages** makes the parts for you, e.g.
every 1 page gives one PDF per page, every 4 pages gives `Part 1` = 1-4, `Part 2` = 5-8, ...

**Combine PDFs** – add PDFs, put them in order with Move up / Move down, choose the file name
and click **Combine**.

## Tests and samples

```powershell
pip install pytest
python -m pytest tests
```

Most tests use synthetic data, built by the sample generators, and check the numbers against
values worked out by hand (see the comments in `tests/test_crc_writer.py`).

`tests/test_mth100_real_class.py` runs the whole CRC workflow on a real class (MTH100 Winter)
and checks every student's scores, total and letter against values worked out by hand. Its
files in `tests/fixtures/mth100_winter` are the real syllabus, grade export and CRC template
with student names and IDs, staff names and emails replaced. They were made with
`python tests/make_mth100_fixtures.py "<folder with the real files>"`, which stops if any
original name, ID or email is left.

Sample generators (synthetic data, shaped like the real MTH100 files):

- `create_sample_syllabus.py` – syllabus with an assessment/weight table and a grading key.
- `create_sample_grades.py` – LMS-style export with `[Total Pts: n Score]` headers, one blank
  homework and one blank final.
- `create_sample_crc.py` – CRC template with the MTH100 Grade Sheet layout (10 student rows).
- `create_sample_zip.py` – a sample course-file ZIP for the folder steps.
- `create_sample_pdf.py` – a 12-page labelled PDF (High 1-4, Average 5-7, Low 8-12) to try
  PDF Tools: `python create_sample_pdf.py`.

## Known limitations

- **Template features without Excel.** When Microsoft Excel or pywin32 is not available, the
  CRC Writer saves with openpyxl, which drops some parts of the template: the drop-down lists
  in the course, section and semester cells, printer settings, and SharePoint metadata. Values
  and formulas are kept. The log says which way the file was saved.
- **Diluted CRC results in the MTH100 template.** The template's `CLO sheet` copies all 33
  student rows from the Grade Sheet, and an empty row counts as 0. So the CLO-sheet averages,
  and the Comprehensive Review results built on them, are lower than the Grade Sheet's when
  the class has fewer than 33 students (the Spring 2025-26 file shows 17% against 44%). This
  is in the template itself, not the app.
- **Formulas without Excel.** A file saved with openpyxl is set to recalculate when opened; its
  totals and averages appear once it has been opened and saved in Excel. A file saved through
  Excel already has them.
- **Putting your files in place** (Build Course File, step 2) goes by words in the file name
  only, so any filename containing "final" is treated as a Final Exam file, and a graded-work
  scan is never placed (it could be High, Average or Low).
- **`mtb101_crc_columns.py`** is a separate MTB101 command-line helper, not used by the app. It
  splits each assessment across CLOs in proportion to the student's total score, using
  hard-coded weights. It contains two different weight sets and a fixed A–F scale; check them
  against the MTB101 syllabus before use.
