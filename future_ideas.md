# Future ideas (saved 2026-11-28, updated 2026-12-10)

## Open

1. **PDF Tools – Split a PDF: naming the saved files.** Let the user choose the full file name for each part (e.g. Part 1 → "Contract intro", Part 2 → "Signed terms"). Today the part name is editable but the file is always saved as "<PDF name> - <part name>.pdf"; the idea is to allow a free file name per part, for example with an option to drop the "<PDF name> - " prefix.

2. **CRC Writer – make it follow the CRC file more closely.** Still open:
   - one CRC screen (syllabus, grades and CRC in a single run);
   - fix the CLO-sheet formulas so empty student rows don't lower the results (the user decides);
   - split the Final Exam by LO automatically from question scores;
   - decide how MTB101 should be handled (`mtb101_crc_columns.py`: keep, bring into the app, or delete; its hard-coded weights need checking against the MTB101 syllabus).

3. **Sharing the app with colleagues.** How to give it to other people to install and use. Options: a one-click Windows .exe (PyInstaller, with icon); or a zip with a setup script that installs Python libraries and makes the desktop icon; plus a short user guide. Show a version number in the window, so a reported problem can be matched to a version.

4. **No previous course file structure.** What happens when someone has no older course-file ZIP to copy the folders from. Possible answers: a built-in default structure (the MTH100 one: a. Course Syllabus … k. Summary of actions for improvement), an editable folder list, or building the structure from an existing folder instead of a ZIP.

5. **Break up `app.py`.** It holds every page of the app (about 1,750 lines) and has no tests. Move each page into its own file, like `pdf_tab.py`, one at a time and with no behaviour changes.

6. **Backup and tidy-up.** Put the code in a private GitHub repository (`tests/fixtures` holds real, anonymised scores). Then remove the old copies in `Documents\CRC APP` (top folder, `CRC APP Handover`, `Updated 2026-11-27`, `Updated 2026-11-28`) after moving the data files still needed to a folder outside the code.

7. **Try the Excel save from the app window.** The CRC Writer now saves through Excel; it was tested directly but not yet from the app's window with a real run. Check that the log says "Saved through Excel" and "Check passed".

## Done

- **CRC Writer keeps the template intact (2026-12-10).** The filled CRC is saved through Excel: drop-down lists, print settings and SharePoint metadata are kept, and totals are calculated. Falls back to openpyxl when Excel is not available.
- **CRC Writer checks its own result (2026-12-10).** The filled CRC is read back and compared with the processed grades before it is kept.
- **Real-class test (2026-12-10).** `tests/test_mth100_real_class.py` runs the whole workflow on MTH100 Winter (anonymised) against hand-worked results.
- **Audit fixes and cleanups (2026-12-10).** Max points no longer read from a date in a column name; a student called "Max" no longer ends the CRC table; hidden errors before a CRC run are shown; Folder Auto Fill copies each file once; shared helpers in `processor.py`; app icon committed.
