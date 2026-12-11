# Future ideas (saved 2026-11-28, updated 2026-12-10)

## Open

1. **Try the Excel save from the app window.** The CRC Writer saves through Excel, and `tests/test_app_pages.py` runs it through the pages in the background, as the app does. Still worth one real run by hand: check that the log says "Saved through Excel" and "Check passed". Also try the shared `Course File.exe` on a colleague's computer once.

## Done

- **Fewer pages (2026-12-11).** Course File Wizard, Folder Setup, Folder Content and Folder Auto Fill are one **Build Course File** page with four steps (create, put your files in place, add the rest, check); an existing course folder can be continued. Course Documents was removed. The CRC single-step pages are under **Advanced**. The menu: Build Course File, Check Course File, PDF Tools, Prepare CRC.
- **PDF Tools: free file names (2026-12-10).** Split a PDF can save a part as just '<part name>.pdf' (untick "Start each file name with the PDF's name").
- **CLO sheet: empty cells stay blank (2026-12-10).** The filled CRC links student cells with =IF(...="","",...), so unused rows and missing scores no longer count as zeros in the LO averages.
- **Split by LO from question marks (2026-12-10).** The manual-scores file has an '<assessment> questions' sheet: type each question's LO and the marks per question; the app adds them up per LO.
- **Standard course file without a ZIP (2026-12-10).** Folder Setup and the Wizard create the 32 standard folders when no ZIP is given.
- **Sharing (2026-12-10).** Version number in the window, `python build_exe.py` makes `dist\Course File <version>.zip` (the .exe and a Word user guide from `USER_GUIDE.md`).
- **Tidy-up (2026-12-10).** The data files from `Documents\CRC APP` were moved to `Documents\Course File data\from CRC APP`; the old code copies went to the Recycle Bin. The code is on GitHub (keep the repository private: `tests/fixtures` holds real, anonymised scores).
- **MTB101 dropped (2026-12-10).** Not to be built into the app; `mtb101_crc_columns.py` stays as a standalone script.
- **Prepare CRC page (2026-12-10).** One page runs syllabus → grades → CRC and passes the files on itself; it stops only for mapping rows to check and for manual scores, then Continue. Ends with the flagged students and Open / Show in folder buttons. The four single-step pages stay, under "CRC, one step at a time".
- **CRC Writer keeps the template intact (2026-12-10).** The filled CRC is saved through Excel: drop-down lists, print settings and SharePoint metadata are kept, and totals are calculated. Falls back to openpyxl when Excel is not available.
- **CRC Writer checks its own result (2026-12-10).** The filled CRC is read back and compared with the processed grades before it is kept.
- **`app.py` broken up (2026-12-10).** One file per page in `pages/`, shared parts in `pages/base.py`, and window tests in `tests/test_app_pages.py`. No behaviour changes.
- **Real-class test (2026-12-10).** `tests/test_mth100_real_class.py` runs the whole workflow on MTH100 Winter (anonymised) against hand-worked results.
- **Audit fixes and cleanups (2026-12-10).** Max points no longer read from a date in a column name; a student called "Max" no longer ends the CRC table; hidden errors before a CRC run are shown; Folder Auto Fill copies each file once; shared helpers in `processor.py`; app icon committed.
