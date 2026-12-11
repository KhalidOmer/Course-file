# Course File – User Guide

Course File helps you put together a course file and fill the CRC (Comprehensive Review of the Course) workbook. It runs on Windows. Nothing is uploaded anywhere: the app only reads the files you choose and saves new files in the folder you choose. Your own files are never changed.

## Getting started

1. Copy **Course File.exe** to your computer, for example to your Documents folder.
2. Double-click it. The first time, Windows may say it protected your PC, because the app is not signed. Choose **More info**, then **Run anyway**.
3. The app asks what you want to do: **Prepare CRC**, **Prepare All Course Files**, or **Open Full App**. You can reach every page from the menu on the left at any time.

Microsoft Excel should be installed. The app uses it to save the filled CRC so that the template keeps its drop-down lists and print settings. Without Excel the CRC is still filled, but those parts of the template are lost.

## Prepare the CRC

Open **Prepare CRC** from the menu.

1. Choose the four files:
   - **Syllabus**: the course syllabus (Word, .docx).
   - **Grades from the LMS**: the grade export (Excel) downloaded from the LMS grade centre.
   - **CRC template**: the empty CRC workbook for the course.
   - **Save results in**: a folder for the results.
2. Press **Prepare CRC**. Three steps run one after another: read the syllabus, process the grades, fill the CRC. Each step shows a tick when it is done and an **Open** button for the file it made.
3. The app stops only when you have something to do:
   - **Check the syllabus mapping.** The syllabus did not make some learning outcomes (LOs) or weights clear. Press **Open mapping file**, fix the rows named, save and close the file, then press **Continue**.
   - **Split marks by LO.** An assessment (usually the Final Exam) counts towards more than one LO in the CRC. Press **Open manual scores file**. Either type each student's LO scores in the yellow cells, or go to the sheet called, for example, **Final Exam questions**: type the LO of each question in row 2 and paste each student's mark per question below. The app adds them up per LO. Save and close the file, then press **Continue**.
4. Before writing letters, the app asks which letter to write for each grade in the syllabus. It shows which letters the CRC template counts.
5. At the end, the app checks the filled CRC against the grades, then shows **The CRC is ready** with **Open the CRC** and **Show in folder**. Students with a missing assessment are listed. Their letter is left blank, so enter I, W, etc. yourself.

Your template is never changed. The filled copy is saved as *<template name>_filled.xlsx*.

## Prepare the course file

Open **Build Course File** from the menu.

1. Type the **Course name**, for example *MTH100*, and choose where to **Save** it.
2. **Your files (optional)**: a folder holding your syllabus, exams, answer keys and so on. Files whose names match a course-file folder are copied there automatically.
3. **Earlier course file (optional)**: a ZIP of an earlier course file whose folders you want to copy. Leave it empty to get the standard folders (a. Course Syllabus … k. Summary of actions for improvement).
4. Press **Build Course File**. Four steps run, each with a tick when done: create the folders, put your files in place, add the rest, check.
5. When some folders are still empty, press **Add files folder by folder**. A file picker opens for each empty folder in turn; choose its files, or press **Cancel** to skip it. You can also skip this and come back later.
6. The last step lists the folders that are still empty.

If a folder with the course name already exists, you choose: **Continue with it** (to add files and check it; nothing in it is changed), or make a **new folder for another semester**, for example *MTH100 Fall 2026-27*.

## Check that the course file is complete

Open **Check Course File**, choose the course folder (for example *MTH100*) and press **Check**. The app goes through every folder and lists the ones that are still empty. Select one and press **Add files to this folder**, or double-click it to open it. The check runs again after each change, until it says **Complete**. Build Course File also runs it as its last step.

## PDF Tools

- **Graded Work samples**: split one scanned PDF of graded exams into the course's High, Average and Low folders. Click a page to see it larger.
- **Split a PDF**: split any PDF into parts. Untick *Start each file name with the PDF's name* to name each file freely.
- **Combine PDFs**: join several PDFs into one, in the order you choose.

## When something goes wrong

- The app explains each problem in plain words and saves nothing wrong. Fix what it says and run again.
- The log under each page shows every step in detail. When asking for help, copy the log and say which **version** you have. The version is shown at the top left of the window, under *Course File*.
