"""Double-click this file (or the desktop shortcut) to open the Course File app without a command window."""

import os
import sys
import traceback
from pathlib import Path

HERE = Path(__file__).resolve().parent
os.chdir(HERE)
sys.path.insert(0, str(HERE))

try:
    from app import CourseFileApp

    CourseFileApp().mainloop()
except Exception:  # there is no console window, so show the problem instead of closing silently
    details = traceback.format_exc()
    (HERE / "startup_error.txt").write_text(details, encoding="utf-8")
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        hint = ""
        if "No module named" in details:
            hint = "\n\nA library is missing. Open a command prompt in this folder and run:\n    pip install -r requirements.txt"
        messagebox.showerror(
            "Course File could not start",
            details.strip().splitlines()[-1] + hint + f"\n\nFull details: {HERE / 'startup_error.txt'}",
        )
    except Exception:
        pass
