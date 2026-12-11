"""Folder Content: go through a course folder and add files to each folder."""
from __future__ import annotations

from pathlib import Path
from tkinter import filedialog, messagebox

from folder_content_processor import copy_files_to_folder, list_leaf_folders
from pages.base import Field, Page
from processor import ProcessingError


class FolderContentPage(Page):
    fields = (Field("root", "Folder root", "folder", "Choose created folder structure root"),)
    button_text = "Start Prompts"
    initial_status = "Choose a folder structure root, then start the guided content prompts."

    def start(self) -> None:
        self.start_prompts()

    def start_prompts(self, root: Path | None = None) -> None:
        """Go through the folders where files go (no sub-folders) and open a file picker for each.

        Folders that only hold other folders (Course file, a. Course Syllabus, e. Graded Work,
        Exam 1 ...) are not asked about. Cancel in the picker skips that folder. Called from this
        page, and automatically after Folder Setup / the Wizard.
        """
        if root is None:
            root = self.require_folder("root", "Missing folder root", "Please choose a valid folder root.")
            if root is None:
                return
        else:
            self.vars["root"].set(str(root))

        self.app.show_page("content")
        self.button.configure(state="disabled")
        self.clear_log()
        self.status.set("Walking folders...")

        try:
            folders = list_leaf_folders(root)
            copied_count = filled_count = skipped_count = 0
            last_dir = ""
            for index, folder in enumerate(folders, start=1):
                relative = folder.relative_to(root) if folder != root else Path(root.name)
                self.status.set(f"Folder {index} of {len(folders)}: {relative}")
                self.log(f"[{index}/{len(folders)}] {relative}")
                self.update_idletasks()

                files = filedialog.askopenfilenames(
                    parent=self.app,
                    title=f"({index} of {len(folders)}) Upload files for: {relative}   - Cancel to skip",
                    initialdir=last_dir or None,
                    filetypes=[("All files", "*.*")],
                )
                if not files:
                    skipped_count += 1
                    self.log("    skipped")
                    continue

                last_dir = str(Path(files[0]).parent)
                copied = copy_files_to_folder(tuple(files), folder)
                copied_count += len(copied)
                filled_count += 1
                for target in copied:
                    self.log(f"    copied: {target.name}")
        except ProcessingError as exc:
            self.status.set("Folder content prompts failed.")
            messagebox.showerror("Folder content failed", str(exc))
        except Exception as exc:
            self.status.set("Folder content prompts failed.")
            messagebox.showerror("Folder content failed", f"Unexpected error: {exc}")
        else:
            self.status.set(f"Done: copied {copied_count} file(s) into {filled_count} folder(s), skipped {skipped_count}.")
            messagebox.showinfo(
                "Course file complete",
                f"Copied {copied_count} file(s) into {filled_count} folder(s).\n"
                f"Skipped {skipped_count} folder(s).\n\n{root}\n\nNext, the app checks which folders are still empty.",
            )
            self.after(0, self.app.pages["check"].check, root)
        finally:
            self.button.configure(state="normal")
