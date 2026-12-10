"""Build the package to share with colleagues: dist\\Course File <version>.zip.

It holds Course File.exe (one file, no Python needed) and the user guide as a Word file.

    pip install -r requirements.txt pyinstaller
    python build_exe.py
"""
from __future__ import annotations

import re
import subprocess
import sys
import zipfile
from pathlib import Path

from docx import Document

from version import VERSION

HERE = Path(__file__).resolve().parent
DIST = HERE / "dist"


def build_exe() -> Path:
    subprocess.run(
        [
            sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--noconsole", "--onefile",
            "--name", "Course File",
            "--icon", str(HERE / "assets" / "course_file.ico"),
            "--add-data", f"{HERE / 'assets'}{';' if sys.platform == 'win32' else ':'}assets",
            "--distpath", str(DIST), "--workpath", str(HERE / "build"), "--specpath", str(HERE / "build"),
            str(HERE / "Course File.pyw"),
        ],
        check=True,
        cwd=HERE,
    )
    return DIST / ("Course File.exe" if sys.platform == "win32" else "Course File")


def _add_text(paragraph, text: str) -> None:
    """Add text with **bold** and *italic* marks."""
    for part in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", text):
        if part.startswith("**"):
            paragraph.add_run(part[2:-2]).bold = True
        elif part.startswith("*") and len(part) > 1:
            paragraph.add_run(part[1:-1]).italic = True
        elif part:
            paragraph.add_run(part)


def build_user_guide(markdown: Path, target: Path) -> Path:
    """USER_GUIDE.md as a Word file (headings, numbered and bulleted lists, paragraphs)."""
    document = Document()
    for line in markdown.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.startswith("#"):
            level = len(stripped) - len(stripped.lstrip("#"))
            document.add_heading(stripped.lstrip("#").strip(), level=0 if level == 1 else level - 1)
        elif re.match(r"^\d+\.\s", stripped):
            _add_text(document.add_paragraph(style="List Number"), re.sub(r"^\d+\.\s", "", stripped))
        elif stripped.startswith("- "):
            style = "List Bullet 2" if line.startswith("   ") else "List Bullet"
            _add_text(document.add_paragraph(style=style), stripped[2:])
        else:
            _add_text(document.add_paragraph(), stripped)
    document.add_paragraph().add_run(f"Version {VERSION}").italic = True
    document.save(target)
    return target


def main() -> None:
    exe = build_exe()
    guide = build_user_guide(HERE / "USER_GUIDE.md", DIST / "Course File - User Guide.docx")
    package = DIST / f"Course File {VERSION}.zip"
    with zipfile.ZipFile(package, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.write(exe, exe.name)
        archive.write(guide, guide.name)
    print(f"\nReady to share: {package}")


if __name__ == "__main__":
    main()
