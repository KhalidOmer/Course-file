"""Split and combine PDFs (graded-work samples), and render pages for the preview.

Splitting and combining use pypdf; page previews use pypdfium2 + Pillow. The source PDFs are
only read, never changed, and an existing output is never overwritten.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path

from processor import ProcessingError, available_output_path, safe_name

GRADED_WORK_PATTERN = re.compile(r"graded\s*work", re.IGNORECASE)


@dataclass
class SplitPart:
    name: str
    pages: str  # as typed, e.g. "1-4, 9"
    folder: Path


# --- page ranges -------------------------------------------------------------------------


def parse_page_ranges(text: str, page_count: int) -> list[int]:
    """'1-4, 7, 9-10' -> [0, 1, 2, 3, 6, 8, 9] (0-based, in the order typed).

    Pages are numbered from 1 as in a PDF viewer. Raises ProcessingError with a plain message
    for anything that is not a valid page of this PDF.
    """
    cleaned = (text or "").strip()
    if not cleaned:
        raise ProcessingError("No pages were typed.")
    pages: list[int] = []
    for chunk in re.split(r"[,;]", cleaned):
        chunk = chunk.strip()
        if not chunk:
            continue
        match = re.fullmatch(r"(\d+)\s*(?:[-–—]|to)\s*(\d+)", chunk, re.IGNORECASE)
        if match:
            first, last = int(match.group(1)), int(match.group(2))
        elif chunk.isdigit():
            first = last = int(chunk)
        else:
            raise ProcessingError(f'"{chunk}" is not a page or a range like 1-4.')
        if first > last:
            raise ProcessingError(f'"{chunk}": the first page is after the last page.')
        if first < 1 or last > page_count:
            raise ProcessingError(f'"{chunk}": this PDF has pages 1 to {page_count} only.')
        for page in range(first, last + 1):
            if page - 1 not in pages:
                pages.append(page - 1)
    if not pages:
        raise ProcessingError("No pages were typed.")
    return pages


def describe_pages(pages: Iterable[int]) -> str:
    """[0, 1, 2, 6] -> '1-3, 7' (1-based)."""
    numbers = sorted({page + 1 for page in pages})
    parts: list[str] = []
    start = previous = None
    for number in numbers:
        if start is None:
            start = previous = number
        elif number == previous + 1:
            previous = number
        else:
            parts.append(f"{start}" if start == previous else f"{start}-{previous}")
            start = previous = number
    if start is not None:
        parts.append(f"{start}" if start == previous else f"{start}-{previous}")
    return ", ".join(parts)


# --- reading -------------------------------------------------------------------------------


def _reader(path: Path):
    from pypdf import PdfReader
    from pypdf.errors import PdfReadError

    path = Path(path)
    if path.suffix.lower() != ".pdf" or not path.is_file():
        raise ProcessingError(f"{path.name} is not a PDF file.")
    try:
        reader = PdfReader(str(path))
        if reader.is_encrypted:
            try:
                if not reader.decrypt(""):
                    raise ProcessingError(f"{path.name} is password-protected. Remove the password first.")
            except ProcessingError:
                raise
            except Exception as exc:
                raise ProcessingError(f"{path.name} is password-protected. Remove the password first.") from exc
        _ = len(reader.pages)
    except ProcessingError:
        raise
    except (PdfReadError, ValueError, OSError) as exc:
        raise ProcessingError(f"{path.name} could not be read as a PDF ({exc}).") from exc
    return reader


def page_count(path: Path) -> int:
    return len(_reader(path).pages)


# --- split / combine -----------------------------------------------------------------------


def part_file_name(source: Path, part_name: str, prefix: bool = True) -> str:
    """File name for a part: '<PDF name> - <part name>.pdf', or '<part name>.pdf' without prefix."""
    name = part_name.strip()
    if name.lower().endswith(".pdf"):
        name = name[:-4].strip()
    name = safe_name(name, "part")
    return f"{safe_name(Path(source).stem, 'part')} - {name}.pdf" if prefix else f"{name}.pdf"


def split_pdf(
    source: Path,
    parts: Sequence[SplitPart],
    log: Callable[[str], None] | None = None,
    prefix: bool = True,
) -> list[Path]:
    """Save each part's pages as '<source name> - <part name>.pdf' in the part's folder.

    With prefix=False the part name is the whole file name ('<part name>.pdf').

    Every part is checked before anything is written, so a typing mistake writes nothing.
    """
    logger = log or (lambda message: None)
    from pypdf import PdfWriter

    source = Path(source)
    reader = _reader(source)
    total = len(reader.pages)
    if not parts:
        raise ProcessingError("Add at least one part with its pages.")

    problems: list[str] = []
    planned: list[tuple[SplitPart, list[int]]] = []
    for part in parts:
        label = part.name.strip() or "(no name)"
        if not part.name.strip():
            problems.append("A part has no name.")
            continue
        try:
            pages = parse_page_ranges(part.pages, total)
        except ProcessingError as exc:
            problems.append(f"{label}: {exc}")
            continue
        planned.append((part, pages))
    if problems:
        raise ProcessingError("Nothing was saved. Please fix:\n- " + "\n- ".join(problems))

    used: dict[int, list[str]] = {}
    for part, pages in planned:
        for page in pages:
            used.setdefault(page, []).append(part.name.strip())
    shared = {page: names for page, names in used.items() if len(names) > 1}
    if shared:
        logger(
            "Note: these pages are in more than one part: "
            + "; ".join(f"page {page + 1} ({', '.join(names)})" for page, names in sorted(shared.items()))
        )
    unused = [page for page in range(total) if page not in used]
    if unused:
        logger(f"Note: pages not in any part (not saved): {describe_pages(unused)}")

    outputs: list[Path] = []
    for part, pages in planned:
        folder = Path(part.folder)
        folder.mkdir(parents=True, exist_ok=True)
        writer = PdfWriter()
        for page in pages:
            writer.add_page(reader.pages[page])
        target = available_output_path(folder / part_file_name(source, part.name, prefix))
        with target.open("wb") as handle:
            writer.write(handle)
        outputs.append(target)
        logger(f"{part.name.strip()}: pages {describe_pages(pages)} -> {target}")
    return outputs


def combine_pdfs(
    files: Sequence[Path],
    output: Path,
    log: Callable[[str], None] | None = None,
) -> Path:
    """Join the PDFs in the given order into one new file (never overwrites)."""
    logger = log or (lambda message: None)
    from pypdf import PdfWriter

    if len(files) < 2:
        raise ProcessingError("Choose at least two PDFs to combine.")
    readers = [(Path(path), _reader(Path(path))) for path in files]  # check all before writing
    output = Path(output)
    if output.suffix.lower() != ".pdf":
        output = output.with_suffix(".pdf")
    resolved_inputs = {path.resolve() for path, _ in readers}
    output.parent.mkdir(parents=True, exist_ok=True)
    target = available_output_path(output)
    if target.resolve() in resolved_inputs:
        target = available_output_path(output.with_name(f"{output.stem}_combined.pdf"))

    writer = PdfWriter()
    for path, reader in readers:
        for page in reader.pages:
            writer.add_page(page)
        logger(f"Added {path.name} ({len(reader.pages)} page(s))")
    with target.open("wb") as handle:
        writer.write(handle)
    logger(f"Saved {target}")
    return target


# --- graded work folders -------------------------------------------------------------------


def find_graded_work_folder(course_root: Path) -> Path | None:
    """The 'e. Graded Work' folder inside a course folder (any depth), or the folder itself."""
    course_root = Path(course_root)
    if GRADED_WORK_PATTERN.search(course_root.name):
        return course_root
    matches = sorted(
        (path for path in course_root.rglob("*") if path.is_dir() and GRADED_WORK_PATTERN.search(path.name)),
        key=lambda path: (len(path.parts), str(path).lower()),
    )
    return matches[0] if matches else None


def graded_work_exams(course_root: Path) -> dict[str, Path]:
    """{'Exam 1': ..., 'Exam 2': ..., 'Final': ...} from the Graded Work folder."""
    graded = find_graded_work_folder(course_root)
    if graded is None:
        return {}
    return {path.name: path for path in sorted(graded.iterdir(), key=lambda p: p.name.lower()) if path.is_dir()}


def sample_folders(exam_folder: Path) -> list[str]:
    """Sub-folders of an exam folder, High / Average / Low first if present."""
    names = [path.name for path in Path(exam_folder).iterdir() if path.is_dir()]
    order = {"high": 0, "average": 1, "low": 2}
    return sorted(names, key=lambda name: (order.get(name.lower(), 3), name.lower()))


# --- preview -------------------------------------------------------------------------------


class PdfPreview:
    """Renders pages of one PDF as Pillow images. Use from a single thread at a time."""

    def __init__(self, path: Path) -> None:
        import pypdfium2 as pdfium

        _reader(path)  # same checks and messages as split/combine
        try:
            self._document = pdfium.PdfDocument(str(path))
        except Exception as exc:
            raise ProcessingError(f"{Path(path).name} could not be shown ({exc}).") from exc
        self.page_count = len(self._document)

    def render(self, index: int, width: int):
        page = self._document[index]
        try:
            scale = max(width / page.get_width(), 0.05)
            return page.render(scale=scale).to_pil()
        finally:
            page.close()

    def close(self) -> None:
        self._document.close()
