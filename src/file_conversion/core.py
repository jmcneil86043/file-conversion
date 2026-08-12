"""Core conversion functions.

Pure functions that take and return file paths. Stdout/stderr is left to the
caller (CLI or MCP server) so the library stays quiet by default.
"""

from __future__ import annotations

import csv
import re
import shutil
import subprocess
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.shared import Inches
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


class PandocMissing(RuntimeError):
    """Raised when pandoc is required but not installed on the host."""

    def __init__(self) -> None:
        super().__init__(
            "pandoc is required for Markdown → Word conversion but was not "
            "found on PATH. Install it with `brew install pandoc` and try again."
        )


# ---- CSV → XLSX ----


def csv_to_xlsx(csv_path: str | Path, xlsx_path: str | Path, sheet_name: str = "Sheet1") -> Path:
    """Convert a single CSV file to a one-sheet XLSX.

    Header row (first row) is bolded. Column widths are sized from content
    using a simple max-length heuristic capped at 60.
    """
    csv_path = Path(csv_path)
    xlsx_path = Path(xlsx_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name[:31] or "Sheet1"  # Excel sheet name limit

    with csv_path.open("r", newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        col_widths: dict[int, int] = {}
        for row_idx, row in enumerate(reader, start=1):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)
                col_widths[col_idx] = max(col_widths.get(col_idx, 0), len(value or ""))

        # Bold the header row if there was at least one row.
        if ws.max_row >= 1:
            for cell in ws[1]:
                cell.font = Font(bold=True)

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 8), 60)

    wb.save(xlsx_path)
    return xlsx_path.resolve()


# ---- XLSX → CSVs (one per sheet) ----


_INVALID_FILENAME_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def _sanitise_sheet_name(name: str) -> str:
    cleaned = _INVALID_FILENAME_CHARS.sub("_", name).strip().strip(".")
    return cleaned or "sheet"


def xlsx_to_csvs(xlsx_path: str | Path, output_dir: str | Path) -> list[Path]:
    """Write one CSV file per sheet in the workbook to ``output_dir``.

    Naming rules:
    - Single-sheet workbook  → ``<basename>.csv``
    - Multi-sheet workbook   → ``<basename>__<SheetName>.csv`` per sheet
    - Files whose name starts with ``~$`` (Excel lock files) are skipped.

    Existing files are overwritten. Returns the list of written paths in sheet
    order. Sheet names are sanitised for filesystem use.
    """
    xlsx_path = Path(xlsx_path)
    if xlsx_path.name.startswith("~$"):
        return []

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    basename = xlsx_path.stem
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    sheets = wb.worksheets
    multi_sheet = len(sheets) > 1

    written: list[Path] = []
    seen_names: set[str] = set()
    for sheet in sheets:
        if multi_sheet:
            sanitised = _sanitise_sheet_name(sheet.title)
            # Disambiguate collisions after sanitisation (e.g. "A/B" and "A?B").
            candidate = f"{basename}__{sanitised}.csv"
            n = 2
            while candidate in seen_names:
                candidate = f"{basename}__{sanitised}_{n}.csv"
                n += 1
        else:
            candidate = f"{basename}.csv"
        seen_names.add(candidate)

        target = output_dir / candidate
        with target.open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            for row in sheet.iter_rows(values_only=True):
                writer.writerow(["" if v is None else v for v in row])
        written.append(target.resolve())

    wb.close()
    return written


# ---- Markdown → Word (plain) ----


def _ensure_pandoc() -> str:
    path = shutil.which("pandoc")
    if not path:
        raise PandocMissing()
    return path


def _apply_landscape(doc: DocxDocument) -> None:
    """Flip every section to landscape Letter (11" × 8.5")."""
    for section in doc.sections:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11)
        section.page_height = Inches(8.5)


def md_to_docx(md_path: str | Path, docx_path: str | Path, landscape: bool = False) -> Path:
    """Convert Markdown to Word via pandoc.

    When ``landscape`` is True, the output is reopened after conversion and
    every section is set to Letter landscape (11" × 8.5"); useful for wide
    tables. Otherwise pandoc's page setup is left untouched.

    Raises ``PandocMissing`` if pandoc is not installed on PATH.
    """
    md_path = Path(md_path)
    docx_path = Path(docx_path)
    docx_path.parent.mkdir(parents=True, exist_ok=True)

    pandoc = _ensure_pandoc()
    subprocess.run(
        [pandoc, "--from=markdown", "--to=docx", "-o", str(docx_path), str(md_path)],
        check=True,
    )

    if landscape:
        doc = Document(str(docx_path))
        _apply_landscape(doc)
        doc.save(str(docx_path))

    return docx_path.resolve()
