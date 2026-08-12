"""GxP-flavoured Markdown → Word conversion.

Builds a version-history table, a definitions table, and a footer with title
and version on top of pandoc's Markdown→docx output. Metadata is sourced
from optional YAML frontmatter on the markdown file; ``title`` and
``version`` can be overridden via function args.

Architecture: the GxP prefix (title heading, version table, definitions
table, page break) is rendered as **markdown** and prepended to the body
markdown before pandoc converts the whole thing. That way every table —
prefix and body alike — flows through pandoc and ends up using the same
styling. Post-conversion we open the docx to set page orientation, install
the footer, and apply bold-header / zebra-row styling to every table.
"""

from __future__ import annotations

import tempfile
from datetime import date
from pathlib import Path
from typing import Any, Iterable, Sequence

import frontmatter
from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Inches

from .core import _ensure_pandoc  # noqa: F401  (ensures import path stays alive)
from .core import md_to_docx


# ---- Frontmatter parsing -------------------------------------------------


def _parse_frontmatter(md_path: Path) -> tuple[dict[str, Any], str]:
    """Split frontmatter from body. Returns (metadata, body_text)."""
    post = frontmatter.load(md_path)
    return dict(post.metadata or {}), post.content


# ---- Prefix construction as markdown ------------------------------------


def _md_escape_cell(value: Any) -> str:
    """Escape a value for use as a markdown table cell."""
    s = "" if value is None else str(value)
    # Collapse line breaks and escape pipe.
    return s.replace("\r", " ").replace("\n", " ").replace("|", r"\|").strip()


def _md_table(headers: Sequence[str], rows: Iterable[Sequence[Any]]) -> str:
    """Render a GFM-style markdown table."""
    head_line = "| " + " | ".join(_md_escape_cell(h) for h in headers) + " |\n"
    sep_line = "|" + "|".join(["---"] * len(headers)) + "|\n"
    body_lines = []
    for row in rows:
        cells = [_md_escape_cell(c) for c in row]
        # Pad with empties if the row is short.
        while len(cells) < len(headers):
            cells.append("")
        body_lines.append("| " + " | ".join(cells) + " |\n")
    if not body_lines:
        # Always emit at least one empty data row so the table renders.
        body_lines.append("|" + "|".join([" "] * len(headers)) + "|\n")
    return head_line + sep_line + "".join(body_lines)


_VERSION_HEADERS = ("Version", "Date", "Author", "Description")
_DEFINITION_HEADERS = ("Term", "Definition")


def _build_prefix_markdown(
    title: str,
    versions: list[dict[str, Any]] | None,
    definitions: list[dict[str, Any]] | None,
) -> str:
    """Build the GxP prefix (title + version table + definitions table +
    page break) as a markdown string."""
    parts: list[str] = []
    if title:
        parts.append(f"# {title}\n\n")
    parts.append("# Version History\n\n")
    parts.append(_md_table(
        _VERSION_HEADERS,
        [
            (
                e.get("version", ""),
                e.get("date", ""),
                e.get("author", ""),
                e.get("description", ""),
            )
            for e in (versions or [{}])
        ],
    ))
    parts.append("\n# Definitions\n\n")
    parts.append(_md_table(
        _DEFINITION_HEADERS,
        [
            (e.get("term", ""), e.get("definition", ""))
            for e in (definitions or [{}])
        ],
    ))
    # Pandoc converts \newpage into a docx page break (raw_tex is enabled
    # for markdown input by default).
    parts.append("\n\\newpage\n\n")
    return "".join(parts)


# ---- Page setup ---------------------------------------------------------


def _apply_landscape(doc: DocxDocument) -> None:
    """Flip every section to landscape Letter (11" × 8.5")."""
    for section in doc.sections:
        section.orientation = WD_ORIENT.LANDSCAPE
        section.page_width = Inches(11)
        section.page_height = Inches(8.5)


def _set_footer(doc: DocxDocument, title: str, version: str) -> None:
    """Set a footer on every section: '<title> — v<version>' left, page # right.

    Uses a single paragraph with a right tab so the two fields sit on the
    same line. The tab position is computed from each section's actual
    usable width so it aligns correctly in both portrait and landscape.
    """
    label = f"{title} — v{version}" if (title or version) else ""
    for section in doc.sections:
        footer = section.footer
        for p in list(footer.paragraphs):
            p.clear()

        para = footer.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        page_w = section.page_width or Inches(8.5)
        left = section.left_margin or Inches(1)
        right = section.right_margin or Inches(1)
        usable_emu = int(page_w) - int(left) - int(right)
        usable_twips = max(1440, int(usable_emu / 914400 * 1440))

        pPr = para._p.get_or_add_pPr()
        tabs = OxmlElement("w:tabs")
        tab = OxmlElement("w:tab")
        tab.set(qn("w:val"), "right")
        tab.set(qn("w:pos"), str(usable_twips))
        tabs.append(tab)
        pPr.append(tabs)

        if label:
            para.add_run(label)
        para.add_run("\t")
        page_run = para.add_run()
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = " PAGE "
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        page_run._r.append(fld_begin)
        page_run._r.append(instr)
        page_run._r.append(fld_sep)
        page_run._r.append(fld_end)


# ---- Table styling: bold header + alternating row shading ----------------


_ZEBRA_FILL = "DEEBF7"  # Office "Blue, Accent 1, Lighter 80%" — soft pale blue


def _shade_cell(cell, hex_fill: str) -> None:
    """Apply a solid background fill to a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn("w:shd")):
        tcPr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _bold_runs_in_cell(cell) -> None:
    """Bold every run already present in the cell, or add a bold-flag pPr default."""
    for paragraph in cell.paragraphs:
        if not paragraph.runs:
            pPr = paragraph._p.get_or_add_pPr()
            rPr = OxmlElement("w:rPr")
            b = OxmlElement("w:b")
            rPr.append(b)
            pPr.append(rPr)
            continue
        for run in paragraph.runs:
            run.bold = True


def _style_tables(doc: DocxDocument) -> None:
    """Apply bold header row + alternating light-blue / white body shading
    to every table in the document.

    Header is row 0. Body rows start at index 1; even-indexed body rows
    (i.e. the 2nd, 4th, 6th data rows) get the light-blue fill so the
    first data row sits flush against the header in plain white.
    """
    for table in doc.tables:
        if not table.rows:
            continue
        for cell in table.rows[0].cells:
            _bold_runs_in_cell(cell)
        for body_idx, row in enumerate(table.rows[1:], start=1):
            if body_idx % 2 == 0:
                for cell in row.cells:
                    _shade_cell(cell, _ZEBRA_FILL)


# ---- Public entry point -------------------------------------------------


def md_to_docx_gxp(
    md_path: str | Path,
    docx_path: str | Path,
    title: str | None = None,
    version: str | None = None,
    landscape: bool = False,
) -> Path:
    """GxP-formatted Markdown → Word.

    Reads optional YAML frontmatter from the markdown file. Builds a Word
    document with:

    1. A title heading (from frontmatter ``title`` or the ``title`` argument).
    2. A version-history table. If frontmatter has ``versions:``, those are
       rendered verbatim. Otherwise a single auto-populated row is written
       with the current ``version`` and today's date (Author and Description
       left blank for the user to fill).
    3. A definitions table (from frontmatter ``definitions:``, or one empty row).
    4. A page break.
    5. The markdown body, converted by pandoc.
    6. A footer on every page reading "<title> — v<version>", with page number.

    When ``landscape`` is True, the page is set to Letter landscape
    (11" × 8.5"); useful for wide tables.

    Architecture: the prefix (title + version table + definitions table +
    page break) is constructed as markdown and prepended to the body
    markdown, then pandoc converts the whole document. That keeps every
    table uniform — same style, same column behavior, same look — and
    keeps all of pandoc's style/numbering references self-consistent so
    Word does not report unreadable content.
    """
    md_path = Path(md_path)
    docx_path = Path(docx_path)
    docx_path.parent.mkdir(parents=True, exist_ok=True)

    meta, body = _parse_frontmatter(md_path)
    effective_title = title if title is not None else str(meta.get("title", "") or "")
    effective_version = version if version is not None else str(meta.get("version", "") or "")
    versions = meta.get("versions") if isinstance(meta.get("versions"), list) else None
    definitions = meta.get("definitions") if isinstance(meta.get("definitions"), list) else None

    # Auto-populate the version table with the current version + today if
    # frontmatter has no ``versions:`` list. Single row, overwritten on every
    # export — appropriate while the document is pre-1.0.
    if not versions and effective_version:
        versions = [{
            "version": effective_version,
            "date": date.today().isoformat(),
            "author": "",
            "description": "",
        }]

    prefix_md = _build_prefix_markdown(effective_title, versions, definitions)
    full_md = prefix_md + body

    with tempfile.TemporaryDirectory() as td:
        full_md_path = Path(td) / "full.md"
        full_docx_path = Path(td) / "full.docx"
        full_md_path.write_text(full_md, encoding="utf-8")

        # Single pandoc run produces the whole document.
        md_to_docx(full_md_path, full_docx_path)

        doc = Document(full_docx_path)

        if landscape:
            _apply_landscape(doc)
        _set_footer(doc, effective_title, effective_version)
        _style_tables(doc)

        doc.save(docx_path)

    return docx_path.resolve()
