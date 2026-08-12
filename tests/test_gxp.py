"""Tests for the GxP markdown→docx variant."""

from __future__ import annotations

import re
import shutil
import zipfile
from datetime import date
from pathlib import Path

import pytest
from docx import Document

from file_conversion.gxp import md_to_docx_gxp


PANDOC_AVAILABLE = shutil.which("pandoc") is not None
pytestmark = pytest.mark.skipif(not PANDOC_AVAILABLE, reason="pandoc not on PATH")


SAMPLE_MD = """\
---
title: Cleaning SOP
version: "1.2"
versions:
  - version: "1.0"
    date: 2026-01-01
    author: John McNeil
    description: Initial release
  - version: "1.2"
    date: 2026-05-11
    author: John McNeil
    description: Updated cleaning agent
definitions:
  - term: SOP
    definition: Standard Operating Procedure
  - term: PPE
    definition: Personal Protective Equipment
---

# Purpose

Describe cleaning of the bioreactor between batches.

# Procedure

1. Don PPE.
2. Drain residual buffer.
3. Apply cleaning solution.
"""


def test_gxp_doc_contains_tables_and_body(tmp_path: Path) -> None:
    md = tmp_path / "sop.md"
    md.write_text(SAMPLE_MD, encoding="utf-8")
    out = md_to_docx_gxp(md, tmp_path / "sop.docx")
    assert out.exists()

    doc = Document(str(out))
    # Two prefix tables: version, definitions.
    assert len(doc.tables) >= 2

    version_table = doc.tables[0]
    assert version_table.rows[0].cells[0].text == "Version"
    assert version_table.rows[0].cells[3].text == "Description"
    # Two data rows from frontmatter.
    assert version_table.rows[1].cells[0].text == "1.0"
    assert version_table.rows[2].cells[0].text == "1.2"

    definitions_table = doc.tables[1]
    assert definitions_table.rows[0].cells[0].text == "Term"
    assert definitions_table.rows[1].cells[0].text == "SOP"
    assert definitions_table.rows[2].cells[0].text == "PPE"

    # Body content from the markdown should appear in the doc text.
    full_text = "\n".join(p.text for p in doc.paragraphs)
    assert "Purpose" in full_text
    assert "Don PPE." in full_text


def test_gxp_footer_contains_title_and_version(tmp_path: Path) -> None:
    md = tmp_path / "sop.md"
    md.write_text(SAMPLE_MD, encoding="utf-8")
    out = md_to_docx_gxp(md, tmp_path / "sop.docx", title="Override Title", version="9.9")

    doc = Document(str(out))
    section = doc.sections[0]
    footer_text = "\n".join(p.text for p in section.footer.paragraphs)
    assert "Override Title" in footer_text
    assert "v9.9" in footer_text


def test_gxp_table_styling_bold_header_and_zebra(tmp_path: Path) -> None:
    """Tables should have bold first-row text and alternating light-blue shading
    on body rows (white, blue, white, blue, ...)."""
    from docx.oxml.ns import qn

    md = tmp_path / "tbl.md"
    md.write_text(
        "# Table doc\n\n"
        "| A | B |\n|---|---|\n| 1 | one |\n| 2 | two |\n| 3 | three |\n| 4 | four |\n",
        encoding="utf-8",
    )
    out = md_to_docx_gxp(md, tmp_path / "tbl.docx", title="T", version="0.1")
    doc = Document(str(out))

    # The body table is the last one (version + definitions come first).
    assert len(doc.tables) >= 3
    body_tbl = doc.tables[-1]
    assert body_tbl.rows[0].cells[0].text == "A"

    # Header row must have at least one bold run.
    header_bolds = []
    for cell in body_tbl.rows[0].cells:
        for para in cell.paragraphs:
            for run in para.runs:
                if run.bold:
                    header_bolds.append(run.text)
    assert header_bolds, "expected header row to contain bold runs"

    def is_shaded(cell) -> bool:
        tcPr = cell._tc.tcPr
        if tcPr is None:
            return False
        shd = tcPr.find(qn("w:shd"))
        return shd is not None and shd.get(qn("w:fill")) not in (None, "auto", "FFFFFF")

    # row 1 (first data row) -> not shaded; row 2 -> shaded; row 3 -> not; row 4 -> shaded
    assert not is_shaded(body_tbl.rows[1].cells[0])
    assert is_shaded(body_tbl.rows[2].cells[0])
    assert not is_shaded(body_tbl.rows[3].cells[0])
    assert is_shaded(body_tbl.rows[4].cells[0])


def test_gxp_landscape_sets_page_dimensions(tmp_path: Path) -> None:
    """``landscape=True`` should set page_width=11", page_height=8.5",
    orientation=LANDSCAPE. Portrait mode leaves whatever pandoc emits
    (typically defaults inherited from Word) untouched."""
    from docx.enum.section import WD_ORIENT
    from docx.shared import Inches

    md = tmp_path / "wide.md"
    md.write_text("# Wide doc\n\nBody.\n", encoding="utf-8")

    landscape = md_to_docx_gxp(
        md, tmp_path / "l.docx", title="T", version="0.1", landscape=True
    )
    l_section = Document(str(landscape)).sections[0]
    assert l_section.page_width == Inches(11)
    assert l_section.page_height == Inches(8.5)
    assert l_section.orientation == WD_ORIENT.LANDSCAPE


def test_gxp_no_frontmatter_autopopulates_version_row(tmp_path: Path) -> None:
    """With no `versions:` in frontmatter but a `version` argument, the
    version table should have a single auto-populated row: current version
    + today's date, with Author / Description blank."""
    md = tmp_path / "plain.md"
    md.write_text("# Just a doc\n\nBody.\n", encoding="utf-8")
    out = md_to_docx_gxp(md, tmp_path / "plain.docx", title="T", version="0.7")
    doc = Document(str(out))

    # Header row + one auto-populated data row.
    version_table = doc.tables[0]
    assert len(version_table.rows) == 2
    assert version_table.rows[1].cells[0].text == "0.7"
    assert version_table.rows[1].cells[1].text == date.today().isoformat()
    assert version_table.rows[1].cells[2].text == ""  # Author
    assert version_table.rows[1].cells[3].text == ""  # Description

    # Definitions table still has one empty row when no frontmatter.
    definitions_table = doc.tables[1]
    assert len(definitions_table.rows) == 2
    assert definitions_table.rows[1].cells[0].text == ""


def test_gxp_all_style_refs_resolve(tmp_path: Path) -> None:
    """Sanity check: every pStyle/rStyle/tblStyle/numId reference in the
    document body should resolve in styles.xml / numbering.xml.

    This is the core guarantee of the pandoc-base architecture and is the
    regression test for the long string of 'Word reports unreadable content'
    issues that motivated the refactor.
    """
    md = tmp_path / "rich.md"
    md.write_text(
        "# Doc\n\n"
        "A paragraph with **bold** and `code`.\n\n"
        "- bullet one\n- bullet two\n\n"
        "1. ordered one\n2. ordered two\n\n"
        "| A | B |\n|---|---|\n| 1 | 2 |\n",
        encoding="utf-8",
    )
    out = md_to_docx_gxp(md, tmp_path / "out.docx", title="T", version="0.1")

    with zipfile.ZipFile(out) as z:
        body = z.read("word/document.xml").decode()
        styles = z.read("word/styles.xml").decode()
        numbering = (
            z.read("word/numbering.xml").decode()
            if "word/numbering.xml" in z.namelist() else ""
        )

    defined_styles = set(re.findall(r'w:styleId="([^"]+)"', styles))
    defined_nums = set(re.findall(r'<w:num w:numId="([^"]+)"', numbering))

    for tag, label in (("pStyle", "pStyle"), ("rStyle", "rStyle"), ("tblStyle", "tblStyle")):
        for ref in set(re.findall(rf'<w:{tag} w:val="([^"]+)"', body)):
            assert ref in defined_styles, f"undefined {label}: {ref!r}"

    for ref in set(re.findall(r'<w:numId w:val="([^"]+)"', body)):
        assert ref in defined_nums, f"undefined numId: {ref!r}"


def test_gxp_pandoc_base_preserves_body_style_refs(tmp_path: Path) -> None:
    """The pandoc-base architecture should preserve pandoc's own style
    references (Compact, FirstParagraph, Table, VerbatimChar, ...) intact
    in the body — they resolve against pandoc's styles.xml, which is now
    the doc's styles.xml. Pure existence check that the architecture is
    working as intended."""
    md = tmp_path / "code.md"
    md.write_text(
        "# Doc\n\nA paragraph.\n\n```python\nx = 1\n```\n",
        encoding="utf-8",
    )
    out = md_to_docx_gxp(md, tmp_path / "out.docx", title="T", version="0.1")
    with zipfile.ZipFile(out) as z:
        body = z.read("word/document.xml").decode()
        styles = z.read("word/styles.xml").decode()
    # At least one of pandoc's signature styles should still be referenced
    # AND defined.
    pandoc_styles = {"Compact", "FirstParagraph", "BodyText", "VerbatimChar"}
    defined = set(re.findall(r'w:styleId="([^"]+)"', styles))
    refd_p = set(re.findall(r'<w:pStyle w:val="([^"]+)"', body))
    refd_r = set(re.findall(r'<w:rStyle w:val="([^"]+)"', body))
    assert pandoc_styles & (refd_p | refd_r), (
        "expected at least one pandoc-defined style to appear in the body"
    )
    assert pandoc_styles & defined, (
        "expected at least one pandoc-defined style to be defined in styles.xml"
    )
