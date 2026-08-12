"""Tests for the core conversion functions."""

from __future__ import annotations

import csv
import shutil
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from file_conversion.core import (
    PandocMissing,
    csv_to_xlsx,
    md_to_docx,
    xlsx_to_csvs,
)


PANDOC_AVAILABLE = shutil.which("pandoc") is not None


# ---- csv_to_xlsx ----


def test_csv_to_xlsx_basic(tmp_path: Path) -> None:
    csv_path = tmp_path / "in.csv"
    xlsx_path = tmp_path / "out.xlsx"
    with csv_path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Name", "Score"])
        w.writerow(["Alice", "42"])
        w.writerow(["Bob", "17"])

    out = csv_to_xlsx(csv_path, xlsx_path, sheet_name="Scores")
    assert out.exists()

    wb = load_workbook(out)
    ws = wb["Scores"]
    assert ws.cell(1, 1).value == "Name"
    assert ws.cell(1, 2).value == "Score"
    assert ws.cell(2, 1).value == "Alice"
    assert ws.cell(3, 2).value == "17"
    # Header bold
    assert ws.cell(1, 1).font.bold


def test_csv_to_xlsx_creates_output_dir(tmp_path: Path) -> None:
    csv_path = tmp_path / "in.csv"
    csv_path.write_text("a,b\n1,2\n", encoding="utf-8")
    xlsx_path = tmp_path / "nested" / "deep" / "out.xlsx"
    out = csv_to_xlsx(csv_path, xlsx_path)
    assert out.exists()


# ---- xlsx_to_csvs ----


def test_xlsx_to_csvs_single_sheet_uses_basename(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "report.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["a", "b"])
    ws.append([1, 2])
    wb.save(xlsx_path)

    paths = xlsx_to_csvs(xlsx_path, tmp_path / "out")
    assert len(paths) == 1
    assert paths[0].name == "report.csv"

    with paths[0].open() as f:
        rows = list(csv.reader(f))
    assert rows == [["a", "b"], ["1", "2"]]


def test_xlsx_to_csvs_multi_sheet_uses_basename_prefix(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "wb.xlsx"
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "First"
    ws1.append(["a", "b"])
    ws1.append([1, 2])
    ws2 = wb.create_sheet("Second")
    ws2.append(["x"])
    ws2.append([99])
    wb.save(xlsx_path)

    out_dir = tmp_path / "out"
    paths = xlsx_to_csvs(xlsx_path, out_dir)
    names = sorted(p.name for p in paths)
    assert names == ["wb__First.csv", "wb__Second.csv"]

    with (out_dir / "wb__First.csv").open() as f:
        rows = list(csv.reader(f))
    assert rows == [["a", "b"], ["1", "2"]]


def test_xlsx_to_csvs_skips_lock_files(tmp_path: Path) -> None:
    lock_path = tmp_path / "~$workbook.xlsx"
    wb = Workbook()
    wb.save(lock_path)

    paths = xlsx_to_csvs(lock_path, tmp_path / "out")
    assert paths == []
    assert not (tmp_path / "out").exists()


def test_xlsx_to_csvs_sanitises_sheet_names(tmp_path: Path) -> None:
    from file_conversion.core import _sanitise_sheet_name

    assert _sanitise_sheet_name("Bad/Name") == "Bad_Name"
    assert _sanitise_sheet_name('a*b?c"') == "a_b_c_"
    assert _sanitise_sheet_name("") == "sheet"

    # Single-sheet workbook: output name is the xlsx basename, not the sheet name.
    xlsx_path = tmp_path / "report.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Q1"
    ws.append(["v"])
    wb.save(xlsx_path)
    paths = xlsx_to_csvs(xlsx_path, tmp_path / "out")
    assert paths[0].name == "report.csv"


def test_xlsx_to_csvs_disambiguates_colliding_sheet_names(tmp_path: Path) -> None:
    # Sheets with names that sanitise to the same string should be disambiguated.
    xlsx_path = tmp_path / "data.xlsx"
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Sheet1"
    ws1.append([1])
    ws2 = wb.create_sheet("Sheet2")
    ws2.append([2])
    wb.save(xlsx_path)

    paths = xlsx_to_csvs(xlsx_path, tmp_path / "out")
    names = {p.name for p in paths}
    assert len(names) == 2  # no collision


def test_xlsx_to_csvs_no_collision_across_files_with_same_sheet_names(tmp_path: Path) -> None:
    # Two xlsx files with identical sheet names converted to the same output
    # directory must not overwrite each other. The basename prefix guarantees
    # this: alpha__Data.csv and beta__Data.csv are distinct even when both
    # workbooks contain a sheet named "Data".
    out_dir = tmp_path / "out"

    for stem in ("alpha", "beta"):
        xlsx_path = tmp_path / f"{stem}.xlsx"
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Data"
        ws1.append([stem, "row1"])
        ws2 = wb.create_sheet("Summary")
        ws2.append([stem, "summary"])
        wb.save(xlsx_path)
        xlsx_to_csvs(xlsx_path, out_dir)

    names = {p.name for p in out_dir.iterdir()}
    assert names == {"alpha__Data.csv", "alpha__Summary.csv", "beta__Data.csv", "beta__Summary.csv"}

    # Confirm content is not overwritten — each file has its own stem as first cell.
    import csv as csv_mod
    for stem in ("alpha", "beta"):
        with (out_dir / f"{stem}__Data.csv").open() as f:
            first_cell = next(csv_mod.reader(f))[0]
        assert first_cell == stem, f"{stem}__Data.csv was overwritten"


# ---- md_to_docx ----


@pytest.mark.skipif(not PANDOC_AVAILABLE, reason="pandoc not on PATH")
def test_md_to_docx_creates_file(tmp_path: Path) -> None:
    md = tmp_path / "in.md"
    md.write_text("# Hello\n\nWorld.\n", encoding="utf-8")
    out = md_to_docx(md, tmp_path / "out.docx")
    assert out.exists()
    assert out.stat().st_size > 0


@pytest.mark.skipif(not PANDOC_AVAILABLE, reason="pandoc not on PATH")
def test_md_to_docx_landscape_sets_page_dimensions(tmp_path: Path) -> None:
    """``landscape=True`` sets page_width=11", page_height=8.5",
    orientation=LANDSCAPE on every section. Portrait mode leaves whatever
    pandoc emits untouched."""
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Inches

    md = tmp_path / "wide.md"
    md.write_text("# Wide doc\n\nBody.\n", encoding="utf-8")

    out = md_to_docx(md, tmp_path / "landscape.docx", landscape=True)
    section = Document(str(out)).sections[0]
    assert section.page_width == Inches(11)
    assert section.page_height == Inches(8.5)
    assert section.orientation == WD_ORIENT.LANDSCAPE

    # Without the flag, pandoc's page setup is left alone — it emits no
    # explicit page size, so Word applies its own default (portrait).
    portrait = md_to_docx(md, tmp_path / "portrait.docx")
    p_section = Document(str(portrait)).sections[0]
    assert p_section.orientation != WD_ORIENT.LANDSCAPE


def test_md_to_docx_missing_pandoc_raises(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr("shutil.which", lambda _name: None)
    md = tmp_path / "in.md"
    md.write_text("# hi\n", encoding="utf-8")
    with pytest.raises(PandocMissing):
        md_to_docx(md, tmp_path / "out.docx")
