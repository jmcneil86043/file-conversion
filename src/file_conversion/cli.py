"""file-conversion CLI — Click wrapper over the core library."""

from __future__ import annotations

import json
import sys

import click

from .core import PandocMissing, csv_to_xlsx, md_to_docx, xlsx_to_csvs
from .gxp import md_to_docx_gxp


def _fail(message: str, code: int = 1) -> None:
    click.echo(json.dumps({"error": message}), err=True)
    sys.exit(code)


@click.group()
def cli() -> None:
    """Convert between CSV, Excel, Markdown, and Word formats."""


@cli.command("csv-to-xlsx")
@click.argument("csv_path", type=click.Path(exists=True, dir_okay=False))
@click.argument("xlsx_path", type=click.Path(dir_okay=False))
@click.option("--sheet-name", default="Sheet1", show_default=True, help="Sheet name in the output workbook.")
def csv_to_xlsx_cmd(csv_path: str, xlsx_path: str, sheet_name: str) -> None:
    """Convert a CSV to a one-sheet XLSX."""
    out = csv_to_xlsx(csv_path, xlsx_path, sheet_name=sheet_name)
    click.echo(str(out))


@cli.command("xlsx-to-csvs")
@click.argument("xlsx_path", type=click.Path(exists=True, dir_okay=False))
@click.argument("output_dir", type=click.Path(file_okay=False))
def xlsx_to_csvs_cmd(xlsx_path: str, output_dir: str) -> None:
    """Write one CSV per sheet of an XLSX into OUTPUT_DIR."""
    paths = xlsx_to_csvs(xlsx_path, output_dir)
    click.echo(json.dumps([str(p) for p in paths], indent=2))


@cli.command("md-to-docx")
@click.argument("md_path", type=click.Path(exists=True, dir_okay=False))
@click.argument("docx_path", type=click.Path(dir_okay=False))
@click.option("--landscape", is_flag=True, default=False, help="Use landscape page orientation (Letter 11x8.5).")
def md_to_docx_cmd(md_path: str, docx_path: str, landscape: bool) -> None:
    """Convert Markdown to Word via pandoc."""
    try:
        out = md_to_docx(md_path, docx_path, landscape=landscape)
    except PandocMissing as exc:
        _fail(str(exc))
        return
    click.echo(str(out))


@cli.command("md-to-docx-gxp")
@click.argument("md_path", type=click.Path(exists=True, dir_okay=False))
@click.argument("docx_path", type=click.Path(dir_okay=False))
@click.option("--title", default=None, help="Override frontmatter title.")
@click.option("--version", default=None, help="Override frontmatter version.")
@click.option("--landscape", is_flag=True, default=False, help="Use landscape page orientation (Letter 11x8.5).")
def md_to_docx_gxp_cmd(
    md_path: str,
    docx_path: str,
    title: str | None,
    version: str | None,
    landscape: bool,
) -> None:
    """Convert Markdown to Word using the GxP template."""
    try:
        out = md_to_docx_gxp(md_path, docx_path, title=title, version=version, landscape=landscape)
    except PandocMissing as exc:
        _fail(str(exc))
        return
    click.echo(str(out))


if __name__ == "__main__":
    cli()
