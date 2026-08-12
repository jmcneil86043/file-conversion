"""MCP server exposing file-conversion tools for Claude Desktop (stdio transport)."""

from __future__ import annotations

import json
import sys

from mcp.server.mcpserver import MCPServer

from .core import PandocMissing, csv_to_xlsx, md_to_docx, xlsx_to_csvs
from .gxp import md_to_docx_gxp


mcp = MCPServer("file-conversion")


@mcp.tool()
def csv_to_xlsx_tool(csv_path: str, xlsx_path: str, sheet_name: str = "Sheet1") -> str:
    """Convert a single CSV file to a one-sheet XLSX. Returns the absolute output path."""
    out = csv_to_xlsx(csv_path, xlsx_path, sheet_name=sheet_name)
    return str(out)


@mcp.tool()
def xlsx_to_csvs_tool(xlsx_path: str, output_dir: str) -> str:
    """Write one CSV per sheet of an XLSX into output_dir. Returns a JSON array of absolute paths."""
    paths = xlsx_to_csvs(xlsx_path, output_dir)
    return json.dumps([str(p) for p in paths])


@mcp.tool()
def md_to_docx_tool(md_path: str, docx_path: str, landscape: bool = False) -> str:
    """Convert Markdown to Word via pandoc. Returns the absolute output path. Requires pandoc on PATH.

    Set landscape=True for Letter landscape orientation (useful for wide tables).
    """
    try:
        out = md_to_docx(md_path, docx_path, landscape=landscape)
    except PandocMissing as exc:
        raise RuntimeError(str(exc)) from exc
    return str(out)


@mcp.tool()
def md_to_docx_gxp_tool(
    md_path: str,
    docx_path: str,
    title: str | None = None,
    version: str | None = None,
    landscape: bool = False,
) -> str:
    """Convert Markdown to Word using the GxP template (version table, definitions table, footer).

    Title and version come from the markdown's YAML frontmatter unless overridden here.
    Set landscape=True for Letter landscape orientation (useful for wide tables).
    """
    try:
        out = md_to_docx_gxp(md_path, docx_path, title=title, version=version, landscape=landscape)
    except PandocMissing as exc:
        raise RuntimeError(str(exc)) from exc
    return str(out)


if __name__ == "__main__":
    print("file-conversion MCP server ready", file=sys.stderr, flush=True)
    mcp.run(transport="stdio")
