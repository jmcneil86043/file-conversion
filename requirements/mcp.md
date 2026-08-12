# MCP server — Requirements

Adds an MCP server interface to `file-conversion`, parallel to the existing CLI. Same library underneath, exposed as MCP tools so Claude Desktop can call conversions directly. Read alongside `requirements.md`.

## Why

Claude Desktop's bash sandbox can't import this project's venv (the host venv path doesn't resolve inside the sandbox), and it sometimes can't run pandoc either. An MCP server runs on the host and gives Claude Desktop a clean call surface.

## Architecture

New module `src/file_conversion/mcp_server.py`. Imports `file_conversion.core` and `file_conversion.gxp` and re-exposes the four conversions as MCP tools. No additional state.

Transport: **stdio** (standard for Claude Desktop launching local tools as subprocesses).

SDK: Anthropic's official `mcp` Python SDK with the `FastMCP` decorator API.

## Tools

Each tool wraps the corresponding library function. Inputs are absolute file paths; tools return JSON with the resulting path(s).

- `csv_to_xlsx(csv_path: str, xlsx_path: str, sheet_name: str = "Sheet1") -> str`
- `xlsx_to_csvs(xlsx_path: str, output_dir: str) -> str` — returns JSON array of written paths
- `md_to_docx(md_path: str, docx_path: str, landscape: bool = False) -> str`
- `md_to_docx_gxp(md_path: str, docx_path: str, title: str | None = None, version: str | None = None, landscape: bool = False) -> str`

## Failure modes

- Missing input file → raise a clear error (the MCP framework surfaces it to the client).
- Missing pandoc → raise `PandocMissing` from the library; the tool re-raises with the remediation message included.
- Output directory missing → create it (mkdir parents=True).
