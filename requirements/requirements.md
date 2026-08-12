# file-conversion — Requirements

A Python library + CLI + MCP server for everyday file-format conversions. Designed primarily for Claude Desktop to invoke during longer workflows, but the CLI is also a first-class user surface for ad-hoc and scripted use.

## Working model

Claude Desktop or the user calls a conversion. Each conversion reads one file (or one directory for the multi-sheet output case) and writes one file (or directory). No state, no logs persisted across calls beyond stdout messages. Functions are pure on inputs and outputs.

## Python setup

Project-local `.venv`. Pandoc is a system dependency:

- macOS: `brew install pandoc`
- Debian/Ubuntu: `apt-get install pandoc`

## Project layout

```
file-conversion/
├── README.md
├── CLAUDE.md
├── CONTRIBUTING.md
├── LICENSE
├── requirements/
│   ├── requirements.md
│   └── mcp.md
├── pyproject.toml
├── .github/
│   └── workflows/
│       └── test.yml
├── src/
│   └── file_conversion/
│       ├── __init__.py
│       ├── core.py            # csv_to_xlsx, xlsx_to_csvs, md_to_docx
│       ├── gxp.py             # md_to_docx_gxp + helpers
│       ├── cli.py
│       └── mcp_server.py
├── tests/
│   ├── test_core.py
│   └── test_gxp.py
├── .venv/                     # GITIGNORED
└── .gitignore
```

## Conversions

### `csv_to_xlsx(csv_path, xlsx_path, sheet_name="Sheet1")`

One CSV → one-sheet `.xlsx`. Header row is bolded. Column widths auto-sized from content (simple heuristic, no rendering).

### `xlsx_to_csvs(xlsx_path, output_dir)`

One `.xlsx` → one CSV per sheet, written into `output_dir`. Output filenames are derived from sheet names, sanitised (`/`, `\`, `:`, `*`, `?`, `"`, `<`, `>`, `|`, control chars → `_`) and suffixed with `.csv`. If the output directory already contains a target filename, overwrite — the call is idempotent. Returns the list of written paths.

### `md_to_docx(md_path, docx_path, landscape=False)`

Plain Markdown → Word. Implementation: `subprocess.run(['pandoc', md_path, '-o', docx_path])`. Pandoc handles headings, paragraphs, lists, tables, code blocks, blockquotes, inline emphasis, and links. If pandoc is missing, raise `PandocMissing` with a clear remediation message.

With `landscape=True`, the converted file is reopened and every section set to Letter landscape (11" × 8.5"). With `landscape=False` pandoc's page setup is left untouched.

### `md_to_docx_gxp(md_path, docx_path, title=None, version=None, landscape=False)`

GxP-formatted Markdown → Word. Same pandoc conversion of the body, plus:

1. **Version table** prepended to the body, with columns `Version`, `Date`, `Author`, `Description`. Rows populated from frontmatter `versions:` (a list of dicts with those keys) or one empty placeholder row if absent.
2. **Definitions table** after the version table, with columns `Term`, `Definition`. Rows populated from frontmatter `definitions:` (a list of `{term, definition}` dicts) or one empty placeholder row.
3. **Footer** on every page: `<title> — v<version>` left-aligned, page number right-aligned. `title` and `version` come from frontmatter (`title:`, `version:`) and can be overridden via function arguments / CLI flags.

`landscape` behaves as it does for `md_to_docx`, and is applied before the footer so the footer's right tab stop matches the wider page.

#### Frontmatter schema

```yaml
---
title: Document Title
version: "1.0"
versions:
  - version: "1.0"
    date: 2026-05-11
    author: John McNeil
    description: Initial release
definitions:
  - term: GxP
    definition: Good practice quality guidelines and regulations.
  - term: SOP
    definition: Standard Operating Procedure.
---
```

All four keys are optional. Missing keys leave their corresponding table empty (one placeholder row) and missing footer fields as blanks.

## CLI

```
file-conversion COMMAND [ARGS]...

Commands:
  csv-to-xlsx     CSV_PATH XLSX_PATH [--sheet-name NAME]
  xlsx-to-csvs    XLSX_PATH OUTPUT_DIR
  md-to-docx      MD_PATH DOCX_PATH [--landscape]
  md-to-docx-gxp  MD_PATH DOCX_PATH [--title TEXT] [--version TEXT] [--landscape]
```

Each subcommand prints the resulting absolute path (or paths) to stdout on success, and exits non-zero with a JSON error object on stderr on failure.

## MCP

See `mcp.md` for the parallel MCP server interface.
