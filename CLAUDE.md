# file-conversion — operating notes

Read this when working inside this project. See `requirements/requirements.md` for the CLI spec and `requirements/mcp.md` for the MCP server spec.

## Two interfaces, one library

- **Library** (`file_conversion.core` and `file_conversion.gxp`) — pure functions that take and return file paths. No I/O side effects other than reading inputs and writing outputs. Easy to test in isolation.
- **CLI** (`.venv/bin/file-conversion`) — Click wrapper around the library, for the user and for shell scripts.
- **MCP server** (`python -m file_conversion.mcp_server`) — same library exposed to Claude Desktop. Required because the bash sandbox can't import this project's venv.

All three wrap the same functions. Bug fixes apply once.

## System dependency: pandoc

Markdown → Word conversion shells out to `pandoc` (`subprocess.run(['pandoc', ...])`). Pandoc must be installed on the host (`brew install pandoc`). The code raises a clear error if pandoc is missing rather than installing it silently.

## GxP template

`md_to_docx_gxp` does three things beyond the plain converter:

1. Inserts a **version table** at the top of the document, populated from YAML frontmatter (`versions:` list) or empty if absent.
2. Inserts a **definitions table** after the version table, populated from frontmatter (`definitions:` list) or empty if absent.
3. Sets a **footer** on every page showing `<title> — v<version>`, sourced from frontmatter (`title:`, `version:`) and overridable via CLI flags.

The frontmatter schema lives in `requirements/requirements.md`. Keep the parser and the spec in sync — if the schema changes, update both.

## Testing before suggesting a Claude Desktop restart

When MCP code changes, smoke-test via the CLI first since both wrap the same library. The CLI requires no restart; the MCP server does.

```bash
.venv/bin/pytest                                 # unit tests
.venv/bin/file-conversion csv-to-xlsx a.csv b.xlsx   # CLI smoke
```

Only suggest a Claude Desktop restart after the CLI confirms the change works.
