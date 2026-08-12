"""Tests for the MCP server module.

The MCP server wraps the same library as the CLI, so its conversion logic is
already covered by test_core.py and test_gxp.py. What is *not* covered there is
that `file_conversion.mcp_server` imports at all — it is the only module that
depends on the `mcp` package, and a breaking change in that package's layout
(as happened when `mcp.server.fastmcp` was removed in mcp 2.0) leaves every
other test passing while Claude Desktop fails to start the server.
"""

from __future__ import annotations

import importlib


def test_mcp_server_imports():
    """The module imports cleanly against the installed mcp package."""
    module = importlib.import_module("file_conversion.mcp_server")
    assert module.mcp is not None


def test_mcp_server_registers_expected_tools():
    """All four conversion tools are registered on the server."""
    import asyncio

    module = importlib.import_module("file_conversion.mcp_server")
    tools = asyncio.run(module.mcp.list_tools())
    names = {t.name for t in tools}

    assert names == {
        "csv_to_xlsx_tool",
        "xlsx_to_csvs_tool",
        "md_to_docx_tool",
        "md_to_docx_gxp_tool",
    }
