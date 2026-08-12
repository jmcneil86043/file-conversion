# Contributing

Thanks for your interest in file-conversion.

## Model

This repo takes contributions via fork and pull request:

1. Fork the repo and create a branch off `main`.
2. Make your change, with tests where it makes sense.
3. Open a pull request against `main`. CI (GitHub Actions) runs the test
   suite automatically.
4. The repo owner reviews and merges. There are no other write collaborators.

## Development setup

```bash
git clone https://github.com/<you>/file-conversion.git
cd file-conversion
python3 -m venv .venv
.venv/bin/pip install -e ".[dev]"
```

### System dependency: pandoc

The markdown → Word conversions shell out to [pandoc](https://pandoc.org/).
Install it before running the full test suite, or the pandoc-dependent tests
will skip:

```bash
# macOS
brew install pandoc

# Debian/Ubuntu
sudo apt-get install pandoc
```

## Running the tests

```bash
.venv/bin/pytest
```

A clean run is 17 passed, 0 skipped. If you see skips, pandoc isn't on
`PATH`.

## Architecture

See [`CLAUDE.md`](CLAUDE.md) for the library/CLI/MCP-server split and other
notes on how the codebase is organized.
