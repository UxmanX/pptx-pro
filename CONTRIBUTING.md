# Contributing to `pptx-pro`

Thank you for helping improve `pptx-pro`! Whether you are fixing a geometry edge case, adding a chart type, improving cross-platform rendering, or refining agent integrations, contributions are welcome.

## Development Setup

1. Clone the repository and create a virtual environment (Python 3.10+):
   ```bash
   git clone https://github.com/UxmanX/pptx-pro.git
   cd pptx-pro
   python -m venv .venv
   # Linux / macOS:
   source .venv/bin/activate
   # Windows PowerShell:
   .venv\Scripts\Activate.ps1
   ```
2. Install editable with dev and MCP extras:
   ```bash
   python -m pip install --upgrade pip
   python -m pip install -e ".[dev,mcp]"
   ```

## Running Checks Locally

Run the full lint, test, and packaging checks before opening a pull request:

```bash
ruff check src tests
python -m pytest -v
python -m build
python -m twine check dist/*
```

## Architecture & Coding Guidelines

- **Design First, Compile Once:** Keep visual specification (`dsl.py`), deterministic geometry validation (`geometry.py`), parametric patching (`patcher.py`), and `python-pptx` compilation (`compiler.py`) cleanly decoupled.
- **Agent-First Outputs:** Every CLI subcommand must support `--json` with deterministic, machine-parseable output. Every MCP tool in `mcp_server.py` must return structured JSON and keep `stdout` strictly clean for JSON-RPC 2.0 framing.
- **Cross-Platform Safety:** Never rely on OS-specific paths or require Microsoft PowerPoint to run unit tests. Guard optional dependencies (`mcp`, `fitz`, `google-genai`, `win32com`) gracefully.
- **Windows Silent Execution:** Any child process spawned on Windows should suppress console flashes (`CREATE_NO_WINDOW`).
- **Neutral Examples & Privacy:** All examples, tests, themes, and documentation must use generic, fictional data and neutral default palettes—never commit proprietary templates, credentials, API keys, or customer data.

## Pull Request Checklist

- [ ] New behavior is covered by `pytest` unit tests under `tests/`.
- [ ] `ruff check src tests` passes with zero warnings.
- [ ] CLI flags, Python API signatures, and MCP tool docs (`README.md`, `SKILL.md`, `skills/pptx-pro/SKILL.md`, `AGENTS.md`, `llms.txt`, `docs/mcp-setup.md`) stay in sync.
- [ ] `CHANGELOG.md` updated for user-facing changes.
