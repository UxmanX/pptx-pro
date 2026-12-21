# AGENTS.md — Machine-Readable Guide to `pptx-pro`

This file provides a concise technical map of `pptx-pro` for AI coding agents, autonomous workflows, and contributors.

## Purpose

`pptx-pro` is an MIT-licensed Python 3.10+ package for deterministic, AI-safe PowerPoint (`.pptx`) generation and template engineering. It separates slide layout design (Pydantic v2 JSON DSL) from deterministic geometry verification (AABB collision/IoU, margin enforcement, Pillow glyph-metrics text wrapping), closed-loop parametric patching, 300-DPI Matplotlib compilation, cross-platform rendering, and ISO/IEC 14496-12 MP4-stub template optimization.

## Package Layout

```text
pptx-pro/
├── src/pptx_pro/
│   ├── __init__.py            # Public exports & __version__
│   ├── dsl.py                 # Pydantic v2 PresentationDSL schema + export_json_schema()
│   ├── geometry.py            # Stage A deterministic AABB / IoU / margin / Pillow text-overflow / whitespace / balance auditor
│   ├── patcher.py             # Surgical ParametricPatch operators + closed-loop auto_resolve_violations()
│   ├── compiler.py            # python-pptx + 300-DPI Matplotlib chart compiler
│   ├── renderer.py            # Cross-platform slide-to-PNG renderer (LibreOffice + PyMuPDF, optional Windows PowerPoint COM)
│   ├── auditor.py             # Stage B 5-slide batched Gemini VLM auditor + offline heuristic fallback
│   ├── template_optimizer.py  # Media inventory scanner + 36-byte ISO MP4 stubbing & unreferenced asset purger
│   ├── improver.py            # Existing-deck restyler/standardizer
│   ├── cli.py                 # `pptx-pro` CLI with `--json` output across all subcommands
│   └── mcp_server.py          # `pptx-pro-mcp` FastMCP server + pure-Python JSON-RPC 2.0 stdio fallback
├── examples/sample_deck.json  # Neutral Q4 Engineering & Product Review presentation spec
├── docs/mcp-setup.md          # Client setup snippets (Claude Code, Desktop, Cursor, VS Code, Windsurf, Antigravity, Hermes)
├── SKILL.md                   # Root Agent Skill definition (`npx skills add UxmanX/pptx-pro`)
├── skills/pptx-pro/SKILL.md   # Bundled plugin Agent Skill definition
├── .claude-plugin/            # Claude Code plugin & marketplace manifests
├── server.json                # Official MCP Registry manifest (`io.github.uxmanx/pptx-pro`)
├── glama.json / smithery.yaml # MCP directory indexing manifests
└── tests/                     # pytest test suite
```

## Presentation JSON DSL Quick Spec

- **Canvas:** 16:9 widescreen (`13.333"` wide x `7.5"` high), safe bounds `left >= 0.5"`, `top >= 0.5"`, `right <= 12.833"`, `bottom <= 7.0"`.
- **Top-level keys:** `meta` (`PresentationMeta`, including `ThemeConfig` defaulting to neutral `#2563EB` / `#0F172A`) and `slides` (`list[SlideDSL]`).
- **Element types:** `kpi_card`, `kpi_row`, `chart` (`bar`, `horizontal_bar`, `line`, `pie`, `donut`, `stacked_bar`, `grouped_bar`), `table` (supports `chronic_column` / `chronic_values` highlighting), `textbox`, `image`, `template_tags`, `two_column_split`.
- **Full JSON Schema:** Run `pptx-pro schema --json` or call MCP tool `get_slide_dsl_schema`.

## CLI Contract (`pptx-pro`)

Always prefer `--json` when invoking from an agent shell to receive deterministic structured JSON on `stdout`:

| Command | Purpose |
| --- | --- |
| `pptx-pro schema --json` | Emit full Pydantic v2 JSON Schema for `PresentationDSL` |
| `pptx-pro sample -o deck.json --json` | Write sample DSL JSON |
| `pptx-pro audit deck.json --json` | Run Stage A geometric audit (collisions, margins, text overflow, whitespace, balance) |
| `pptx-pro patch deck.json -o fixed.json --json` | Run closed-loop parametric auto-fixer and save repaired DSL |
| `pptx-pro compile deck.json -o out.pptx --json` | Compile DSL JSON to `.pptx` |
| `pptx-pro render out.pptx -o ./pngs --json` | Render `.pptx` slides to PNG images and/or PDF (`--pdf`, `--backend`, `--dpi`) |
| `pptx-pro visual-audit deck.json --images-dir ./pngs --json` | Run Stage B 5-slide batched Gemini VLM or offline heuristic visual audit |
| `pptx-pro inventory template.pptx --json` | Audit `ppt/media/*` assets, sizes, videos, and `.rels` references (alias: `inventory-template`) |
| `pptx-pro optimize template.pptx -o slim.pptx --json` | Strip bloated embedded videos with 36-byte ISO MP4 stubs & purge unreferenced media (alias: `optimize-template`) |
| `pptx-pro improve legacy.pptx -o modern.pptx --theme modern_slate --json` | Restyle an existing `.pptx` deck (`modern_slate`, `emerald_exec`, `classic_navy`) |

## MCP Server Contract (`pptx-pro-mcp`)

Run via `uvx --from "pptx-pro[mcp]" pptx-pro-mcp` or `python -m pptx_pro.mcp_server`.

| MCP Tool | Behavior |
| --- | --- |
| `get_slide_dsl_schema` | Return `PresentationDSL` JSON Schema |
| `audit_deck_geometry` | Validate DSL JSON/file with Stage A deterministic auditor |
| `auto_fix_deck_layout` | Iteratively patch collisions, margin breaches, and text overflows |
| `compile_presentation` | Compile DSL JSON/file into `.pptx` |
| `optimize_pptx_template` | Shrink `.pptx` templates via ISO MP4 video stubbing & orphan purging |
| `inventory_pptx_media` | Return media breakdown and reference map for a `.pptx` |
| `render_slides_to_png` | Export `.pptx` slides to PNG images |

## Development & Verification Commands

```bash
python -m pip install -e ".[dev,mcp]"
ruff check src tests
python -m pytest -v
python -m build
python -m twine check dist/*
```

## Critical Invariants

1. **Zero `stdout` pollution in MCP mode:** `mcp_server.py` communicates over `stdio` JSON-RPC 2.0; never print debug output to `stdout`.
2. **Optional dependencies degrade cleanly:** `mcp` falls back to stdlib JSON-RPC 2.0; Pillow font lookup falls back to deterministic character metrics if no TTF is available; Stage B VLM falls back to deterministic heuristic rubric scoring when `GEMINI_API_KEY` / `GOOGLE_API_KEY` is absent.
3. **Neutral open-source defaults:** Keep all code, tests, examples, and documentation free of proprietary names, personal paths, or hardcoded secrets.
