# AGENTS.md — Machine-Readable Guide to `pptx-pro`

This file provides a concise technical map of `pptx-pro` v0.3.0 for AI coding agents, autonomous workflows, and contributors.

## Purpose

`pptx-pro` is an MIT-licensed Python 3.10+ package for sandboxed, deterministic, AI-safe PowerPoint (`.pptx` / `.potx`) quality assurance, editing, corporate template hydration, and composition. It combines:
1. An **Allowed-Root Path-Traversal Sandbox** (`security.py`) enforced across every MCP tool parameter and nested DSL/edit/hydration path (`PPTX_PRO_ALLOWED_ROOTS` / `--allowed-root`).
2. A **Universal `.pptx`/`.potx` Linter, OOXML Integrity Validator, Deep Inspector & Direct Auto-Fixer** (`linter.py`) that works on *any* archive regardless of authoring tool.
3. A **Surgical Existing-Deck Editor** (`editor.py` — 10 atomic edit operations) and **Native `.potx` Corporate Master Template Hydrator** (`hydrator.py`).
4. **Zero-Coordinate Semantic Blueprints** (`layouts.py`), **5 WCAG-AA Curated Themes** (`themes.py`), and a **Markdown-to-PPTX Compiler** (`markdown_parser.py`).
5. A **Pydantic v2 JSON Slide DSL** (`dsl.py`), **Stage A Deterministic Geometry Auditor** (`geometry.py`), **Closed-Loop Parametric Auto-Patcher** (`patcher.py`), and **Native Editable OOXML Chart + 300-DPI Matplotlib Compiler** (`compiler.py`).
6. A **36-Byte ISO/IEC 14496-12 MP4-Stub Template Optimizer** (`template_optimizer.py`), **Cross-Platform Renderer** (`renderer.py`), **Stage B Batched VLM Visual Auditor** (`auditor.py`), **18-Command `--json` CLI** (`cli.py`), and **15-Tool Sandboxed MCP Server** (`mcp_server.py`).

## Package Layout

```text
pptx-pro/
├── src/pptx_pro/
│   ├── __init__.py            # Public exports & __version__ ("0.3.0")
│   ├── security.py            # Allowed-root path-traversal guard (resolve_safe_path, validate_dsl_paths, PPTX_PRO_ALLOWED_ROOTS)
│   ├── editor.py              # Surgical atomic existing-deck editor (10 ops: text, shapes, tables, live charts, slides)
│   ├── hydrator.py            # Transparent .potx loader, run-span tag replacer & corporate master template hydrator
│   ├── linter.py              # Universal .pptx/.potx linter, OOXML validator, inspector (w/ placeholders & tags) & direct auto-fixer
│   ├── themes.py              # 5 WCAG-AA curated themes (incl. midnight_dark) & contrast utilities
│   ├── layouts.py             # 8 zero-coordinate 16:9 golden-ratio semantic layout blueprints
│   ├── markdown_parser.py     # Markdown-to-PPTX parser & compiler (parse_markdown_to_dsl, compile_markdown_deck)
│   ├── dsl.py                 # Pydantic v2 PresentationDSL schema + export_json_schema()
│   ├── geometry.py            # Stage A deterministic AABB / IoU / margin / Pillow text-overflow / whitespace / balance auditor
│   ├── patcher.py             # Surgical ParametricPatch operators + closed-loop auto_resolve_violations()
│   ├── compiler.py            # python-pptx compiler: native editable OOXML charts, 300-DPI Matplotlib, rich text, notes, footers
│   ├── renderer.py            # Cross-platform slide-to-PNG renderer (LibreOffice + PyMuPDF, optional Windows PowerPoint COM)
│   ├── auditor.py             # Stage B 5-slide batched Gemini VLM auditor + offline heuristic fallback
│   ├── template_optimizer.py  # Media inventory scanner + 36-byte ISO MP4 stubbing & unreferenced asset purger
│   ├── improver.py            # Existing-deck restyler/standardizer
│   ├── cli.py                 # `pptx-pro` CLI (18 subcommands, all supporting `--json`)
│   └── mcp_server.py          # `pptx-pro-mcp` 15-tool sandboxed FastMCP/MCPServer + pure-Python JSON-RPC 2.0 stdio fallback
├── examples/
│   ├── showcase_deck.md       # 6-slide Markdown showcase covering 6 blueprints, native charts, rich text & notes
│   └── sample_deck.json       # 3-slide Q4 Engineering & Product Review PresentationDSL spec
├── docs/
│   ├── mcp-setup.md           # Client setup snippets (Claude Code, Desktop, Cursor, VS Code, Windsurf, Antigravity, Hermes)
│   └── assets/
│       ├── showcase_grid.png         # 2x3 visual showcase rendered from examples/showcase_deck.md
│       └── before_after_autofix.png  # Real before-vs-after Stage A auto-patch visual proof
├── SKILL.md                   # Root Agent Skill definition (`npx skills add UxmanX/pptx-pro`)
├── skills/pptx-pro/SKILL.md   # Bundled plugin Agent Skill definition (byte-identical to SKILL.md)
├── .claude-plugin/            # Claude Code plugin & marketplace manifests
├── server.json                # Official MCP Registry manifest (`io.github.UxmanX/pptx-pro`)
├── glama.json / smithery.yaml # MCP directory indexing manifests
└── tests/                     # pytest test suite
```

## Presentation JSON DSL & Blueprint Quick Spec

- **Canvas:** 16:9 widescreen (`13.333"` wide x `7.5"` high), safe bounds `left >= 0.5"`, `top >= 0.5"`, `right <= 12.833"`, `bottom <= 7.0"`.
- **5 Curated Themes:** `modern_cobalt` (default), `midnight_dark`, `emerald_exec`, `warm_editorial`, `minimal_mono`.
- **8 Semantic Blueprints:** `title_hero`, `section_divider`, `kpi_dashboard`, `chart_with_takeaways`, `two_column_comparison`, `data_table_slide`, `bento_grid`, `timeline_roadmap`.
- **Element types:** `kpi_card`, `kpi_row`, `chart` (`render_mode: "native" | "matplotlib"`, types `bar`, `horizontal_bar`, `line`, `pie`, `donut`, `stacked_bar`, `grouped_bar`), `table` (supports `chronic_column` / `chronic_values` highlighting), `textbox` (`rich_text: true`, `accent_bar_color`), `image`, `template_tags`, `two_column_split`.
- **Slide fields:** `notes` (speaker notes), `footer`, `show_slide_number`, `background_color`.
- **Full JSON Schema:** Run `pptx-pro schema --json` or call MCP tool `get_slide_dsl_schema`.

## CLI Contract (`pptx-pro`, 18 Subcommands)

Always prefer `--json` when invoking from an agent shell to receive deterministic structured JSON on `stdout`:

| Command | Purpose |
| --- | --- |
| `pptx-pro lint deck.pptx --json` | Lint any `.pptx`/`.potx` for OOXML integrity, dangling `.rels`, collisions, bounds, overflow, fonts & WCAG contrast (`--strict` fails on errors) |
| `pptx-pro inspect deck.potx --json` | Extract structured slides, layout placeholder maps, `{{tags}}`, shapes, tables, native charts, speaker notes, fonts & media |
| `pptx-pro edit deck.pptx -o out.pptx --ops edits.json --json` | Apply 10 atomic content & slide-structure edit operations to an existing `.pptx`/`.potx` |
| `pptx-pro hydrate corp.potx -o out.pptx --spec spec.json --json` | Hydrate a corporate `.potx`/`.pptx` master template with native placeholders, `{{tags}}`, tables, charts & notes |
| `pptx-pro fix broken.pptx -o fixed.pptx --json` | Directly repair out-of-bounds shapes and overflowing text frames on an existing `.pptx` |
| `pptx-pro from-markdown deck.md -o out.pptx [--theme ...] [--template ...] --json` | Compile Markdown directly into a collision-free 16:9 `.pptx` with native editable charts (`--save-dsl` optional) |
| `pptx-pro themes --json` | List all 5 curated WCAG-AA design themes |
| `pptx-pro blueprints [--name ...] --json` | List all 8 zero-coordinate 16:9 semantic layout blueprints |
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

## MCP Server Contract (`pptx-pro-mcp`, 15 Sandboxed Tools)

Run via `uvx --from "pptx-pro[mcp]" pptx-pro-mcp` or `python -m pptx_pro.mcp_server` (pass `--allowed-root <dir>` or set `PPTX_PRO_ALLOWED_ROOTS` to control allowed filesystem roots).

| MCP Tool | Behavior |
| --- | --- |
| `lint_pptx_file` | Lint any `.pptx`/`.potx` for OOXML integrity, collisions, bounds, Pillow overflow, fonts & WCAG contrast |
| `inspect_pptx_file` | Deep structured inspection of slides, layout placeholder maps, `{{tags}}`, shapes, tables, native charts, speaker notes, fonts & media |
| `fix_pptx_file` | Auto-repair out-of-bounds shapes and overflowing text frames directly on a `.pptx` |
| `edit_pptx_deck` | Atomic 10-op existing-deck editor (`replace_text`, `set_shape_text`, `set_notes`, `update_table_cell`, `update_chart_data`, `add_element`, `add_slide`, `duplicate_slide`, `delete_slide`, `reorder_slides`) |
| `hydrate_pptx_template` | Hydrate corporate `.potx`/`.pptx` master templates (native placeholder filling, split-run `{{tag}}` replacement & brand theme extraction) |
| `compile_markdown_deck` | Compile Markdown string or `.md` file directly into a collision-free `.pptx` (optional `template_path`) |
| `list_layout_blueprints` | List all 8 zero-coordinate semantic layout blueprints and content schemas |
| `list_themes` | List all 5 curated WCAG-AA presentation themes |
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
4. **Exact MCP Registry naming:** Keep `io.github.UxmanX/pptx-pro` casing intact in `server.json` and `README.md` (`<!-- mcp-name: io.github.UxmanX/pptx-pro -->`), and keep `SKILL.md` byte-identical to `skills/pptx-pro/SKILL.md`.
