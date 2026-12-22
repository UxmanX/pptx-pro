# `pptx-pro`

<!-- mcp-name: io.github.UxmanX/pptx-pro -->

[![PyPI](https://img.shields.io/pypi/v/pptx-pro.svg)](https://pypi.org/project/pptx-pro/)
[![CI](https://github.com/UxmanX/pptx-pro/actions/workflows/ci.yml/badge.svg)](https://github.com/UxmanX/pptx-pro/actions/workflows/ci.yml)
[![Python 3.10–3.13](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![MCP Ready](https://img.shields.io/badge/MCP-15%20tools%20(sandboxed)-purple.svg)](docs/mcp-setup.md)
[![Glama MCP Server](https://glama.ai/mcp/servers/UxmanX/pptx-pro/badges/score.svg)](https://glama.ai/mcp/servers/UxmanX/pptx-pro)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skills-SKILL.md-orange.svg)](SKILL.md)

**Sandboxed `.pptx`/`.potx` quality linter, surgical existing-deck editor, corporate master template hydrator, zero-coordinate Markdown-to-PPTX composer, and deterministic layout auto-fixer for humans and AI coding agents.**

<p align="center">
  <img src="https://raw.githubusercontent.com/UxmanX/pptx-pro/main/docs/assets/pptx_pro_demo.gif" alt="pptx-pro animated auto-fix demo transforming a broken AI PowerPoint slide (Score 72/100) into a spotless 100/100 (A) slide with editable native charts in one command" width="100%" />
</p>

<p align="center">
  <img src="https://raw.githubusercontent.com/UxmanX/pptx-pro/main/docs/assets/before_after_autofix.png" alt="pptx-pro before vs after dark-studio comparison: real PowerPoint renders repaired from 72/100 to 100/100 (A)" width="100%" />
</p>

<details>
<summary><strong>View 6-slide zero-coordinate Markdown-to-PPTX showcase grid</strong></summary>
<p align="center">
  <img src="https://raw.githubusercontent.com/UxmanX/pptx-pro/main/docs/assets/showcase_grid.png" alt="pptx-pro 6-slide Markdown-to-PPTX showcase compiled with zero coordinates and native editable charts" width="100%" />
</p>
</details>

---

## Five Core Differentiators

1. **Universal `.pptx`/`.potx` Linter + OOXML Integrity Validator + Direct Auto-Fixer (Works on *Any* Deck)**
   Audit decks created by `python-pptx`, `PptxGenJS`, Google Slides, Gamma, Copilot, or PowerPoint in one command (`pptx-pro lint deck.pptx --json`). Catches corrupt ZIP parts, malformed XML, dangling `.rels` targets (that trigger PowerPoint's *"We found a problem with some content"* dialog), orphaned/oversized media, AABB shape collisions, out-of-bounds shapes, Pillow glyph-metrics text overflows, font sprawl, tiny text, and WCAG 2.1 contrast failures—then repairs bounds & overflows directly via `pptx-pro fix`.
2. **Surgical Existing-Deck Editor + Native `.potx` Corporate Master Template Hydrator**
   Modify *any* existing `.pptx` atomically (`pptx-pro edit` / MCP `edit_pptx_deck`) with formatting-preserving run-span `replace_text`, `set_shape_text`, `set_notes`, `update_table_cell`, live native `update_chart_data`, `add_element`, `add_slide`, OOXML-safe `duplicate_slide`, `delete_slide`, and `reorder_slides`. Hydrate real corporate `.potx`/`.pptx` templates (`pptx-pro hydrate` / MCP `hydrate_pptx_template`) with transparent in-memory `.potx` content-type normalization, native placeholder filling, `{{tag}}` replacement across split XML runs, and automatic `ppt/theme/theme1.xml` brand color/font extraction.
3. **Zero-Coordinate Semantic Blueprints + Markdown-to-PPTX + Native Editable Charts**
   Stop guessing inches. Compile structured Markdown (`pptx-pro from-markdown deck.md -o out.pptx [--template corp.potx]`) or 8 golden-ratio 16:9 blueprints (`title_hero`, `section_divider`, `kpi_dashboard`, `chart_with_takeaways`, `two_column_comparison`, `data_table_slide`, `bento_grid`, `timeline_roadmap`) across 5 WCAG-AA themes (including `midnight_dark`), producing real editable PowerPoint OOXML charts (`render_mode="native"`, with 300-DPI `"matplotlib"` fallback), rich inline markdown (`**bold**`, `*italic*`, `` `code` ``), and speaker notes.
4. **36-Byte ISO/IEC 14496-12 MP4-Stub Template Shrinker (500 MB → ~2 MB)**
   Replaces multi-hundred-MB embedded template videos with a valid 36-byte ISO MP4 stub (`ftyp` + `free`) and purges unreferenced `ppt/media/*` assets while keeping 100% of slide masters, themes, poster frames, and XML relationships intact—zero repair warnings.
5. **Sandboxed 15-Tool MCP Server (Glama TDQS Grade A) + Agent Skill (`SKILL.md`) + `--json` CLI**
   Ships an allowed-root path-traversal-hardened MCP server (`pptx-pro-mcp`, enforcing `PPTX_PRO_ALLOWED_ROOTS` / `--allowed-root` across every tool parameter and nested DSL/edit/hydration path, supporting `FastMCP`/`MCPServer` AND a zero-dependency pure-Python stdlib JSON-RPC 2.0 fallback), an open-standard `SKILL.md` (`npx skills add UxmanX/pptx-pro`), a Claude Code plugin marketplace manifest, and `--json` output across all 18 CLI subcommands.

---

## Why `pptx-pro`?

| Capability | `pptx-pro` | Raw `python-pptx` | `PptxGenJS` | Typical PowerPoint MCP Servers |
| --- | :---: | :---: | :---: | :---: |
| **Allowed-Root Path-Traversal Sandbox (Incl. Nested DSL & Symlinks)** | Yes | N/A | N/A | Rarely / unguarded |
| **Universal `.pptx`/`.potx` Linter + OOXML Dangling-`.rels` Validator + WCAG Contrast** | Yes | No | No | No |
| **Surgical Existing-Deck Editor (`edit_pptx_deck`: 10 Atomic Ops, Live Charts)** | Yes | Manual | New decks only | 30–160 bloated micro-tools |
| **Native `.potx` & Corporate Master Template Hydration (`hydrate_pptx_template`)** | Yes | Crashes on `.potx` | No | Partial |
| **Direct `.pptx` Auto-Fixer (`fix_pptx_file`) + Closed-Loop DSL Patcher** | Yes | No | No | No |
| **Zero-Coordinate Markdown-to-PPTX + 8 Semantic Blueprints + 5 Curated Themes** | Yes | No | No | Partial / templates only |
| **Native Editable OOXML Charts + 300-DPI Matplotlib Fallback + Rich Text + Notes** | Yes | Manual XML | Built-in JS charts | Basic shapes |
| **Stage A Deterministic AABB Collision (IoU) & Pillow Font-Metrics Text Fit** | Yes | No | No | No |
| **36-Byte ISO MP4-Stub Template Shrinker (500 MB → ~2 MB, Zero Repair Errors)** | Yes | No | No | No |
| **Cross-Platform PNG Rendering (LibreOffice + PyMuPDF / Windows COM)** | Yes | No | No | OS-specific |
| **15-Tool Sandboxed MCP Server (`FastMCP` + Zero-Dep JSON-RPC 2.0 Fallback)** | Yes | No | No | MCP only |
| **Agent-Native `--json` CLI (18 Subcommands) + `SKILL.md`** | Yes | Library only | Library only | No |

---

## Architecture Pipeline

```mermaid
flowchart LR
    MD["Markdown Deck (.md)\nor Semantic Blueprints"] --> DSL["Pydantic v2 PresentationDSL\n(5 WCAG Themes, Native Charts, Notes)"]
    DSL --> A["Stage A: Geometry Auditor\n(AABB IoU, Margins, Pillow Fit)"]
    A -->|Defects Found| P["Parametric Auto-Patcher\n(shift, resize, reposition, adjust_font)"]
    P --> A
    A -->|Zero Violations| C["PPTX Compiler\n(Native OOXML Charts + Rich Text)"]
    C --> OUT["Production .pptx Deck"]
    ANY["Any Existing .pptx\n(Slides, Gamma, Copilot, python-pptx)"] --> L["Universal Linter & OOXML Validator\n(lint / inspect / fix / optimize)"]
    OUT --> L
    OUT --> R["Cross-Platform Renderer\n(LibreOffice + PyMuPDF / Windows COM)"]
    R --> V["Stage B: 5-Slide Batched Visual Auditor\n(Gemini VLM or Offline Heuristic)"]
```

---

## One-Line Installs

### Python Package & CLI
```bash
pip install pptx-pro
```

Optional extras:
```bash
pip install "pptx-pro[mcp]"      # Official FastMCP runtime (stdlib JSON-RPC 2.0 fallback works even without it)
pip install "pptx-pro[pdf]"      # PyMuPDF for cross-platform LibreOffice PNG rendering
pip install "pptx-pro[vlm]"      # google-genai for Stage B Gemini VLM visual auditing
pip install "pptx-pro[windows]"  # pywin32 for headless Windows PowerPoint COM export
```

### MCP Server (Claude Code, Claude Desktop, Cursor, VS Code, Windsurf, Antigravity, Hermes)
```bash
# Zero-install execution via uvx
uvx --from "pptx-pro[mcp]" pptx-pro-mcp

# Claude Code one-liner
claude mcp add pptx-pro -- uvx --from "pptx-pro[mcp]" pptx-pro-mcp
```
See **[`docs/mcp-setup.md`](docs/mcp-setup.md)** for copy-paste JSON/YAML configs for all 7 MCP clients.

### Agent Skill & Claude Code Plugin
```bash
# Open Agent Skills standard (Claude Code, Cursor, Codex, Windsurf, Antigravity, Copilot)
npx skills add UxmanX/pptx-pro
```
Or install as a full Claude Code plugin (bundles both `skills/pptx-pro` and `pptx-pro-mcp`):
```bash
/plugin marketplace add UxmanX/pptx-pro
/plugin install pptx-pro@uxmanx-pptx-pro
```

---

## Quickstart Workflows

### 1. Lint, Inspect, Edit & Repair *Any* Existing `.pptx` / `.potx` Deck
```bash
# Score any deck 0-100 (Grade A-F): OOXML integrity, dangling .rels, collisions, overflow, fonts & WCAG contrast
pptx-pro lint existing_deck.pptx --json

# Extract slides, master layout placeholder maps, {{tags}}, shapes, tables, charts, notes & theme colors
pptx-pro inspect corporate_template.potx --json

# Apply atomic edits (replace text, update table cells/native charts, add/duplicate/delete/reorder slides)
pptx-pro edit existing_deck.pptx -o updated_deck.pptx --ops edits.json --json

# Hydrate a corporate .potx/.pptx master template preserving 100% of masters, logos, fonts & colors
pptx-pro hydrate corporate_template.potx -o q4_board_deck.pptx --spec hydration.json --json

# Auto-fix out-of-bounds shapes and overflowing text frames directly on a .pptx file
pptx-pro fix existing_deck.pptx -o repaired_deck.pptx --json
```

### 2. Markdown-to-PPTX (Zero Coordinates, Native Editable Charts)
```bash
# List all 5 curated WCAG-verified themes and 8 zero-coordinate 16:9 blueprints
pptx-pro themes --json
pptx-pro blueprints --json

# Compile a 6-slide executive deck straight from Markdown
pptx-pro from-markdown examples/showcase_deck.md -o executive_review.pptx --theme modern_cobalt --json

# Or switch to native dark mode with one flag
pptx-pro from-markdown examples/showcase_deck.md -o executive_dark.pptx --theme midnight_dark --json
```

### 3. Shrink 500 MB Corporate Master Templates to ~2 MB (Zero Repair Warnings)
```bash
# Inspect media bloat, embedded video sizes, and unreferenced assets
pptx-pro inventory corporate_master_500mb.pptx --json

# Replace heavy videos with 36-byte ISO/IEC 14496-12 MP4 stubs & purge orphaned media
pptx-pro optimize corporate_master_500mb.pptx -o corporate_master_slim.pptx --json
```

### 4. Full PresentationDSL Pipeline (Custom Precision Layouts)
```bash
pptx-pro schema --json                                               # Export Pydantic v2 JSON Schema
pptx-pro sample -o deck.json --json                                  # Generate 3-slide sample DSL
pptx-pro audit deck.json --json                                      # Stage A geometric audit
pptx-pro patch deck.json -o deck_fixed.json --json                   # Closed-loop auto-fix
pptx-pro compile deck_fixed.json -o review.pptx --json               # Compile to 16:9 .pptx
pptx-pro render review.pptx -o ./slide_previews --json               # Render slide PNGs
pptx-pro visual-audit deck_fixed.json --images-dir ./slide_previews --json
pptx-pro improve legacy_deck.pptx -o modern_deck.pptx --theme modern_slate --json
```

---

## Python API Example

```python
from pathlib import Path
from pptx_pro import (
    compile_markdown_deck,
    lint_pptx_file,
    inspect_pptx_file,
    fix_pptx_file,
    build_slide_from_blueprint,
    get_theme,
    optimize_template,
)

# 1. Compile Markdown directly to a collision-free deck with native editable charts
md = Path("examples/showcase_deck.md").read_text(encoding="utf-8")
ok, msg, dsl = compile_markdown_deck(md, "q4_review.pptx", theme="modern_cobalt")

# 2. Lint any .pptx deck for OOXML integrity, collisions, text overflow & WCAG contrast
report = lint_pptx_file("q4_review.pptx")
print(f"Score: {report.score}/100 ({report.grade}) | Errors: {report.error_count}")

# 3. Inspect slides, shapes, tables, native charts, and speaker notes
inspection = inspect_pptx_file("q4_review.pptx")
print(f"Slides: {inspection.slide_count} | Fonts: {inspection.font_families}")

# 4. Repair an existing broken deck directly
fix_stats = fix_pptx_file("broken_deck.pptx", "repaired_deck.pptx")
print(f"Score: {fix_stats['before_score']} -> {fix_stats['after_score']}")

# 5. Build a zero-coordinate slide from any of the 8 semantic blueprints
slide = build_slide_from_blueprint(
    "kpi_dashboard",
    "slide_kpis",
    {
        "title": "Q4 Scorecard",
        "kpis": [
            {"title": "ARR", "value": "$48.6M", "subtitle": "+34% YoY"},
            {"title": "Uptime", "value": "99.99%", "subtitle": "Zero Sev-1"},
            {"title": "P95 Latency", "value": "68 ms", "subtitle": "-38% QoQ"},
        ],
    },
    theme=get_theme("midnight_dark"),
)

# 6. Shrink a bloated master template with 36-byte ISO MP4 stubs
stats = optimize_template("heavy_template.pptx", "slim_template.pptx")
print(f"{stats['original_size_mb']} MB -> {stats['new_size_mb']} MB ({stats['saved_pct']}% saved)")
```

---

## 15 Sandboxed MCP Tools (`pptx-pro-mcp`)

All MCP file and directory arguments (including nested `template_path` / `image_path` fields) are strictly validated against `PPTX_PRO_ALLOWED_ROOTS` / `--allowed-root` (defaulting safely to `[cwd, tempdir]`).

| Category | Tool | Description |
| --- | --- | --- |
| **Universal `.pptx`/`.potx` QA** | `lint_pptx_file` | Lint any `.pptx`/`.potx` for OOXML integrity, dangling `.rels`, collisions, bounds, Pillow text overflow, font sprawl & WCAG contrast. |
| **Universal `.pptx`/`.potx` QA** | `inspect_pptx_file` | Extract slides, master layout placeholder maps, `{{tag}}` tokens, shapes, tables, native chart metadata, speaker notes, fonts, theme colors & media. |
| **Universal `.pptx`/`.potx` QA** | `fix_pptx_file` | Directly repair out-of-bounds shapes and overflowing text frames on an existing `.pptx` with before/after score delta. |
| **Existing-Deck Editing** | `edit_pptx_deck` | Apply 10 atomic edit operations (`replace_text`, `set_shape_text`, `set_notes`, `update_table_cell`, `update_chart_data`, `add_element`, `add_slide`, `duplicate_slide`, `delete_slide`, `reorder_slides`) with optional post-edit linting. |
| **Corporate Templates** | `hydrate_pptx_template` | Hydrate corporate `.potx`/`.pptx` master templates (transparent `.potx` normalization, native placeholder filling, formatting-preserving `{{tag}}` replacement & brand theme extraction). |
| **Zero-Coord Composer** | `compile_markdown_deck` | Compile a Markdown string or `.md` file directly into a collision-free 16:9 `.pptx` with native editable charts, notes, and optional corporate template inheritance. |
| **Zero-Coord Composer** | `list_layout_blueprints` | Inspect all 8 golden-ratio 16:9 semantic blueprints (`title_hero` through `timeline_roadmap`) and example payloads. |
| **Zero-Coord Composer** | `list_themes` | List all 5 WCAG-AA-verified design themes (`modern_cobalt`, `midnight_dark`, `emerald_exec`, `warm_editorial`, `minimal_mono`). |
| **Precision DSL** | `get_slide_dsl_schema` | Export the full Pydantic v2 JSON Schema for `PresentationDSL`. |
| **Precision DSL** | `audit_deck_geometry` | Run Stage A AABB collision (IoU), margin, Pillow text-overflow, whitespace, and visual balance audit on DSL specs. |
| **Precision DSL** | `auto_fix_deck_layout` | Closed-loop parametric patcher (`shift`, `reposition`, `resize`, `adjust_font`) resolving DSL violations to zero. |
| **Precision DSL** | `compile_presentation` | Compile a `PresentationDSL` JSON spec into a production `.pptx` with native OOXML or 300-DPI Matplotlib charts. |
| **Templates & Media** | `optimize_pptx_template` | Replace heavy embedded videos with valid 36-byte ISO/IEC 14496-12 MP4 stubs and purge orphaned media. |
| **Templates & Media** | `inventory_pptx_media` | Scan `ppt/media/*` assets, sizes, video payloads, and `.rels` reference counts. |
| **Visual Rendering** | `render_slides_to_png` | Render `.pptx` slides to PNG images (and/or PDF) via LibreOffice + PyMuPDF or Windows PowerPoint COM. |

---

## Try & Inspect on Glama

`pptx-pro` is listed on the **[Glama MCP Server Directory (`UxmanX/pptx-pro`)](https://glama.ai/mcp/servers/UxmanX/pptx-pro)** with a root `Dockerfile` for containerized inspection. Before installing locally, you can:

- Browse all 15 MCP tools, parameter schemas, and live quality scores on the **[Glama server page](https://glama.ai/mcp/servers/UxmanX/pptx-pro)**
- Test the server interactively online using **[Glama MCP Inspector](https://glama.ai/mcp/inspector)**

[![Glama MCP Server](https://glama.ai/mcp/servers/UxmanX/pptx-pro/badges/score.svg)](https://glama.ai/mcp/servers/UxmanX/pptx-pro)

---

## Research Foundations

`pptx-pro`'s decoupled "Design First, Verify Geometrically, Compile Once" architecture builds on ideas from:
- **DeepSlides** — separating declarative slide specification from rendering code
- **AeSlides** — deterministic layout constraints, AABB collision rules, and verifiable geometry checks
- **DeepPresenter / PPTAgent** — environment-grounded visual reflection loops and surgical parametric patching

---

## License

MIT License — Copyright (c) 2026 Usman Saleem. See [LICENSE](LICENSE) for details.
