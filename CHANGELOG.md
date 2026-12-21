# Changelog

All notable changes to `pptx-pro` are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.2.0] - 2026-12-21

### Added
- **Universal `.pptx` Linter, OOXML Integrity Validator, Inspector & Direct Auto-Fixer (`pptx_pro.linter`)**:
  - `lint_pptx_file()` audits **any** existing `.pptx` deck (whether built by `python-pptx`, `PptxGenJS`, Google Slides, Gamma, Copilot, or PowerPoint) for ZIP/XML integrity, dangling `.rels` targets, orphaned/oversized media, AABB shape collisions, out-of-bounds shapes, safe-margin breaches, Pillow font-metrics text overflow, font-family sprawl, tiny unreadable text, and WCAG 2.1 contrast ratios — returning a structured `PptxLintReport` with `score` (0–100) and `grade` (A–F).
  - `inspect_pptx_file()` extracts deep structured JSON (`PptxInspectionReport`) covering slide dimensions, masters/layouts, shape coordinates, text, tables, native chart types, speaker notes, detected font families, theme/accent colors, and media inventory.
  - `fix_pptx_file()` directly repairs out-of-bounds shapes and overflowing text frames on existing `.pptx` decks and reports before/after lint score deltas.
- **5 Curated WCAG-AA Design Themes (`pptx_pro.themes`)**: `modern_cobalt` (default), `midnight_dark` (`#0B1120` native dark mode), `emerald_exec`, `warm_editorial`, and `minimal_mono`, with `get_theme()`, `list_themes()`, and WCAG 2.1 contrast helpers.
- **8 Zero-Coordinate 16:9 Semantic Layout Blueprints (`pptx_pro.layouts`)**: `title_hero`, `section_divider`, `kpi_dashboard`, `chart_with_takeaways`, `two_column_comparison`, `data_table_slide`, `bento_grid`, and `timeline_roadmap` via `build_slide_from_blueprint()` and `list_blueprints()` — every blueprint is pre-engineered to pass Stage A auditing with zero collisions, margin breaches, or overflows.
- **Native Editable PowerPoint Charts, Rich Inline Markdown & Speaker Notes (`pptx_pro.dsl`, `pptx_pro.compiler`)**:
  - `ChartElement.render_mode` defaults to `"native"` editable OOXML PowerPoint charts (`COLUMN_CLUSTERED`, `COLUMN_STACKED`, `BAR_CLUSTERED`, `LINE_MARKERS`, `PIE`, `DOUGHNUT`) with seamless fallback to `"matplotlib"` 300-DPI figures.
  - `TextBoxElement.rich_text` renders `***bold italic***`, `**bold**`, `*italic*`, `` `code` ``, and nested `- ` bullets cleanly without leaking markdown delimiters.
  - Added slide speaker `notes`, `footer`, `show_slide_number`, solid `background_color` dark-theme rendering, and `PresentationMeta.theme_preset`.
- **Markdown-to-PPTX Compiler (`pptx_pro.markdown_parser`)**: `parse_markdown_to_dsl()` and `compile_markdown_deck()` compile intuitive Markdown decks (YAML-like frontmatter, `---` dividers, `<!-- layout: ... -->`, `<!-- notes: ... -->`, `> KPI:` callouts, GFM tables, and fenced ```` ```chart ```` blocks) into collision-free 16:9 decks with zero coordinates required. Added 6-slide `examples/showcase_deck.md` and upgraded `examples/sample_deck.json`.
- **6 New CLI Subcommands (`pptx-pro`)**: `lint`, `inspect`, `fix`, `from-markdown`, `themes`, and `blueprints` (16 total subcommands, all supporting `--json`).
- **Expanded MCP Server (`pptx-pro-mcp`, 7 -> 13 Tools)**: Added `lint_pptx_file`, `inspect_pptx_file`, `fix_pptx_file`, `compile_markdown_deck`, `list_layout_blueprints`, and `list_themes` across both the official MCP Python SDK and pure-Python stdlib JSON-RPC 2.0 fallback.
- **Visual Showcase Assets**: Added real PowerPoint-rendered `docs/assets/showcase_grid.png` and `docs/assets/before_after_autofix.png` visual proofs to `README.md`.

## [0.1.2] - 2026-12-21

### Fixed
- Match exact GitHub namespace casing (`io.github.UxmanX/pptx-pro`) in `server.json` and PyPI `README.md` ownership marker for Official MCP Registry OIDC publishing.

## [0.1.1] - 2026-12-21

### Changed
- Added Official MCP Registry PyPI ownership verification marker (`<!-- mcp-name: io.github.uxmanx/pptx-pro -->`), PyPI & Glama badges in `README.md`, and schema-compliant <=100-char description in `server.json`.
- Added automated Official MCP Registry OIDC publishing job (`publish-mcp`) to `.github/workflows/publish.yml`.

## [0.1.0] - 2026-12-21

### Added
- **Pydantic v2 Presentation JSON DSL (`pptx_pro.dsl`)**: Declarative 16:9 presentation schema (`PresentationDSL`, `SlideDSL`, `ThemeConfig`, `KPIRowElement`, `KPICardElement`, `ChartElement`, `TableElement`, `TextBoxElement`, `ImageElement`, `TemplateTagsElement`, `TwoColumnSplitElement`) with `export_json_schema()`, `from_dict()`, and `to_dict()` round-trip helpers.
- **Stage A Deterministic Geometric Auditor (`pptx_pro.geometry`)**: Pure-Python AABB bounding-box collision detection with Intersection-over-Union (IoU), 4-edge safe margin checks, Pillow `ImageFont` glyph-metrics text overflow estimation (with cross-platform font lookup and deterministic heuristic fallback), whitespace ratio analysis, and horizontal/vertical visual balance scoring.
- **Closed-Loop Parametric Patcher (`pptx_pro.patcher`)**: Surgical layout mutation operators (`shift`, `reposition`, `resize`, `adjust_font`, `replace_text`, `set_color`) and `auto_resolve_violations()` iterative repair loop.
- **Production PPTX Compiler (`pptx_pro.compiler`)**: `python-pptx` + 300-DPI in-memory Matplotlib chart compiler supporting KPI grids, styled tables with conditional highlight columns, multi-series charts, and two-column split layouts.
- **Cross-Platform Slide Renderer (`pptx_pro.renderer`)**: LibreOffice headless (`soffice --headless --convert-to pdf`) + PyMuPDF rendering on Linux/macOS/Windows, plus optional Windows PowerPoint COM export with deterministic cleanup.
- **Stage B Visual Auditor (`pptx_pro.auditor`)**: 5-slide batched Vision-Language aesthetic rubric evaluator using standard `GEMINI_API_KEY` / `GOOGLE_API_KEY` environment variables, with deterministic offline heuristic fallback.
- **Master Template Optimizer (`pptx_pro.template_optimizer`)**: Media inventory scanner and 36-byte ISO/IEC 14496-12 MP4 stubbing (`ftyp` + `free`) + unreferenced asset purger that shrinks bloated multi-hundred-MB templates down to lightweight decks with zero PowerPoint repair warnings.
- **Existing-Deck Restyler (`pptx_pro.improver`)**: Utility for restyling and standardizing existing `.pptx` decks with neutral executive design tokens.
- **Agent-Friendly CLI (`pptx-pro`)**: Unified subcommands (`compile`, `audit`, `patch`, `optimize`, `inventory`, `render`, `schema`, `sample`, `visual-audit`, `improve`) with `--json` machine-readable output.
- **MCP Server (`pptx-pro-mcp` / `pptx_pro.mcp_server`)**: Official MCP SDK server (`FastMCP` on `mcp` 1.x / `MCPServer` on `mcp` 2.x) with a built-in pure-Python stdlib JSON-RPC 2.0 stdio fallback exposing 7 focused tools (`get_slide_dsl_schema`, `audit_deck_geometry`, `auto_fix_deck_layout`, `compile_presentation`, `optimize_pptx_template`, `inventory_pptx_media`, `render_slides_to_png`).
- **Agent Discovery & Packaging**: Open-standard `SKILL.md` & `skills/pptx-pro/SKILL.md`, Claude Code `.claude-plugin/plugin.json` & `marketplace.json`, MCP Registry `server.json`, `glama.json`, `smithery.yaml`, `AGENTS.md`, `llms.txt`, and GitHub Actions CI + PyPI Trusted Publishing OIDC workflows.
