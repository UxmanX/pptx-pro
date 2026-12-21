# Changelog

All notable changes to `pptx-pro` are documented in this file.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
