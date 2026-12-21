# `pptx-pro`

<!-- mcp-name: io.github.UxmanX/pptx-pro -->

[![PyPI](https://img.shields.io/pypi/v/pptx-pro.svg)](https://pypi.org/project/pptx-pro/)
[![CI](https://github.com/UxmanX/pptx-pro/actions/workflows/ci.yml/badge.svg)](https://github.com/UxmanX/pptx-pro/actions/workflows/ci.yml)
[![Python 3.10–3.13](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue.svg)](https://www.python.org/downloads/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![MCP Ready](https://img.shields.io/badge/MCP-stdio%20server-purple.svg)](docs/mcp-setup.md)
[![Glama MCP Server](https://glama.ai/mcp/servers/UxmanX/pptx-pro/badges/score.svg)](https://glama.ai/mcp/servers/UxmanX/pptx-pro)
[![Agent Skills](https://img.shields.io/badge/Agent%20Skills-SKILL.md-orange.svg)](SKILL.md)

**Deterministic PowerPoint engineering for humans and AI coding agents.** `pptx-pro` replaces fragile, coordinate-guessing slide scripts with a Pydantic v2 JSON Slide DSL, a Stage A deterministic geometry engine (AABB collision + IoU, 4-edge safe margins, Pillow font-metrics text overflow, whitespace & balance scoring), a closed-loop parametric auto-patcher, a 300-DPI Matplotlib compiler, an ISO/IEC 14496-12 MP4-stub template optimizer, a `--json` CLI, a native MCP server (`pptx-pro-mcp`), and an open-standard Agent Skill.

---

## Why `pptx-pro`?

| Capability | `pptx-pro` | Raw `python-pptx` | `PptxGenJS` | Typical PowerPoint MCP Servers |
| --- | :---: | :---: | :---: | :---: |
| **Declarative Pydantic v2 JSON Slide DSL + Schema Export** | Yes | No | No | Partial / ad-hoc |
| **Stage A Deterministic AABB Collision & IoU Pre-Check** | Yes | No | No | No |
| **Real Pillow Font-Metrics Text Overflow Detection** | Yes | No | No | No |
| **Closed-Loop Parametric Auto-Patcher (`auto_resolve_violations`)** | Yes | No | No | No |
| **300-DPI In-Memory Matplotlib Charts + KPI Grids + Styled Tables** | Yes | Manual | Built-in JS charts | Basic shapes |
| **Stage B Batched VLM Visual Auditor (w/ Offline Heuristic Fallback)** | Yes | No | No | No |
| **MP4-Stub Template Optimizer (500 MB -> ~2 MB, Zero Repair Errors)** | Yes | No | No | No |
| **Cross-Platform PNG Rendering (LibreOffice + PyMuPDF / Windows COM)** | Yes | No | No | OS-specific |
| **Native MCP Server (`FastMCP` + Zero-Dep JSON-RPC 2.0 Fallback)** | Yes | No | No | MCP only |
| **Agent-Native CLI (`--json` on every command) + `SKILL.md`** | Yes | Library only | Library only | No |

---

## Architecture Pipeline

```mermaid
flowchart LR
    A["Slide Content / Agent Prompt"] --> B["Pydantic v2 JSON Slide DSL"]
    B --> C["Stage A: Deterministic Geometry Auditor\n(AABB Collisions, Margins, Pillow Text Fit)"]
    C -->|Defects Found| D["Parametric Auto-Patcher\n(shift, resize, reposition, adjust_font)"]
    D --> C
    C -->|Zero Violations| E["PPTX Compiler\n(python-pptx + 300-DPI Matplotlib)"]
    E --> F["Production .pptx Deck"]
    F --> G["Slide Renderer\n(LibreOffice + PyMuPDF / Windows COM)"]
    G --> H["Stage B: 5-Slide Batched Visual Auditor\n(Gemini VLM or Offline Heuristic)"]
    H -.->|Optional Refinement Patches| D
```

---

## One-Line Installs

### Python Package & CLI
```bash
pip install pptx-pro
```

Optional extras:
```bash
pip install "pptx-pro[mcp]"      # Official FastMCP runtime (stdio fallback works even without it)
pip install "pptx-pro[pdf]"      # PyMuPDF for cross-platform LibreOffice PNG rendering
pip install "pptx-pro[vlm]"      # google-genai for Stage B Gemini VLM visual auditing
pip install "pptx-pro[windows]"  # pywin32 for headless Windows PowerPoint COM export
```

### MCP Server (Claude Code, Cursor, VS Code, Windsurf, Antigravity, Hermes)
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

## Highlight: Shrink 500 MB Master Templates to ~2 MB (Zero Repair Warnings)

Corporate `.pptx` master templates routinely balloon to 300–600 MB because of embedded `.mp4`/`.mov` background videos and orphaned `ppt/media/*` assets—breaking email limits, Git LFS quotas, and slow `python-pptx` loads.

`pptx-pro`'s **`template_optimizer`** solves this cleanly:
- **ISO/IEC 14496-12 MP4 Stubbing:** Replaces multi-hundred-MB videos with a valid **36-byte MP4 container stub (`ftyp` + `free`)**, eliminating >99% of video payload while preserving every slide master, layout, theme, poster thumbnail, and OOXML relationship—**zero PowerPoint "We found a problem with some content" repair dialogs**.
- **Orphaned Media Purging:** Cross-references every `.rels` file inside the archive and removes unreferenced images/media cleanly.

```bash
# 1. Inspect media bloat and unreferenced assets
pptx-pro inventory corporate_master_500mb.pptx --json

# 2. Shrink 500 MB -> ~2 MB while keeping 100% layout & XML integrity
pptx-pro optimize corporate_master_500mb.pptx -o corporate_master_slim.pptx --json
```

---

## CLI Quickstart (Agent-Ready `--json` on Every Command)

```bash
# Export the full Pydantic v2 JSON Schema for PresentationDSL
pptx-pro schema --json

# Generate a ready-to-compile Q4 Engineering & Product Review spec
pptx-pro sample -o deck.json --json

# Run Stage A deterministic geometry audit (collisions, margins, Pillow text overflow)
pptx-pro audit deck.json --json

# Closed-loop auto-fix all collisions, margin breaches, and text overflows
pptx-pro patch deck.json -o deck_fixed.json --json

# Compile validated DSL to a 16:9 .pptx deck with 300-DPI charts
pptx-pro compile deck_fixed.json -o executive_review.pptx --json

# Render slides to PNG previews (LibreOffice + PyMuPDF or Windows PowerPoint COM)
pptx-pro render executive_review.pptx -o ./slide_previews --json

# Stage B visual aesthetic audit (Gemini VLM via GEMINI_API_KEY, or offline heuristic)
pptx-pro visual-audit deck_fixed.json --images-dir ./slide_previews --json

# Modernize & restyle an existing .pptx presentation with a neutral theme preset
pptx-pro improve legacy_deck.pptx -o modernized_deck.pptx --theme modern_slate --json
```

---

## Python API Example

```python
from pathlib import Path
from pptx_pro import (
    PresentationDSL,
    DeterministicGeometricAuditor,
    auto_resolve_violations,
    compile_presentation_dsl,
    optimize_template,
)

# 1. Load & validate Presentation DSL (Pydantic v2)
spec = PresentationDSL.from_json(Path("examples/sample_deck.json").read_text(encoding="utf-8"))

# 2. Stage A deterministic geometric pre-check (AABB + Pillow font metrics)
report = DeterministicGeometricAuditor().audit_presentation(spec)
if not report.is_valid:
    spec, applied_patches, is_valid = auto_resolve_violations(spec)
    print(f"Auto-patched {len(applied_patches)} layout issues -> valid={is_valid}")

# 3. Compile to production .pptx with 300-DPI Matplotlib charts
compile_presentation_dsl(spec, "q4_engineering_review.pptx")

# 4. Optimize an existing heavy corporate template
stats = optimize_template("heavy_template.pptx", "slim_template.pptx")
print(f"Reduced {stats['original_size_mb']} MB -> {stats['new_size_mb']} MB ({stats['saved_pct']}% saved)")
```

---

## MCP Tools (`pptx-pro-mcp`)

| Tool | Description |
| --- | --- |
| `get_slide_dsl_schema` | Export the full Pydantic v2 JSON Schema for `PresentationDSL`. |
| `audit_deck_geometry` | Run Stage A AABB collision, margin, Pillow text-overflow, whitespace, and balance audit. |
| `auto_fix_deck_layout` | Closed-loop parametric patcher that repairs colliding or overflowing slide layouts. |
| `compile_presentation` | Compile a Presentation DSL JSON spec into a production `.pptx` deck. |
| `optimize_pptx_template` | Strip bloated embedded videos via minimal ISO MP4 stubs and purge orphaned media. |
| `inventory_pptx_media` | Scan `ppt/media/*` assets, sizes, video payloads, and `.rels` reference counts. |
| `render_slides_to_png` | Render `.pptx` slides to PNG images via LibreOffice + PyMuPDF or Windows COM. |

---

## Research Foundations

`pptx-pro`'s decoupled "Design First, Verify Geometrically, Compile Once" architecture builds on ideas from:
- **DeepSlides** — separating declarative slide specification from rendering code
- **AeSlides** — deterministic layout constraints, AABB collision rules, and verifiable geometry checks
- **DeepPresenter / PPTAgent** — environment-grounded visual reflection loops and surgical parametric patching

---

## License

MIT License — Copyright (c) 2026 Usman Saleem. See [LICENSE](LICENSE) for details.
