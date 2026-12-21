---
name: pptx-pro
description: "Deterministic PowerPoint (.pptx) engineering via a Pydantic JSON Slide DSL, AABB geometry collision and Pillow font-metrics overflow auditing, closed-loop auto-patching, 300-DPI Matplotlib chart compilation, slide PNG rendering, and MP4-stub template optimization. Use whenever creating, editing, validating, auditing, rendering, or shrinking .pptx presentations."
license: MIT
compatibility: "Python 3.10+. Works cross-platform via CLI (pptx-pro), Python API, or MCP server (pptx-pro-mcp). Optional LibreOffice + PyMuPDF or Windows PowerPoint COM for PNG rendering."
metadata:
  author: UxmanX
  version: "0.1.0"
  repository: "https://github.com/UxmanX/pptx-pro"
---

# `pptx-pro` — Deterministic PowerPoint Engineering for AI Agents

Never emit raw coordinate-guessing `python-pptx` scripts blindly. Use `pptx-pro` to **design slides declaratively in JSON**, **verify geometry mathematically before rendering**, **auto-patch collisions and text overflows**, and **compile clean 16:9 `.pptx` decks** in one deterministic loop.

## Quick Install

```bash
# Install this Agent Skill (Claude Code, Cursor, Codex, Windsurf, Antigravity, Copilot)
npx skills add UxmanX/pptx-pro

# Install Python package + CLI
pip install pptx-pro

# Or run the MCP server directly with uvx (no local venv needed)
uvx --from "pptx-pro[mcp]" pptx-pro-mcp
```

---

## Mandatory Agent Workflow (Design First, Verify Geometrically, Compile Once)

Follow this exact sequence whenever building or fixing a presentation:

1. **Inspect the DSL Schema** (if generating a new spec):
   - MCP: `get_slide_dsl_schema()`
   - CLI: `pptx-pro schema --json`
   - Or bootstrap from a working template: `pptx-pro sample -o deck.json --json`
2. **Draft the Presentation JSON DSL** (`13.333" x 7.5"` widescreen 16:9):
   - Place all elements within safe margins: `left >= 0.5"`, `top >= 0.5"`, `left + width <= 12.833"`, `top + height <= 7.0"`.
   - Target `30%–65%` slide whitespace (`< 20%` is crowded; `> 80%` is sparse).
   - Use structured elements: `kpi_row`, `kpi_card`, `chart` (300-DPI Matplotlib), `table`, `textbox`, `image`, `two_column_split`, `template_tags`.
3. **Run Stage A Geometric Pre-Check**:
   - MCP: `audit_deck_geometry(dsl_json=...)`
   - CLI: `pptx-pro audit deck.json --json`
   - Checks AABB element collisions (with IoU), 4-edge margin breaches, Pillow font-metrics text overflow, whitespace ratio, and visual center-of-mass balance.
4. **Auto-Fix Any Violations (Closed-Loop Parametric Patcher)**:
   - MCP: `auto_fix_deck_layout(dsl_json=...)`
   - CLI: `pptx-pro patch deck.json -o fixed_deck.json --json`
   - Applies surgical `shift`, `reposition`, `resize`, and `adjust_font` patches until `is_valid == true`.
5. **Compile to `.pptx`**:
   - MCP: `compile_presentation(dsl_json=..., output_path="output.pptx")`
   - CLI: `pptx-pro compile fixed_deck.json -o output.pptx --json`
6. **Optional Visual Verification (Render + Stage B Audit)**:
   - MCP: `render_slides_to_png(pptx_path="output.pptx", output_dir="./previews")`
   - CLI: `pptx-pro render output.pptx -o ./previews --json`
   - Inspect rendered PNGs directly or run `EnvironmentGroundedAuditor` (uses `GEMINI_API_KEY` when set, offline heuristic scoring otherwise).

---

## Shrinking Bloated Corporate `.pptx` Templates (500 MB -> ~2 MB)

Enterprise master templates frequently bundle hundreds of megabytes of embedded `.mp4`/`.mov` videos and orphaned images that stall `python-pptx`, email attachments, and CI pipelines.

1. **Inspect media first**:
   - MCP: `inventory_pptx_media(pptx_path="heavy_template.pptx")`
   - CLI: `pptx-pro inventory heavy_template.pptx --json`
2. **Optimize with ISO/IEC 14496-12 MP4 stubbing**:
   - MCP: `optimize_pptx_template(source_path="heavy_template.pptx", output_path="core_template.pptx")`
   - CLI: `pptx-pro optimize heavy_template.pptx -o core_template.pptx --json`
   - Replaces heavy videos with valid 36-byte ISO/IEC 14496-12 MP4 container stubs (`ftyp` + `free`) and purges unreferenced `ppt/media/*` files while keeping 100% of slide masters, layouts, themes, and poster thumbnails intact with zero PowerPoint repair dialogs.

---

## MCP Tools Reference (`pptx-pro-mcp`)

| Tool | Key Arguments | Returns (JSON) |
| --- | --- | --- |
| `get_slide_dsl_schema` | *(none)* | Full Pydantic v2 JSON Schema for `PresentationDSL` |
| `audit_deck_geometry` | `dsl_json` or `dsl_path` | Per-slide collisions (IoU), margin breaches, text overflows, whitespace & balance |
| `auto_fix_deck_layout` | `dsl_json` or `dsl_path`, `output_path` (optional), `max_iterations` | Repaired DSL JSON, applied patches, and `is_valid` status |
| `compile_presentation` | `output_path`, `dsl_json` or `dsl_path`, `run_pre_check`, `auto_fix`, `export_pdf`, `export_png` | Compilation status, output path, slide count, and precheck summary |
| `optimize_pptx_template` | `source_path`, `output_path`, `strip_videos`, `strip_unreferenced`, `video_strategy` | Before/after MB sizes, space saved %, stubbed videos, removed asset count |
| `inventory_pptx_media` | `pptx_path` | File size, media counts, embedded video totals, unreferenced media list |
| `render_slides_to_png` | `pptx_path`, `output_dir`, `pdf_path`, `backend`, `dpi`, `width`, `height` | Rendered PNG paths and backend used (`libreoffice`, `powerpoint_com`, or `auto`) |

---

## CLI Quick Reference (Machine-Readable `--json`)

```bash
pptx-pro schema --json
pptx-pro sample -o deck.json --json
pptx-pro audit deck.json --json
pptx-pro patch deck.json -o fixed.json --json
pptx-pro compile fixed.json -o deck.pptx --json
pptx-pro render deck.pptx -o ./slide_pngs --json
pptx-pro visual-audit fixed.json --images-dir ./slide_pngs --json
pptx-pro inventory heavy.pptx --json
pptx-pro optimize heavy.pptx -o slim.pptx --json
pptx-pro improve legacy.pptx -o modernized.pptx --theme modern_slate --json
```

---

## Minimal Python API Example

```python
from pptx_pro import (
    PresentationDSL,
    DeterministicGeometricAuditor,
    auto_resolve_violations,
    compile_presentation_dsl,
)

dsl = PresentationDSL.from_json(open("examples/sample_deck.json", encoding="utf-8").read())
report = DeterministicGeometricAuditor().audit_presentation(dsl)
if not report.is_valid:
    dsl, patches, _ = auto_resolve_violations(dsl)

compile_presentation_dsl(dsl, "output.pptx")
```
