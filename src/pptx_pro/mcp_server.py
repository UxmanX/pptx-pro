"""
mcp_server.py - Sandboxed Model Context Protocol (MCP) server for pptx-pro.

Exposes 15 focused, disjoint PowerPoint engineering tools returning structured JSON:
  1.  get_slide_dsl_schema
  2.  audit_deck_geometry
  3.  auto_fix_deck_layout
  4.  compile_presentation
  5.  optimize_pptx_template
  6.  inventory_pptx_media
  7.  render_slides_to_png
  8.  lint_pptx_file
  9.  inspect_pptx_file
  10. fix_pptx_file
  11. compile_markdown_deck
  12. list_layout_blueprints
  13. list_themes
  14. edit_pptx_deck
  15. hydrate_pptx_template

Security:
  - Every file/directory argument AND nested path inside DSL, Markdown frontmatter,
    edit operations, and hydration specs is strictly validated through
    `pptx_pro.security.resolve_safe_path(...)` against allowed root directories
    (configured via `--allowed-root` or `PPTX_PRO_ALLOWED_ROOTS`, defaulting safely
    to `[cwd, tempdir]`).

Runtime support:
  - Uses the official MCP Python SDK (`mcp.server.fastmcp.FastMCP` on mcp 1.x or
    `mcp.server.mcpserver.MCPServer` on mcp 2.x) when `mcp` is installed.
  - Includes a zero-dependency pure-Python stdlib JSON-RPC 2.0 stdio fallback so
    `pptx-pro-mcp` runs cleanly even without optional extras installed.
"""

from __future__ import annotations

import argparse
import json
import sys
from typing import (
    Annotated,
    Any,
    Callable,
    Dict,
    List,
    Literal,
    Optional,
    Sequence,
    TextIO,
    Tuple,
    Union,
)

from pydantic import Field

from . import __version__
from .compiler import PresentationCompiler, compile_presentation_dsl
from .dsl import PresentationDSL, export_json_schema
from .editor import edit_pptx_deck as _edit_pptx_deck
from .geometry import DeterministicGeometricAuditor
from .hydrator import hydrate_template as _hydrate_template
from .layouts import list_blueprints as _list_blueprints
from .linter import (
    fix_pptx_file as _fix_pptx_file,
)
from .linter import (
    inspect_pptx_file as _inspect_pptx_file,
)
from .linter import (
    lint_pptx_file as _lint_pptx_file,
)
from .markdown_parser import parse_markdown_to_dsl
from .patcher import auto_resolve_violations
from .renderer import render_presentation
from .security import (
    resolve_safe_path,
    set_allowed_roots,
    validate_dsl_paths,
    validate_nested_dict_paths,
)
from .template_optimizer import inventory_template_media, optimize_template
from .themes import list_themes as _list_themes

SERVER_NAME = "pptx-pro"
PROTOCOL_VERSION = "2024-11-05"
SERVER_INSTRUCTIONS = (
    "Sandboxed deterministic PowerPoint (.pptx/.potx) engineering server with 15 local tools across five disjoint areas: "
    "1) Audit & inspect existing decks/templates: lint_pptx_file (read-only defect audit), inspect_pptx_file (read-only structure, layouts, placeholders & {{tag}} discovery), "
    "inventory_pptx_media (read-only media scan), and render_slides_to_png (PNG/PDF export). "
    "2) Modify existing decks: edit_pptx_deck (atomic text/shape/table/chart/slide edits), fix_pptx_file (geometry/overflow auto-repair), "
    "and optimize_pptx_template (36-byte MP4-stub video shrinking). "
    "3) Corporate template hydration: hydrate_pptx_template (fills .potx/.pptx master layouts, native placeholders & {{tags}}). "
    "4) Zero-coordinate authoring: list_themes, list_layout_blueprints, and compile_markdown_deck (Markdown -> 16:9 .pptx with native charts). "
    "5) Precision PresentationDSL JSON specs: get_slide_dsl_schema, audit_deck_geometry, auto_fix_deck_layout, and compile_presentation. "
    "All filesystem paths are sandboxed to PPTX_PRO_ALLOWED_ROOTS (default: workspace cwd and tempdir) with zero external network calls."
)

_PPTX_INPUT_EXTS = (".pptx", ".potx", ".ppsx")
_PPTX_OUTPUT_EXTS = (".pptx",)


def _load_dsl(
    dsl_json: Optional[Union[str, Dict[str, Any]]] = None,
    dsl_path: Optional[str] = None,
) -> PresentationDSL:
    """Load, validate, and path-sandbox a PresentationDSL from a dict, JSON string, or file path."""
    dsl: Optional[PresentationDSL] = None

    if dsl_json is not None:
        if isinstance(dsl_json, dict):
            dsl = PresentationDSL.from_dict(dsl_json)
        elif isinstance(dsl_json, str):
            stripped = dsl_json.strip()
            if stripped.startswith("{"):
                dsl = PresentationDSL.from_json(stripped)
            else:
                safe_p = resolve_safe_path(stripped, must_exist=True, label="dsl_json")
                dsl = PresentationDSL.from_json(safe_p.read_text(encoding="utf-8"))
        else:
            raise TypeError(f"dsl_json must be a JSON string or dict, got {type(dsl_json).__name__}")
    elif dsl_path:
        safe_path = resolve_safe_path(dsl_path, must_exist=True, label="dsl_path")
        dsl = PresentationDSL.from_json(safe_path.read_text(encoding="utf-8"))
    else:
        raise ValueError("Provide either 'dsl_json' (JSON string or dict) or 'dsl_path' (file path).")

    validate_dsl_paths(dsl)
    return dsl


def _load_json_payload(
    raw: Union[str, Dict[str, Any], Sequence[Dict[str, Any]]],
    *,
    expect_list: bool,
    label: str,
) -> Any:
    """Load an inline dict/list, JSON string, or sandboxed JSON file path and validate nested paths."""
    if isinstance(raw, str):
        stripped = raw.strip()
        if (expect_list and stripped.startswith("[")) or stripped.startswith("{"):
            parsed = json.loads(stripped)
        else:
            safe_p = resolve_safe_path(stripped, must_exist=True, label=label)
            parsed = json.loads(safe_p.read_text(encoding="utf-8"))
    else:
        parsed = raw

    if expect_list:
        if isinstance(parsed, dict) and isinstance(parsed.get("operations"), list):
            parsed = parsed["operations"]
        if not isinstance(parsed, list):
            raise ValueError(f"{label} must be a list of operation dicts or a JSON file containing one.")
    else:
        if not isinstance(parsed, dict):
            raise ValueError(f"{label} must be a JSON object or a JSON file containing one.")

    validate_nested_dict_paths(parsed)
    return parsed


def get_slide_dsl_schema() -> Dict[str, Any]:
    """Return the Pydantic v2 JSON Schema for PresentationDSL precision specs."""
    return export_json_schema()


def audit_deck_geometry(
    dsl_json: Annotated[
        Optional[Union[str, Dict[str, Any]]],
        Field(description="PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path."),
    ] = None,
    dsl_path: Annotated[
        Optional[str],
        Field(description="Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json."),
    ] = None,
    use_font_metrics: Annotated[
        bool,
        Field(description="Use Pillow TrueType glyph metrics for text-fit overflow estimation instead of character heuristics."),
    ] = True,
    margin_left: Annotated[
        float,
        Field(ge=0.0, description="Left safe margin in inches for 16:9 (13.333 x 7.5 in) slides."),
    ] = 0.5,
    margin_right: Annotated[
        float,
        Field(ge=0.0, description="Right safe margin in inches."),
    ] = 0.5,
    margin_top: Annotated[
        float,
        Field(ge=0.0, description="Top safe margin in inches."),
    ] = 0.5,
    margin_bottom: Annotated[
        float,
        Field(ge=0.0, description="Bottom safe margin in inches."),
    ] = 0.5,
) -> Dict[str, Any]:
    """Run Stage A deterministic AABB collision, margin, Pillow text-overflow, whitespace, and balance audit."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    auditor = DeterministicGeometricAuditor(
        margin_left=margin_left,
        margin_right=margin_right,
        margin_top=margin_top,
        margin_bottom=margin_bottom,
        use_font_metrics=use_font_metrics,
    )
    report = auditor.audit_presentation(dsl)
    return report.to_dict()


def auto_fix_deck_layout(
    dsl_json: Annotated[
        Optional[Union[str, Dict[str, Any]]],
        Field(description="PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path."),
    ] = None,
    dsl_path: Annotated[
        Optional[str],
        Field(description="Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json."),
    ] = None,
    output_path: Annotated[
        Optional[str],
        Field(description="Optional destination path (within allowed roots) to save the repaired PresentationDSL JSON file."),
    ] = None,
    max_iterations: Annotated[
        int,
        Field(ge=1, le=20, description="Maximum closed-loop audit-and-patch solver iterations."),
    ] = 5,
    use_font_metrics: Annotated[
        bool,
        Field(description="Use Pillow TrueType glyph metrics when measuring text overflow during patching."),
    ] = True,
) -> Dict[str, Any]:
    """Run the closed-loop parametric patcher until collisions, margin breaches, and text overflows are resolved."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    auditor = DeterministicGeometricAuditor(use_font_metrics=use_font_metrics)
    fixed_dsl, applied_patches, is_valid = auto_resolve_violations(
        dsl,
        max_iterations=max_iterations,
        auditor=auditor,
    )

    saved_path: Optional[str] = None
    if output_path:
        safe_out = resolve_safe_path(output_path, label="output_path")
        safe_out.parent.mkdir(parents=True, exist_ok=True)
        safe_out.write_text(fixed_dsl.to_json(), encoding="utf-8")
        saved_path = str(safe_out)

    return {
        "success": True,
        "is_valid": is_valid,
        "patches_applied": len(applied_patches),
        "patches": applied_patches,
        "output_path": saved_path,
        "fixed_dsl": fixed_dsl.to_dict(),
    }


def compile_presentation(
    output_path: Annotated[
        str,
        Field(description="Destination local .pptx file path (within allowed roots; overwrites if it exists)."),
    ],
    dsl_json: Annotated[
        Optional[Union[str, Dict[str, Any]]],
        Field(description="PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path."),
    ] = None,
    dsl_path: Annotated[
        Optional[str],
        Field(description="Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json."),
    ] = None,
    run_pre_check: Annotated[
        bool,
        Field(description="Run Stage A deterministic geometry pre-check before compiling the .pptx."),
    ] = True,
    auto_fix: Annotated[
        bool,
        Field(description="Automatically patch Stage A geometry violations before compiling."),
    ] = True,
    export_pdf: Annotated[
        bool,
        Field(description="Also export a vector PDF next to the compiled .pptx using the configured renderer."),
    ] = False,
    export_png: Annotated[
        bool,
        Field(description="Also render per-slide PNG previews after compilation."),
    ] = False,
    png_dir: Annotated[
        Optional[str],
        Field(description="Optional output directory (within allowed roots) for rendered slide PNGs when export_png is true."),
    ] = None,
    renderer_backend: Annotated[
        Literal["auto", "libreoffice", "com"],
        Field(description="Slide rendering backend used when export_pdf or export_png is true."),
    ] = "auto",
) -> Dict[str, Any]:
    """Compile a PresentationDSL specification into a 16:9 .pptx deck with native editable charts or 300-DPI Matplotlib."""
    dsl = _load_dsl(dsl_json=dsl_json, dsl_path=dsl_path)
    safe_output = resolve_safe_path(
        output_path,
        allowed_extensions=_PPTX_OUTPUT_EXTS,
        label="output_path",
    )
    safe_png_dir: Optional[str] = None
    if png_dir:
        safe_png_dir = str(resolve_safe_path(png_dir, allow_dir=True, label="png_dir"))

    ok, msg = compile_presentation_dsl(
        spec=dsl,
        output_pptx_path=str(safe_output),
        export_pdf=export_pdf,
        export_png=export_png,
        png_dir=safe_png_dir,
        run_pre_check=run_pre_check,
        auto_fix=auto_fix,
        renderer_backend=renderer_backend,
    )
    return {
        "success": ok,
        "output_path": str(safe_output),
        "slide_count": len(dsl.slides),
        "title": dsl.meta.title,
        "message": msg,
    }


def optimize_pptx_template(
    source_path: Annotated[
        str,
        Field(description="Path (within allowed roots) to the input .pptx/.potx template file to shrink."),
    ],
    output_path: Annotated[
        str,
        Field(description="Destination path (within allowed roots) for the optimized .pptx/.potx file (source is untouched)."),
    ],
    strip_videos: Annotated[
        bool,
        Field(description="Replace or remove embedded video files inside ppt/media/."),
    ] = True,
    strip_unreferenced: Annotated[
        bool,
        Field(description="Delete orphaned ppt/media/* files not referenced by any .rels XML part."),
    ] = True,
    video_strategy: Annotated[
        Literal["stub", "remove"],
        Field(description="'stub' replaces videos with a valid 36-byte ISO/IEC 14496-12 MP4 stub (zero repair prompts); 'remove' deletes video entries."),
    ] = "stub",
) -> Dict[str, Any]:
    """Replace heavy embedded videos with valid 36-byte ISO MP4 stubs and purge unreferenced media assets."""
    safe_src = resolve_safe_path(
        source_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="source_path",
    )
    safe_out = resolve_safe_path(
        output_path,
        allowed_extensions=(".pptx", ".potx"),
        label="output_path",
    )
    result = optimize_template(
        source_pptx=str(safe_src),
        output_pptx=str(safe_out),
        strip_videos=strip_videos,
        strip_unreferenced=strip_unreferenced,
        video_strategy=video_strategy,
    )
    return {"success": True, **result}


def inventory_pptx_media(
    pptx_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to an existing .pptx/.potx archive to inspect."),
    ],
) -> Dict[str, Any]:
    """Audit all embedded media files, video sizes, and .rels references inside a .pptx/.potx archive."""
    safe_path = resolve_safe_path(
        pptx_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="pptx_path",
    )
    inv = inventory_template_media(str(safe_path))
    return {
        "success": True,
        "pptx_path": str(safe_path),
        **inv.to_dict(),
    }


def render_slides_to_png(
    pptx_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to the source .pptx file to render."),
    ],
    output_dir: Annotated[
        Optional[str],
        Field(description="Destination folder (within allowed roots) for rendered slide PNG images. Defaults to '<pptx_stem>_slides' when pdf_path is omitted."),
    ] = None,
    pdf_path: Annotated[
        Optional[str],
        Field(description="Optional destination file path (within allowed roots) for an exported PDF copy."),
    ] = None,
    backend: Annotated[
        Literal["auto", "libreoffice", "com"],
        Field(description="Rendering backend: 'auto' picks LibreOffice + PyMuPDF or Windows PowerPoint COM."),
    ] = "auto",
    dpi: Annotated[
        int,
        Field(ge=72, le=600, description="Rasterization DPI used by the LibreOffice + PyMuPDF backend."),
    ] = 150,
    width: Annotated[
        int,
        Field(ge=320, le=7680, description="Output PNG width in pixels for the Windows PowerPoint COM backend."),
    ] = 1920,
    height: Annotated[
        int,
        Field(ge=180, le=4320, description="Output PNG height in pixels for the Windows PowerPoint COM backend."),
    ] = 1080,
) -> Dict[str, Any]:
    """Render .pptx slides to PNG images (and/or PDF) via LibreOffice + PyMuPDF or Windows PowerPoint COM."""
    safe_pptx = resolve_safe_path(
        pptx_path,
        must_exist=False,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="pptx_path",
    )
    safe_pdf: Optional[str] = None
    if pdf_path:
        safe_pdf = str(
            resolve_safe_path(pdf_path, allowed_extensions=(".pdf",), label="pdf_path")
        )

    safe_dir: Optional[str] = None
    if output_dir:
        safe_dir = str(resolve_safe_path(output_dir, allow_dir=True, label="output_dir"))
    elif not safe_pdf:
        default_dir = safe_pptx.with_name(f"{safe_pptx.stem}_slides")
        safe_dir = str(resolve_safe_path(default_dir, allow_dir=True, label="output_dir"))

    res = render_presentation(
        pptx_path=str(safe_pptx),
        out_pdf_path=safe_pdf,
        out_png_dir=safe_dir,
        backend=backend,
        dpi=dpi,
        width=width,
        height=height,
    )
    return res.to_dict()


def lint_pptx_file(
    pptx_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to any existing .pptx or .potx file to audit."),
    ],
    margin_in: Annotated[
        float,
        Field(ge=0.0, description="Minimum safe margin from slide edges in inches before flagging SAFE_MARGIN_BREACH."),
    ] = 0.35,
    collision_tolerance_in: Annotated[
        float,
        Field(ge=0.0, description="Minimum AABB overlap in inches required to report SHAPE_COLLISION."),
    ] = 0.02,
    min_font_pt: Annotated[
        float,
        Field(ge=4.0, description="Minimum readable font size in points before warning TINY_FONT."),
    ] = 10.0,
    max_font_families: Annotated[
        int,
        Field(ge=1, description="Maximum distinct font families allowed across the deck before warning TOO_MANY_FONTS."),
    ] = 3,
    min_contrast_ratio: Annotated[
        float,
        Field(ge=1.0, le=21.0, description="Minimum WCAG 2.1 contrast ratio for explicit foreground/background color pairs."),
    ] = 4.5,
    use_font_metrics: Annotated[
        bool,
        Field(description="Use Pillow TrueType glyph metrics for accurate text-frame overflow detection."),
    ] = True,
) -> Dict[str, Any]:
    """Lint any existing .pptx/.potx for OOXML integrity, dangling .rels, shape collisions, bounds, overflow, fonts & WCAG contrast."""
    safe_path = resolve_safe_path(
        pptx_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="pptx_path",
    )
    report = _lint_pptx_file(
        str(safe_path),
        margin_in=margin_in,
        collision_tolerance_in=collision_tolerance_in,
        min_font_pt=min_font_pt,
        max_font_families=max_font_families,
        min_contrast_ratio=min_contrast_ratio,
        use_font_metrics=use_font_metrics,
    )
    return {"success": True, **report.to_dict()}


def inspect_pptx_file(
    pptx_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to any existing .pptx or .potx file to inspect."),
    ],
) -> Dict[str, Any]:
    """Extract structured slides, master layouts & placeholders, {{tags}}, shapes, tables, charts, speaker notes, fonts, theme colors & media."""
    safe_path = resolve_safe_path(
        pptx_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="pptx_path",
    )
    report = _inspect_pptx_file(str(safe_path))
    return {"success": True, **report.to_dict()}


def fix_pptx_file(
    source_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to the source .pptx/.potx deck to repair."),
    ],
    output_path: Annotated[
        str,
        Field(description="Destination path (within allowed roots) for the repaired .pptx file (source is untouched)."),
    ],
    fix_overflow: Annotated[
        bool,
        Field(description="Scale down overflowing text frames and enable word wrapping."),
    ] = True,
    fix_bounds: Annotated[
        bool,
        Field(description="Clamp shapes extending beyond slide boundaries safely back inside the slide canvas."),
    ] = True,
    min_font_pt: Annotated[
        float,
        Field(ge=6.0, description="Minimum font size floor in points when shrinking overflowing text."),
    ] = 9.0,
) -> Dict[str, Any]:
    """Directly repair out-of-bounds shapes and overflowing text frames on an existing .pptx file and report score delta."""
    safe_src = resolve_safe_path(
        source_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="source_path",
    )
    safe_out = resolve_safe_path(
        output_path,
        allowed_extensions=_PPTX_OUTPUT_EXTS,
        label="output_path",
    )
    result = _fix_pptx_file(
        source_pptx=str(safe_src),
        output_pptx=str(safe_out),
        fix_overflow=fix_overflow,
        fix_bounds=fix_bounds,
        min_font_pt=min_font_pt,
    )
    return {"success": True, **result}


def compile_markdown_deck(
    output_path: Annotated[
        str,
        Field(description="Destination local .pptx file path (within allowed roots; overwrites if it exists)."),
    ],
    markdown_text: Annotated[
        Optional[str],
        Field(description="Raw Markdown deck string separated by '---' slide dividers. Provide either markdown_text or markdown_path."),
    ] = None,
    markdown_path: Annotated[
        Optional[str],
        Field(description="Local file path (within allowed roots) to a Markdown (.md) presentation file. Provide either markdown_path or markdown_text."),
    ] = None,
    theme: Annotated[
        Literal["modern_cobalt", "midnight_dark", "emerald_exec", "warm_editorial", "minimal_mono"],
        Field(description="Curated WCAG-AA theme preset name."),
    ] = "modern_cobalt",
    auto_fix: Annotated[
        bool,
        Field(description="Run Stage A deterministic geometry auto-fixing before compiling the .pptx."),
    ] = True,
    template_path: Annotated[
        Optional[str],
        Field(description="Optional corporate .potx or .pptx master template path (within allowed roots) to inherit masters/themes."),
    ] = None,
) -> Dict[str, Any]:
    """Compile a Markdown deck string or .md file directly into a collision-free 16:9 .pptx with native editable charts."""
    content: Optional[str] = None
    if markdown_text is not None:
        content = markdown_text
    elif markdown_path:
        safe_md = resolve_safe_path(markdown_path, must_exist=True, label="markdown_path")
        content = safe_md.read_text(encoding="utf-8")
    else:
        raise ValueError("Provide either 'markdown_text' (string) or 'markdown_path' (.md file path).")

    safe_template: Optional[str] = None
    if template_path:
        safe_template = str(
            resolve_safe_path(
                template_path,
                must_exist=True,
                allowed_extensions=_PPTX_INPUT_EXTS,
                label="template_path",
            )
        )

    safe_output = resolve_safe_path(
        output_path,
        allowed_extensions=_PPTX_OUTPUT_EXTS,
        label="output_path",
    )

    dsl = parse_markdown_to_dsl(content, theme=theme, template_path=safe_template)
    # Validate any template_path declared inside Markdown frontmatter too
    validate_dsl_paths(dsl)

    compiler = PresentationCompiler(dsl)
    ok, msg = compiler.compile(str(safe_output), run_pre_check=True, auto_fix=auto_fix)
    return {
        "success": ok,
        "output_path": str(safe_output),
        "slide_count": len(dsl.slides),
        "title": dsl.meta.title,
        "theme": dsl.meta.theme_preset or theme,
        "message": msg,
    }


def list_layout_blueprints() -> Dict[str, Any]:
    """Return metadata, content schemas, and examples for all 8 zero-coordinate 16:9 layout blueprints."""
    items = _list_blueprints()
    return {
        "success": True,
        "count": len(items),
        "blueprints": items,
    }


def list_themes() -> Dict[str, Any]:
    """Return metadata and WCAG-verified color/font tokens for all 5 curated presentation design themes."""
    items = _list_themes()
    return {
        "success": True,
        "count": len(items),
        "themes": items,
    }


def edit_pptx_deck(
    source_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to the existing .pptx or .potx file to modify."),
    ],
    output_path: Annotated[
        str,
        Field(description="Destination local .pptx file path (within allowed roots; overwrites if it exists; source is untouched)."),
    ],
    operations: Annotated[
        Union[List[Dict[str, Any]], str],
        Field(
            description=(
                "Ordered list of edit operation dicts (or JSON string / file path). Each item needs 'op' in "
                "['replace_text', 'set_shape_text', 'set_notes', 'update_table_cell', 'update_chart_data', "
                "'add_element', 'add_slide', 'duplicate_slide', 'delete_slide', 'reorder_slides']."
            )
        ),
    ],
    run_lint: Annotated[
        bool,
        Field(description="Run lint_pptx_file on the saved output deck and include lint_score and lint_grade in the result."),
    ] = True,
) -> Dict[str, Any]:
    """Apply atomic content, table, native chart, and slide-structure edits to an existing .pptx deck."""
    safe_src = resolve_safe_path(
        source_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="source_path",
    )
    safe_out = resolve_safe_path(
        output_path,
        allowed_extensions=_PPTX_OUTPUT_EXTS,
        label="output_path",
    )
    parsed_ops = _load_json_payload(operations, expect_list=True, label="operations")
    result = _edit_pptx_deck(
        source_pptx=str(safe_src),
        output_pptx=str(safe_out),
        operations=parsed_ops,
        run_lint=run_lint,
    )
    return {"success": True, **result}


def hydrate_pptx_template(
    template_path: Annotated[
        str,
        Field(description="Local file path (within allowed roots) to a corporate .potx or .pptx master template."),
    ],
    output_path: Annotated[
        str,
        Field(description="Destination local .pptx file path (within allowed roots; overwrites if it exists; template is untouched)."),
    ],
    hydration_spec: Annotated[
        Union[Dict[str, Any], str],
        Field(
            description=(
                "Hydration specification dict (or JSON string / file path) supporting 'global_tags', "
                "'keep_existing_slides', 'keep_slide_indices', 'existing_slide_updates', 'slides' "
                "(each with 'layout'/'layout_index', 'title', 'subtitle', 'body', 'placeholders', 'table', 'chart', 'picture', 'elements', 'notes'), "
                "and 'core_properties'."
            )
        ),
    ],
    run_lint: Annotated[
        bool,
        Field(description="Run lint_pptx_file on the hydrated output deck and include lint_score and lint_grade in the result."),
    ] = True,
) -> Dict[str, Any]:
    """Hydrate a corporate .potx or .pptx master template by filling native placeholders, layouts, and {{tags}}."""
    safe_tpl = resolve_safe_path(
        template_path,
        must_exist=True,
        allowed_extensions=_PPTX_INPUT_EXTS,
        label="template_path",
    )
    safe_out = resolve_safe_path(
        output_path,
        allowed_extensions=_PPTX_OUTPUT_EXTS,
        label="output_path",
    )
    parsed_spec = _load_json_payload(hydration_spec, expect_list=False, label="hydration_spec")
    result = _hydrate_template(
        template_path=str(safe_tpl),
        output_pptx=str(safe_out),
        hydration_spec=parsed_spec,
        run_lint=run_lint,
    )
    return {"success": True, **result}


TOOL_SPECS: List[Dict[str, Any]] = [
    {
        "name": "get_slide_dsl_schema",
        "title": "Get PresentationDSL JSON Schema",
        "description": (
            "Export the complete Pydantic v2 JSON Schema for PresentationDSL precision slide specs "
            "(coordinates, themes, KPI rows, native/matplotlib charts, tables, rich-text boxes, and speaker notes). "
            "Use when authoring custom-coordinate JSON decks for compile_presentation; for zero-coordinate Markdown decks "
            "use list_layout_blueprints and compile_markdown_deck, or for corporate templates use hydrate_pptx_template. "
            "Returns the JSON Schema object with no disk or network side effects."
        ),
        "annotations": {
            "title": "Get PresentationDSL JSON Schema",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {},
            "additionalProperties": False,
        },
        "handler": get_slide_dsl_schema,
    },
    {
        "name": "audit_deck_geometry",
        "title": "Audit PresentationDSL Geometry",
        "description": (
            "Audit a pre-compilation PresentationDSL JSON spec for AABB element collisions (with IoU), "
            "4-edge safe-margin breaches, Pillow font-metrics text overflow, whitespace ratio, and visual balance. "
            "Use for PresentationDSL JSON specs only; to audit an existing .pptx/.potx file on disk use lint_pptx_file instead. "
            "Returns a structured geometry report with per-slide violations and is_valid boolean; performs no disk writes."
        ),
        "annotations": {
            "title": "Audit PresentationDSL Geometry",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "dsl_json": {
                    "description": "PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json.",
                },
                "use_font_metrics": {
                    "type": "boolean",
                    "default": True,
                    "description": "Use Pillow TrueType glyph metrics for text-fit overflow estimation instead of character heuristics.",
                },
                "margin_left": {"type": "number", "default": 0.5, "minimum": 0.0, "description": "Left safe margin in inches for 16:9 (13.333 x 7.5 in) slides."},
                "margin_right": {"type": "number", "default": 0.5, "minimum": 0.0, "description": "Right safe margin in inches."},
                "margin_top": {"type": "number", "default": 0.5, "minimum": 0.0, "description": "Top safe margin in inches."},
                "margin_bottom": {"type": "number", "default": 0.5, "minimum": 0.0, "description": "Bottom safe margin in inches."},
            },
        },
        "handler": audit_deck_geometry,
    },
    {
        "name": "auto_fix_deck_layout",
        "title": "Auto-Fix PresentationDSL Layout",
        "description": (
            "Iteratively patch element coordinates, sizes, and font scales in a PresentationDSL JSON spec to resolve "
            "AABB collisions, safe-margin breaches, and text overflows. Use for PresentationDSL JSON specs only; to repair "
            "geometry defects on an existing .pptx file directly use fix_pptx_file instead. Returns is_valid, patches_applied, "
            "patches, and fixed_dsl; if output_path is given, creates or overwrites that JSON file within allowed roots without modifying source inputs."
        ),
        "annotations": {
            "title": "Auto-Fix PresentationDSL Layout",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "dsl_json": {
                    "description": "PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Optional destination path (within allowed roots) to save the repaired PresentationDSL JSON file.",
                },
                "max_iterations": {
                    "type": "integer",
                    "default": 5,
                    "minimum": 1,
                    "maximum": 20,
                    "description": "Maximum closed-loop audit-and-patch solver iterations.",
                },
                "use_font_metrics": {
                    "type": "boolean",
                    "default": True,
                    "description": "Use Pillow TrueType glyph metrics when measuring text overflow during patching.",
                },
            },
        },
        "handler": auto_fix_deck_layout,
    },
    {
        "name": "compile_presentation",
        "title": "Compile PresentationDSL to PPTX",
        "description": (
            "Compile a PresentationDSL JSON specification into a 16:9 .pptx file with native editable PowerPoint charts "
            "(or 300-DPI Matplotlib fallback), KPI rows, tables, rich text, speaker notes, and optional PDF/PNG export. "
            "Use for custom-coordinate PresentationDSL JSON specs; to build decks from Markdown without coordinates use "
            "compile_markdown_deck, or to populate a corporate .potx/.pptx master template use hydrate_pptx_template instead. "
            "Creates or overwrites output_path within allowed roots and returns success, output_path, slide_count, title, and message."
        ),
        "annotations": {
            "title": "Compile PresentationDSL to PPTX",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {
                    "type": "string",
                    "description": "Destination local .pptx file path (within allowed roots; overwrites if it exists).",
                },
                "dsl_json": {
                    "description": "PresentationDSL specification as a JSON string or dict. Provide either dsl_json or dsl_path.",
                    "anyOf": [{"type": "string"}, {"type": "object"}],
                },
                "dsl_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to a PresentationDSL JSON file. Provide either dsl_path or dsl_json.",
                },
                "run_pre_check": {
                    "type": "boolean",
                    "default": True,
                    "description": "Run Stage A deterministic geometry pre-check before compiling the .pptx.",
                },
                "auto_fix": {
                    "type": "boolean",
                    "default": True,
                    "description": "Automatically patch Stage A geometry violations before compiling.",
                },
                "export_pdf": {
                    "type": "boolean",
                    "default": False,
                    "description": "Also export a vector PDF next to the compiled .pptx using the configured renderer.",
                },
                "export_png": {
                    "type": "boolean",
                    "default": False,
                    "description": "Also render per-slide PNG previews after compilation.",
                },
                "png_dir": {
                    "type": "string",
                    "description": "Optional output directory (within allowed roots) for rendered slide PNGs when export_png is true.",
                },
                "renderer_backend": {
                    "type": "string",
                    "enum": ["auto", "libreoffice", "com"],
                    "default": "auto",
                    "description": "Slide rendering backend used when export_pdf or export_png is true.",
                },
            },
            "required": ["output_path"],
        },
        "handler": compile_presentation,
    },
    {
        "name": "optimize_pptx_template",
        "title": "Optimize Bloated PPTX Template",
        "description": (
            "Shrink a bloated .pptx or .potx template by replacing embedded videos with valid 36-byte ISO/IEC 14496-12 MP4 stubs "
            "and purging unreferenced ppt/media/* files while keeping slide masters and XML relationships intact. "
            "Use strictly for reducing file size; to inspect media bloat without writing files use inventory_pptx_media, "
            "or to fill a template with slide content use hydrate_pptx_template instead. Creates or overwrites output_path within "
            "allowed roots without modifying source_path; returns original/new sizes, saved_pct, and stub counts."
        ),
        "annotations": {
            "title": "Optimize Bloated PPTX Template",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Path (within allowed roots) to the input .pptx/.potx template file to shrink.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Destination path (within allowed roots) for the optimized .pptx/.potx file (source is untouched).",
                },
                "strip_videos": {
                    "type": "boolean",
                    "default": True,
                    "description": "Replace or remove embedded video files inside ppt/media/.",
                },
                "strip_unreferenced": {
                    "type": "boolean",
                    "default": True,
                    "description": "Delete orphaned ppt/media/* files not referenced by any .rels XML part.",
                },
                "video_strategy": {
                    "type": "string",
                    "enum": ["stub", "remove"],
                    "default": "stub",
                    "description": "'stub' replaces videos with a valid 36-byte ISO/IEC 14496-12 MP4 stub (zero repair prompts); 'remove' deletes video entries.",
                },
            },
            "required": ["source_path", "output_path"],
        },
        "handler": optimize_pptx_template,
    },
    {
        "name": "inventory_pptx_media",
        "title": "Inventory PPTX Embedded Media",
        "description": (
            "Scan ppt/media/* inside an existing .pptx or .potx archive to report total file sizes, embedded video payloads, "
            "and unreferenced media assets across .rels files. Use for media bloat diagnostics only; for full slide text, "
            "layouts, placeholders, tables, and charts use inspect_pptx_file, or use optimize_pptx_template to shrink the file. "
            "Read-only with no disk writes."
        ),
        "annotations": {
            "title": "Inventory PPTX Embedded Media",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to an existing .pptx/.potx archive to inspect.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": inventory_pptx_media,
    },
    {
        "name": "render_slides_to_png",
        "title": "Render PPTX Slides to PNG/PDF",
        "description": (
            "Render slides of an existing .pptx file into PNG images and/or a vector PDF using LibreOffice + PyMuPDF "
            "(cross-platform) or Windows PowerPoint COM. Requires LibreOffice (with PyMuPDF for PNGs) or Windows PowerPoint "
            "installed locally. Creates or overwrites output PNG/PDF files within allowed roots without modifying pptx_path; returns backend, pdf_path, and png_paths."
        ),
        "annotations": {
            "title": "Render PPTX Slides to PNG/PDF",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to the source .pptx file to render.",
                },
                "output_dir": {
                    "type": "string",
                    "description": "Destination folder (within allowed roots) for rendered slide PNG images. Defaults to '<pptx_stem>_slides' when pdf_path is omitted.",
                },
                "pdf_path": {
                    "type": "string",
                    "description": "Optional destination file path (within allowed roots) for an exported PDF copy.",
                },
                "backend": {
                    "type": "string",
                    "enum": ["auto", "libreoffice", "com"],
                    "default": "auto",
                    "description": "Rendering backend: 'auto' picks LibreOffice + PyMuPDF or Windows PowerPoint COM.",
                },
                "dpi": {
                    "type": "integer",
                    "default": 150,
                    "minimum": 72,
                    "maximum": 600,
                    "description": "Rasterization DPI used by the LibreOffice + PyMuPDF backend.",
                },
                "width": {
                    "type": "integer",
                    "default": 1920,
                    "minimum": 320,
                    "maximum": 7680,
                    "description": "Output PNG width in pixels for the Windows PowerPoint COM backend.",
                },
                "height": {
                    "type": "integer",
                    "default": 1080,
                    "minimum": 180,
                    "maximum": 4320,
                    "description": "Output PNG height in pixels for the Windows PowerPoint COM backend.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": render_slides_to_png,
    },
    {
        "name": "lint_pptx_file",
        "title": "Lint Any Existing PPTX/POTX File",
        "description": (
            "Audit any existing .pptx or .potx file on disk for OOXML ZIP/XML/dangling-.rels integrity, orphaned/oversized media, "
            "AABB shape collisions, out-of-bounds shapes, safe-margin breaches, Pillow text overflow, font sprawl, tiny text, "
            "and WCAG 2.1 contrast. Use for compiled .pptx/.potx files from any source; to audit a pre-compilation PresentationDSL JSON spec "
            "use audit_deck_geometry, to repair bounds/overflows use fix_pptx_file, or to edit content use edit_pptx_deck. "
            "Read-only; returns score (0-100), grade (A-F), and categorized issues."
        ),
        "annotations": {
            "title": "Lint Any Existing PPTX/POTX File",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to any existing .pptx or .potx file to audit.",
                },
                "margin_in": {
                    "type": "number",
                    "default": 0.35,
                    "minimum": 0.0,
                    "description": "Minimum safe margin from slide edges in inches before flagging SAFE_MARGIN_BREACH.",
                },
                "collision_tolerance_in": {
                    "type": "number",
                    "default": 0.02,
                    "minimum": 0.0,
                    "description": "Minimum AABB overlap in inches required to report SHAPE_COLLISION.",
                },
                "min_font_pt": {
                    "type": "number",
                    "default": 10.0,
                    "minimum": 4.0,
                    "description": "Minimum readable font size in points before warning TINY_FONT.",
                },
                "max_font_families": {
                    "type": "integer",
                    "default": 3,
                    "minimum": 1,
                    "description": "Maximum distinct font families allowed across the deck before warning TOO_MANY_FONTS.",
                },
                "min_contrast_ratio": {
                    "type": "number",
                    "default": 4.5,
                    "minimum": 1.0,
                    "maximum": 21.0,
                    "description": "Minimum WCAG 2.1 contrast ratio for explicit foreground/background color pairs.",
                },
                "use_font_metrics": {
                    "type": "boolean",
                    "default": True,
                    "description": "Use Pillow TrueType glyph metrics for accurate text-frame overflow detection.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": lint_pptx_file,
    },
    {
        "name": "inspect_pptx_file",
        "title": "Inspect PPTX/POTX Structure and Placeholders",
        "description": (
            "Extract complete structured JSON metadata from any existing .pptx or .potx file: slide dimensions, aspect ratio, "
            "slide masters and layouts with exact native placeholder maps (idx, name, type, bounding boxes), discovered {{tag}} tokens, "
            "per-shape coordinates, text, tables, native chart metadata, speaker notes, fonts, theme colors/fonts, and media summary. "
            "Use to read deck contents or discover layout placeholders before calling edit_pptx_deck or hydrate_pptx_template; "
            "for defect scoring use lint_pptx_file instead. Read-only with no disk writes."
        ),
        "annotations": {
            "title": "Inspect PPTX/POTX Structure and Placeholders",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "pptx_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to any existing .pptx or .potx file to inspect.",
                },
            },
            "required": ["pptx_path"],
        },
        "handler": inspect_pptx_file,
    },
    {
        "name": "fix_pptx_file",
        "title": "Repair Existing PPTX Geometry & Overflow",
        "description": (
            "Automatically repair out-of-bounds shapes and overflowing text frames on an existing .pptx/.potx file and write "
            "the repaired deck to output_path. Use specifically for layout/overflow repair; for content edits (replacing text, "
            "updating tables/charts, adding or deleting slides) use edit_pptx_deck, or to patch a PresentationDSL JSON spec use "
            "auto_fix_deck_layout instead. Creates or overwrites output_path within allowed roots without modifying source_path; "
            "returns fixes_applied, fixes_count, and before/after lint scores and grades."
        ),
        "annotations": {
            "title": "Repair Existing PPTX Geometry & Overflow",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to the source .pptx/.potx deck to repair.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Destination path (within allowed roots) for the repaired .pptx file (source is untouched).",
                },
                "fix_overflow": {
                    "type": "boolean",
                    "default": True,
                    "description": "Scale down overflowing text frames and enable word wrapping.",
                },
                "fix_bounds": {
                    "type": "boolean",
                    "default": True,
                    "description": "Clamp shapes extending beyond slide boundaries safely back inside the slide canvas.",
                },
                "min_font_pt": {
                    "type": "number",
                    "default": 9.0,
                    "minimum": 6.0,
                    "description": "Minimum font size floor in points when shrinking overflowing text.",
                },
            },
            "required": ["source_path", "output_path"],
        },
        "handler": fix_pptx_file,
    },
    {
        "name": "compile_markdown_deck",
        "title": "Compile Markdown to PPTX",
        "description": (
            "Compile a structured Markdown presentation (inline string or .md file) directly into a collision-free 16:9 "
            ".pptx deck using zero-coordinate semantic blueprints, curated themes, native editable PowerPoint charts, "
            "inline rich text, speaker notes, and optional corporate template inheritance. Use for fast zero-coordinate authoring; "
            "for exact inch-level coordinates use compile_presentation, or for native corporate placeholder hydration use "
            "hydrate_pptx_template instead. Creates or overwrites output_path within allowed roots; returns success, output_path, slide_count, title, and theme."
        ),
        "annotations": {
            "title": "Compile Markdown to PPTX",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "output_path": {
                    "type": "string",
                    "description": "Destination local .pptx file path (within allowed roots; overwrites if it exists).",
                },
                "markdown_text": {
                    "type": "string",
                    "description": "Raw Markdown deck string separated by '---' slide dividers. Provide either markdown_text or markdown_path.",
                },
                "markdown_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to a Markdown (.md) presentation file. Provide either markdown_path or markdown_text.",
                },
                "theme": {
                    "type": "string",
                    "enum": ["modern_cobalt", "midnight_dark", "emerald_exec", "warm_editorial", "minimal_mono"],
                    "default": "modern_cobalt",
                    "description": "Curated WCAG-AA theme preset name.",
                },
                "auto_fix": {
                    "type": "boolean",
                    "default": True,
                    "description": "Run Stage A deterministic geometry auto-fixing before compiling the .pptx.",
                },
                "template_path": {
                    "type": "string",
                    "description": "Optional corporate .potx or .pptx master template path (within allowed roots) to inherit masters/themes.",
                },
            },
            "required": ["output_path"],
        },
        "handler": compile_markdown_deck,
    },
    {
        "name": "list_layout_blueprints",
        "title": "List 16:9 Layout Blueprints",
        "description": (
            "List all 8 built-in zero-coordinate 16:9 golden-ratio slide blueprints (title_hero, section_divider, "
            "kpi_dashboard, chart_with_takeaways, two_column_comparison, data_table_slide, bento_grid, timeline_roadmap) "
            "with supported content fields and example payloads. Use to discover blueprint options for compile_markdown_deck "
            "or edit_pptx_deck's add_slide op; for color/font tokens use list_themes instead. Read-only with no disk or network side effects."
        ),
        "annotations": {
            "title": "List 16:9 Layout Blueprints",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {},
            "additionalProperties": False,
        },
        "handler": list_layout_blueprints,
    },
    {
        "name": "list_themes",
        "title": "List Curated Design Themes",
        "description": (
            "List all 5 built-in WCAG-AA-verified presentation themes (modern_cobalt, midnight_dark, emerald_exec, "
            "warm_editorial, minimal_mono) with complete background, surface, text, accent color, and typography tokens. "
            "Use to pick a theme preset for compile_markdown_deck or PresentationDSL; for slide layout structures use "
            "list_layout_blueprints instead. Read-only with no disk or network side effects."
        ),
        "annotations": {
            "title": "List Curated Design Themes",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {},
            "additionalProperties": False,
        },
        "handler": list_themes,
    },
    {
        "name": "edit_pptx_deck",
        "title": "Edit Existing PPTX Deck",
        "description": (
            "Apply an atomic batch of content and structural edits to any existing .pptx or .potx file without mutating the source: "
            "formatting-preserving replace_text (slides, tables, notes), set_shape_text, set_notes, update_table_cell, "
            "update_chart_data (live native OOXML chart updates), add_element, add_slide (from a blueprint or master layout), "
            "duplicate_slide (with OOXML relationship remapping), delete_slide, and reorder_slides. Use for modifying an existing deck; "
            "for automatic bounds/overflow repair use fix_pptx_file, or for filling a corporate master template from scratch use "
            "hydrate_pptx_template instead. Creates or overwrites output_path within allowed roots and returns applied operation results plus optional lint_score."
        ),
        "annotations": {
            "title": "Edit Existing PPTX Deck",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "source_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to the existing .pptx or .potx file to modify.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Destination local .pptx file path (within allowed roots; overwrites if it exists; source is untouched).",
                },
                "operations": {
                    "description": (
                        "Ordered list of edit operation dicts (or JSON string / file path). Each item needs 'op' in "
                        "['replace_text', 'set_shape_text', 'set_notes', 'update_table_cell', 'update_chart_data', "
                        "'add_element', 'add_slide', 'duplicate_slide', 'delete_slide', 'reorder_slides']."
                    ),
                    "anyOf": [
                        {"type": "array", "items": {"type": "object"}},
                        {"type": "string"},
                    ],
                },
                "run_lint": {
                    "type": "boolean",
                    "default": True,
                    "description": "Run lint_pptx_file on the saved output deck and include lint_score and lint_grade in the result.",
                },
            },
            "required": ["source_path", "output_path", "operations"],
        },
        "handler": edit_pptx_deck,
    },
    {
        "name": "hydrate_pptx_template",
        "title": "Hydrate Corporate POTX/PPTX Template",
        "description": (
            "Hydrate a corporate .potx or .pptx master template into a finished .pptx presentation while preserving 100% of "
            "slide masters, layouts, brand logos, fonts, and theme colors: transparently normalizes .potx templates in memory, "
            "replaces {{tag}}/<<tag>> placeholders across split XML runs, optionally trims sample slides, and instantiates new "
            "slides from corporate Slide Layouts filling native TITLE/SUBTITLE/BODY/TABLE/CHART/PICTURE placeholders and speaker notes. "
            "Use when filling an existing corporate template (call inspect_pptx_file first to discover layout names and placeholder indices); "
            "for general edits to a finished deck use edit_pptx_deck, or for brand-new Markdown decks use compile_markdown_deck instead. "
            "Creates or overwrites output_path within allowed roots without modifying template_path; returns slide counts, placeholders_filled, tags_replaced, and optional lint_score."
        ),
        "annotations": {
            "title": "Hydrate Corporate POTX/PPTX Template",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": True,
            "openWorldHint": False,
        },
        "inputSchema": {
            "type": "object",
            "properties": {
                "template_path": {
                    "type": "string",
                    "description": "Local file path (within allowed roots) to a corporate .potx or .pptx master template.",
                },
                "output_path": {
                    "type": "string",
                    "description": "Destination local .pptx file path (within allowed roots; overwrites if it exists; template is untouched).",
                },
                "hydration_spec": {
                    "description": (
                        "Hydration specification dict (or JSON string / file path) supporting 'global_tags', "
                        "'keep_existing_slides', 'keep_slide_indices', 'existing_slide_updates', 'slides' "
                        "(each with 'layout'/'layout_index', 'title', 'subtitle', 'body', 'placeholders', 'table', 'chart', 'picture', 'elements', 'notes'), "
                        "and 'core_properties'."
                    ),
                    "anyOf": [{"type": "object"}, {"type": "string"}],
                },
                "run_lint": {
                    "type": "boolean",
                    "default": True,
                    "description": "Run lint_pptx_file on the hydrated output deck and include lint_score and lint_grade in the result.",
                },
            },
            "required": ["template_path", "output_path", "hydration_spec"],
        },
        "handler": hydrate_pptx_template,
    },
]

TOOL_HANDLERS: Dict[str, Callable[..., Dict[str, Any]]] = {
    spec["name"]: spec["handler"] for spec in TOOL_SPECS
}


def _import_mcp_server_class() -> Tuple[Optional[Any], str]:
    """Return (FastMCP/MCPServer class, backend_label) if the official `mcp` SDK is installed."""
    try:
        from mcp.server.fastmcp import FastMCP  # type: ignore[import-not-found]

        return FastMCP, "fastmcp"
    except ImportError:
        pass

    try:
        from mcp.server.mcpserver import MCPServer  # type: ignore[import-not-found]

        return MCPServer, "mcpserver"
    except ImportError:
        return None, "stdlib-jsonrpc"


def create_mcp_server() -> Optional[Any]:
    """Build and return an official MCP SDK server (`FastMCP` or `MCPServer`) if installed."""
    server_cls, _ = _import_mcp_server_class()
    if server_cls is None:
        return None

    tool_annotations_cls: Optional[Any] = None
    try:
        from mcp.types import ToolAnnotations  # type: ignore[import-not-found]

        tool_annotations_cls = ToolAnnotations
    except ImportError:
        pass

    try:
        server = server_cls(
            SERVER_NAME,
            title="PPTX-Pro",
            version=__version__,
            website_url="https://github.com/UxmanX/pptx-pro",
            instructions=SERVER_INSTRUCTIONS,
        )
    except TypeError:
        server = server_cls(SERVER_NAME, instructions=SERVER_INSTRUCTIONS)

    for spec in TOOL_SPECS:
        tool_kwargs: Dict[str, Any] = {
            "name": spec["name"],
            "description": spec["description"],
        }
        if spec.get("title"):
            tool_kwargs["title"] = spec["title"]
        if tool_annotations_cls is not None and spec.get("annotations"):
            tool_kwargs["annotations"] = tool_annotations_cls.model_validate(spec["annotations"])
        try:
            server.tool(**tool_kwargs)(spec["handler"])
        except TypeError:
            tool_kwargs.pop("title", None)
            tool_kwargs.pop("annotations", None)
            server.tool(**tool_kwargs)(spec["handler"])
    return server


def _jsonrpc_result(req_id: Any, result: Any) -> Dict[str, Any]:
    return {"jsonrpc": "2.0", "id": req_id, "result": result}


def _jsonrpc_error(
    req_id: Any,
    code: int,
    message: str,
    data: Optional[Any] = None,
) -> Dict[str, Any]:
    err: Dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        err["data"] = data
    return {"jsonrpc": "2.0", "id": req_id, "error": err}


def handle_jsonrpc_request(request: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """
    Dispatch a single JSON-RPC 2.0 MCP message and return the response dict,
    or None for notifications (requests without an `id`).
    """
    if not isinstance(request, dict):
        return _jsonrpc_error(None, -32600, "Invalid Request: expected a JSON object.")

    req_id = request.get("id")
    is_notification = "id" not in request
    method = request.get("method")
    params = request.get("params") or {}

    if not isinstance(method, str):
        if is_notification:
            return None
        return _jsonrpc_error(req_id, -32600, "Invalid Request: missing string 'method'.")

    if method == "initialize":
        client_version = (
            params.get("protocolVersion") if isinstance(params, dict) else None
        ) or PROTOCOL_VERSION
        return _jsonrpc_result(
            req_id,
            {
                "protocolVersion": client_version,
                "capabilities": {"tools": {"listChanged": False}},
                "serverInfo": {"name": SERVER_NAME, "version": __version__},
                "instructions": SERVER_INSTRUCTIONS,
            },
        )

    if method in ("notifications/initialized", "notifications/cancelled", "initialized"):
        return None

    if method == "ping":
        return None if is_notification else _jsonrpc_result(req_id, {})

    if method == "tools/list":
        tools_payload = [
            {
                "name": spec["name"],
                "title": spec.get("title", spec["name"]),
                "description": spec["description"],
                "inputSchema": spec["inputSchema"],
                "annotations": spec.get("annotations", {}),
            }
            for spec in TOOL_SPECS
        ]
        return None if is_notification else _jsonrpc_result(req_id, {"tools": tools_payload})

    if method == "tools/call":
        if not isinstance(params, dict):
            return _jsonrpc_error(req_id, -32602, "Invalid params: expected an object.")
        tool_name = params.get("name")
        arguments = params.get("arguments") or {}

        if not isinstance(tool_name, str) or tool_name not in TOOL_HANDLERS:
            return _jsonrpc_error(req_id, -32602, f"Unknown tool: {tool_name!r}")
        if not isinstance(arguments, dict):
            return _jsonrpc_error(req_id, -32602, "Tool 'arguments' must be a JSON object.")

        handler = TOOL_HANDLERS[tool_name]
        try:
            result = handler(**arguments)
            payload = {
                "content": [{"type": "text", "text": json.dumps(result, indent=2)}],
                "structuredContent": result,
                "isError": False,
            }
        except Exception as exc:
            err_payload = {
                "success": False,
                "error": str(exc),
                "error_type": type(exc).__name__,
            }
            payload = {
                "content": [{"type": "text", "text": json.dumps(err_payload, indent=2)}],
                "structuredContent": err_payload,
                "isError": True,
            }
        return None if is_notification else _jsonrpc_result(req_id, payload)

    if is_notification:
        return None
    return _jsonrpc_error(req_id, -32601, f"Method not found: {method}")


class StdioJsonRpcServer:
    """
    Zero-dependency pure-Python JSON-RPC 2.0 MCP stdio server.

    Supports both standard MCP newline-delimited JSON messages and LSP-style
    `Content-Length:` framed streams, responding in the matching format.
    """

    def __init__(
        self,
        stdin: Optional[TextIO] = None,
        stdout: Optional[TextIO] = None,
    ) -> None:
        self.stdin: TextIO = stdin if stdin is not None else sys.stdin
        self.stdout: TextIO = stdout if stdout is not None else sys.stdout

    def _read_message(self) -> Tuple[Optional[str], bool]:
        """Read one JSON-RPC message; returns (raw_json_str, used_content_length_framing)."""
        while True:
            line = self.stdin.readline()
            if line == "":
                return None, False
            stripped = line.strip()
            if not stripped:
                continue

            if stripped.lower().startswith("content-length:"):
                try:
                    length = int(stripped.split(":", 1)[1].strip())
                except ValueError:
                    return stripped, False
                while True:
                    hdr = self.stdin.readline()
                    if hdr in ("", "\r\n", "\n"):
                        break
                body = self.stdin.read(length)
                return body, True

            return stripped, False

    def _write_message(
        self,
        payload: Union[Dict[str, Any], List[Dict[str, Any]]],
        content_length: bool,
    ) -> None:
        encoded = json.dumps(payload, separators=(",", ":"))
        if content_length:
            byte_len = len(encoded.encode("utf-8"))
            self.stdout.write(f"Content-Length: {byte_len}\r\n\r\n{encoded}")
        else:
            self.stdout.write(encoded + "\n")
        self.stdout.flush()

    def serve(self) -> None:
        """Process incoming JSON-RPC 2.0 requests until EOF."""
        while True:
            raw, use_cl = self._read_message()
            if raw is None:
                break
            try:
                msg = json.loads(raw)
            except json.JSONDecodeError as exc:
                self._write_message(
                    _jsonrpc_error(None, -32700, f"Parse error: {exc}"),
                    content_length=use_cl,
                )
                continue

            if isinstance(msg, list):
                responses = [
                    resp for item in msg if (resp := handle_jsonrpc_request(item)) is not None
                ]
                if responses:
                    self._write_message(responses, content_length=use_cl)
                continue

            response = handle_jsonrpc_request(msg)
            if response is not None:
                self._write_message(response, content_length=use_cl)


def run_stdio_fallback(
    stdin: Optional[TextIO] = None,
    stdout: Optional[TextIO] = None,
) -> None:
    """Run the built-in pure-Python stdlib JSON-RPC 2.0 stdio server."""
    StdioJsonRpcServer(stdin=stdin, stdout=stdout).serve()


def _build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptx-pro-mcp",
        description="Sandboxed MCP server for pptx-pro (15 tools; FastMCP/MCPServer with stdlib JSON-RPC 2.0 fallback).",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"pptx-pro-mcp {__version__}",
    )
    parser.add_argument(
        "--transport",
        default="stdio",
        choices=["stdio", "sse", "streamable-http"],
        help="MCP transport protocol (default: stdio).",
    )
    parser.add_argument(
        "--allowed-root",
        dest="allowed_roots",
        action="append",
        help=(
            "Allowed filesystem root directory for MCP file access (repeatable; "
            "overrides PPTX_PRO_ALLOWED_ROOTS; pass '*' to explicitly disable sandboxing)."
        ),
    )
    parser.add_argument(
        "--fallback",
        "--stdio-fallback",
        dest="force_fallback",
        action="store_true",
        help="Force the pure-Python stdlib JSON-RPC 2.0 stdio transport.",
    )
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    """Entry point for the `pptx-pro-mcp` console script."""
    args = _build_arg_parser().parse_args(argv)
    if args.allowed_roots:
        set_allowed_roots(args.allowed_roots)

    if not args.force_fallback:
        server = create_mcp_server()
        if server is not None:
            server.run(transport=args.transport)
            return 0
        if args.transport != "stdio":
            sys.stderr.write(
                "Error: non-stdio transports require the optional 'mcp' package "
                "(pip install 'pptx-pro[mcp]').\n"
            )
            return 1

    run_stdio_fallback()
    return 0


if __name__ == "__main__":
    sys.exit(main())
