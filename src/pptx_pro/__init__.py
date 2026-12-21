"""
pptx-pro: Universal .pptx linter, OOXML integrity validator, zero-coordinate semantic
layout blueprints, Markdown-to-PPTX compiler, native editable PowerPoint charts,
AABB geometry collision auditor, closed-loop auto-patcher, MP4-stub template optimizer,
CLI & 13-tool MCP server for AI-safe PowerPoint engineering.
"""

from .auditor import (
    RUBRIC_PROMPT_TEMPLATE,
    EnvironmentGroundedAuditor,
    VisualAuditReport,
    VisualRubricScore,
)
from .compiler import (
    DEFAULT_CHART_PALETTE,
    NATIVE_CHART_TYPE_MAP,
    PresentationCompiler,
    add_kpi_card,
    add_native_chart,
    compile_presentation_dsl,
    embed_matplotlib_fig,
    find_shapes_by_text,
    format_table_cells,
    hex_to_rgb,
    hex_to_rgbcolor,
    parse_rich_text_runs,
    render_chart_to_figure,
    replace_template_tags,
    set_widescreen_16_9,
)
from .dsl import (
    ChartElement,
    ChartSeries,
    ElementDSL,
    ImageElement,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TableElement,
    TemplateTagsElement,
    TextBoxElement,
    ThemeConfig,
    TwoColumnSplitElement,
    export_json_schema,
    parse_element,
)
from .geometry import (
    BoundingBox,
    CollisionViolation,
    DeckGeometryReport,
    DeterministicGeometricAuditor,
    MarginBreachViolation,
    SlideGeometryReport,
    TextOverflowViolation,
    estimate_text_capacity,
    expand_slide_elements,
    find_font_path,
)
from .improver import PresentationImprover, improve_presentation_file
from .layouts import (
    BLUEPRINT_CATALOG,
    build_slide_from_blueprint,
    list_blueprints,
    normalize_blueprint_name,
)
from .linter import (
    EMU_PER_INCH,
    LARGE_VIDEO_THRESHOLD_BYTES,
    LintIssue,
    PptxInspectionReport,
    PptxLintReport,
    ShapeInfo,
    SlideInspection,
    fix_pptx_file,
    inspect_pptx_file,
    lint_pptx_file,
    wcag_contrast_ratio,
)
from .markdown_parser import compile_markdown_deck, parse_markdown_to_dsl
from .patcher import ParametricPatch, apply_patches, auto_resolve_violations
from .renderer import (
    RenderResult,
    detect_available_backends,
    export_deck_via_com,
    find_libreoffice,
    render_presentation,
    render_slides_to_png,
)
from .template_optimizer import (
    MINIMAL_MP4_STUB,
    MediaItem,
    TemplateInventory,
    inventory_template_media,
    optimize_template,
)
from .themes import (
    THEME_PRESETS,
    contrast_ratio,
    ensure_accessible_fg,
    get_theme,
    is_dark_color,
    list_themes,
    normalize_theme_name,
    pick_accessible_text_color,
)

__version__ = "0.2.0"

__all__ = [
    "__version__",
    # DSL
    "PresentationDSL",
    "SlideDSL",
    "PresentationMeta",
    "ThemeConfig",
    "ElementDSL",
    "KPICardElement",
    "KPIRowElement",
    "ChartSeries",
    "ChartElement",
    "TableElement",
    "TextBoxElement",
    "ImageElement",
    "TemplateTagsElement",
    "TwoColumnSplitElement",
    "export_json_schema",
    "parse_element",
    # Themes & Accessibility
    "THEME_PRESETS",
    "get_theme",
    "list_themes",
    "normalize_theme_name",
    "contrast_ratio",
    "is_dark_color",
    "pick_accessible_text_color",
    "ensure_accessible_fg",
    # Semantic Layout Blueprints
    "BLUEPRINT_CATALOG",
    "list_blueprints",
    "build_slide_from_blueprint",
    "normalize_blueprint_name",
    # Markdown-to-PPTX
    "parse_markdown_to_dsl",
    "compile_markdown_deck",
    # Universal Linter & OOXML Integrity
    "EMU_PER_INCH",
    "LARGE_VIDEO_THRESHOLD_BYTES",
    "LintIssue",
    "PptxLintReport",
    "ShapeInfo",
    "SlideInspection",
    "PptxInspectionReport",
    "wcag_contrast_ratio",
    "lint_pptx_file",
    "inspect_pptx_file",
    "fix_pptx_file",
    # Geometry
    "DeterministicGeometricAuditor",
    "BoundingBox",
    "SlideGeometryReport",
    "DeckGeometryReport",
    "CollisionViolation",
    "MarginBreachViolation",
    "TextOverflowViolation",
    "estimate_text_capacity",
    "expand_slide_elements",
    "find_font_path",
    # Patcher
    "ParametricPatch",
    "apply_patches",
    "auto_resolve_violations",
    # Compiler & Primitives
    "DEFAULT_CHART_PALETTE",
    "NATIVE_CHART_TYPE_MAP",
    "PresentationCompiler",
    "compile_presentation_dsl",
    "add_native_chart",
    "parse_rich_text_runs",
    "render_chart_to_figure",
    "add_kpi_card",
    "embed_matplotlib_fig",
    "format_table_cells",
    "replace_template_tags",
    "set_widescreen_16_9",
    "hex_to_rgb",
    "hex_to_rgbcolor",
    "find_shapes_by_text",
    # Renderer
    "RenderResult",
    "detect_available_backends",
    "find_libreoffice",
    "render_presentation",
    "render_slides_to_png",
    "export_deck_via_com",
    # Visual Auditor
    "EnvironmentGroundedAuditor",
    "VisualRubricScore",
    "VisualAuditReport",
    "RUBRIC_PROMPT_TEMPLATE",
    # Template Optimizer
    "MINIMAL_MP4_STUB",
    "MediaItem",
    "TemplateInventory",
    "inventory_template_media",
    "optimize_template",
    # Improver
    "PresentationImprover",
    "improve_presentation_file",
]
