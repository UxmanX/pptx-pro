"""
pptx-pro: Deterministic Python JSON Slide DSL, AABB geometry collision auditor,
auto-patcher, MP4-stub template optimizer, cross-platform renderer, CLI & MCP server
for AI-safe PowerPoint generation.
"""

from .auditor import (
    RUBRIC_PROMPT_TEMPLATE,
    EnvironmentGroundedAuditor,
    VisualAuditReport,
    VisualRubricScore,
)
from .compiler import (
    DEFAULT_CHART_PALETTE,
    PresentationCompiler,
    add_kpi_card,
    compile_presentation_dsl,
    embed_matplotlib_fig,
    find_shapes_by_text,
    format_table_cells,
    hex_to_rgb,
    hex_to_rgbcolor,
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

__version__ = "0.1.0"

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
    "PresentationCompiler",
    "compile_presentation_dsl",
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
