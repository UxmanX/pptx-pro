"""
pptx-pro: Universal .pptx/.potx linter, OOXML integrity validator, surgical existing-deck
editor, corporate .potx master template hydrator, zero-coordinate semantic layout
blueprints, Markdown-to-PPTX compiler, native editable PowerPoint charts, AABB geometry
collision auditor, closed-loop auto-patcher, MP4-stub template optimizer, CLI & sandboxed
15-tool MCP server for AI-safe PowerPoint engineering.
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
from .editor import SUPPORTED_EDIT_OPS, edit_pptx_deck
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
from .hydrator import (
    apply_tag_replacements_to_slide,
    convert_potx_to_pptx_bytes,
    extract_layout_placeholders,
    extract_template_theme_config,
    find_slide_layout,
    hydrate_template,
    inspect_template,
    is_potx_archive,
    open_presentation,
    replace_text_in_slide,
    replace_text_in_text_frame,
    scan_template_tags_in_presentation,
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
from .security import (
    ALLOWED_ROOTS_ENV,
    PathSecurityError,
    describe_sandbox_status,
    get_allowed_roots,
    resolve_safe_path,
    scoped_allowed_roots,
    set_allowed_roots,
    validate_dsl_paths,
    validate_nested_dict_paths,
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

__version__ = "0.3.1"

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
    # Surgical Existing-Deck Editor
    "SUPPORTED_EDIT_OPS",
    "edit_pptx_deck",
    # .potx Loader & Corporate Template Hydrator
    "is_potx_archive",
    "convert_potx_to_pptx_bytes",
    "open_presentation",
    "replace_text_in_text_frame",
    "replace_text_in_slide",
    "apply_tag_replacements_to_slide",
    "scan_template_tags_in_presentation",
    "extract_template_theme_config",
    "extract_layout_placeholders",
    "inspect_template",
    "find_slide_layout",
    "hydrate_template",
    # Path-Traversal Security Sandbox
    "ALLOWED_ROOTS_ENV",
    "PathSecurityError",
    "set_allowed_roots",
    "get_allowed_roots",
    "scoped_allowed_roots",
    "resolve_safe_path",
    "validate_dsl_paths",
    "validate_nested_dict_paths",
    "describe_sandbox_status",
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
