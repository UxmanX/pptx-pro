"""
compiler.py - Presentation Compiler & python-pptx Primitives.

Translates PresentationDSL specifications into widescreen .pptx presentations
with native editable OOXML PowerPoint charts (or 300-DPI Matplotlib figures),
executive KPI cards, styled data tables, rich inline markdown text runs, dark
theme backgrounds, speaker notes, subtle footers/slide numbers, template tag
substitution, and optional cross-platform PDF/PNG rendering.
"""

from __future__ import annotations

import base64
import io
import os
import re
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

import matplotlib
from matplotlib.figure import Figure
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .dsl import (
    ChartElement,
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
    parse_element,
)
from .geometry import DeterministicGeometricAuditor
from .hydrator import open_presentation
from .patcher import auto_resolve_violations
from .renderer import render_presentation
from .themes import (
    ensure_accessible_fg,
    is_dark_color,
    pick_accessible_text_color,
)

DEFAULT_CHART_PALETTE: List[str] = [
    "#2563EB",  # Cobalt Blue
    "#0F172A",  # Deep Slate Navy
    "#0EA5E9",  # Sky Blue
    "#64748B",  # Cool Slate
    "#F59E0B",  # Amber
    "#10B981",  # Emerald
]

NATIVE_CHART_TYPE_MAP: Dict[str, Any] = {
    "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "grouped_bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "stacked_bar": XL_CHART_TYPE.COLUMN_STACKED,
    "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "donut": XL_CHART_TYPE.DOUGHNUT,
}

# Inline markdown tokens: ***bold+italic***, **bold**, *italic*, `code`
_INLINE_MD_PATTERN = re.compile(
    r"(\*\*\*[^*\n]+?\*\*\*|\*\*[^*\n]+?\*\*|\*[^*\n]+?\*|`[^`\n]+?`)"
)
_NESTED_BULLET_PATTERN = re.compile(r"^(\s{2,})[-*]\s+(.*)$")
_TOP_BULLET_PATTERN = re.compile(r"^[-*]\s+(.*)$")


def hex_to_rgb(hex_str: str) -> Tuple[int, int, int]:
    """Convert a 6-digit hex color string (e.g. '#2563EB') to an (R, G, B) tuple."""
    cleaned = hex_str.lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color: {hex_str!r}")
    return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def hex_to_rgbcolor(hex_str: str) -> RGBColor:
    """Convert a 6-digit hex color string into a python-pptx RGBColor."""
    r, g, b = hex_to_rgb(hex_str)
    return RGBColor(r, g, b)


def set_widescreen_16_9(prs: Presentation) -> None:
    """Configure presentation canvas to standard 16:9 widescreen (13.333\" x 7.5\")."""
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)


def parse_rich_text_runs(text: str) -> List[Tuple[str, bool, bool, bool]]:
    """
    Parse inline markdown into a list of (segment_text, is_bold, is_italic, is_code) tuples.

    Supports `***bold italic***`, `**bold**`, `*italic*`, and `` `code` `` without
    leaking delimiter tokens onto slides.
    """
    if not text:
        return [("", False, False, False)]

    runs: List[Tuple[str, bool, bool, bool]] = []
    pos = 0
    for match in _INLINE_MD_PATTERN.finditer(text):
        start, end = match.span()
        if start > pos:
            runs.append((text[pos:start], False, False, False))

        token = match.group(0)
        if token.startswith("***") and token.endswith("***") and len(token) > 6:
            runs.append((token[3:-3], True, True, False))
        elif token.startswith("**") and token.endswith("**") and len(token) > 4:
            runs.append((token[2:-2], True, False, False))
        elif token.startswith("*") and token.endswith("*") and len(token) > 2:
            runs.append((token[1:-1], False, True, False))
        elif token.startswith("`") and token.endswith("`") and len(token) > 2:
            runs.append((token[1:-1], False, False, True))
        else:
            runs.append((token, False, False, False))
        pos = end

    if pos < len(text):
        runs.append((text[pos:], False, False, False))

    return runs or [(text, False, False, False)]


def _populate_paragraph(
    paragraph: Any,
    raw_text: str,
    *,
    align: Any,
    font_size_pt: float,
    base_bold: bool,
    base_italic: bool,
    color_hex: str,
    font_name: str,
    rich_text: bool = True,
    code_color_hex: Optional[str] = None,
    prefix: str = "",
) -> None:
    """Populate a python-pptx paragraph with plain or inline-markdown formatted runs."""
    paragraph.alignment = align
    text = raw_text
    level = 0

    if rich_text and not prefix:
        nested = _NESTED_BULLET_PATTERN.match(text)
        if nested:
            level = 1
            prefix = "    \u25E6  "
            text = nested.group(2)
        else:
            top_b = _TOP_BULLET_PATTERN.match(text)
            if top_b:
                prefix = "\u2022  "
                text = top_b.group(1)

    paragraph.level = level

    if not rich_text:
        full = f"{prefix}{text}" if prefix else text
        run = paragraph.add_run()
        run.text = full
        run.font.size = Pt(font_size_pt)
        run.font.bold = base_bold
        run.font.italic = base_italic
        run.font.color.rgb = hex_to_rgbcolor(color_hex)
        run.font.name = font_name
        return

    if prefix:
        p_run = paragraph.add_run()
        p_run.text = prefix
        p_run.font.size = Pt(font_size_pt)
        p_run.font.bold = base_bold
        p_run.font.italic = base_italic
        p_run.font.color.rgb = hex_to_rgbcolor(color_hex)
        p_run.font.name = font_name

    segments = parse_rich_text_runs(text)
    for seg_text, is_bold, is_italic, is_code in segments:
        if not seg_text and len(segments) > 1:
            continue
        run = paragraph.add_run()
        run.text = seg_text
        run.font.size = Pt(max(10.0, font_size_pt - 0.5) if is_code else font_size_pt)
        run.font.bold = base_bold or is_bold
        run.font.italic = base_italic or is_italic
        run.font.name = "Consolas" if is_code else font_name
        run.font.color.rgb = hex_to_rgbcolor(
            code_color_hex if (is_code and code_color_hex) else color_hex
        )


def add_kpi_card(
    slide: Any,
    left: Any,
    top: Any,
    width: Any,
    height: Any,
    title: str,
    value: str,
    subtitle: str = "",
    accent_color_hex: str = "#2563EB",
    bg_color_hex: str = "#F8FAFC",
    border_color_hex: str = "#E2E8F0",
    font_family: str = "Segoe UI",
    title_color_hex: str = "#64748B",
    value_color_hex: str = "#0F172A",
    subtitle_color_hex: str = "#64748B",
) -> Any:
    """Add an executive KPI card with a flush top accent bar, headline metric, and subtitle."""
    bar_h = Inches(0.07)
    body_top = top + bar_h
    body_h = max(Inches(0.4), height - bar_h)

    # Flush top accent bar (zero geometric overlap with card body)
    accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, bar_h)
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = hex_to_rgbcolor(accent_color_hex)
    accent_bar.line.fill.background()

    # Card body carrying the text frame directly (zero overlapping inner textbox)
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, body_top, width, body_h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgbcolor(bg_color_hex)
    shape.line.color.rgb = hex_to_rgbcolor(border_color_hex)
    shape.line.width = Pt(1)

    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.09)
    tf.margin_bottom = Inches(0.06)

    safe_title_fg = ensure_accessible_fg(title_color_hex, bg_color_hex)
    safe_value_fg = ensure_accessible_fg(value_color_hex, bg_color_hex)
    safe_sub_fg = ensure_accessible_fg(subtitle_color_hex, bg_color_hex)

    p_title = tf.paragraphs[0]
    p_title.alignment = PP_ALIGN.LEFT
    p_title.text = title.upper()
    p_title.font.size = Pt(10)
    p_title.font.bold = True
    p_title.font.color.rgb = hex_to_rgbcolor(safe_title_fg)
    p_title.font.name = font_family

    val_pt = 20 if (height < Inches(1.2) or len(value) > 10) else 22
    p_val = tf.add_paragraph()
    p_val.alignment = PP_ALIGN.LEFT
    p_val.text = value
    p_val.font.size = Pt(val_pt)
    p_val.font.bold = True
    p_val.font.color.rgb = hex_to_rgbcolor(safe_value_fg)
    p_val.font.name = font_family
    p_val.space_before = Pt(3)

    if subtitle:
        p_sub = tf.add_paragraph()
        p_sub.alignment = PP_ALIGN.LEFT
        p_sub.text = subtitle
        p_sub.font.size = Pt(10)
        p_sub.font.color.rgb = hex_to_rgbcolor(safe_sub_fg)
        p_sub.font.name = font_family
        p_sub.space_before = Pt(2)

    return shape


def embed_matplotlib_fig(
    slide: Any,
    fig: Figure,
    left: Any,
    top: Any,
    width: Optional[Any] = None,
    height: Optional[Any] = None,
    dpi: int = 300,
) -> Any:
    """Embed a Matplotlib Figure into a slide via an in-memory PNG stream and close it."""
    import matplotlib.pyplot as plt

    img_stream = io.BytesIO()
    fig.savefig(
        img_stream,
        format="png",
        dpi=dpi,
        bbox_inches="tight",
        facecolor=fig.get_facecolor(),
        edgecolor="none",
    )
    img_stream.seek(0)
    plt.close(fig)

    if width is not None and height is not None:
        return slide.shapes.add_picture(img_stream, left, top, width=width, height=height)
    if width is not None:
        return slide.shapes.add_picture(img_stream, left, top, width=width)
    if height is not None:
        return slide.shapes.add_picture(img_stream, left, top, height=height)
    return slide.shapes.add_picture(img_stream, left, top)


def format_table_cells(
    table: Any,
    header_bg_hex: str = "#2563EB",
    header_fg_hex: str = "#FFFFFF",
    alt_row_bg_hex: str = "#F8FAFC",
    base_row_bg_hex: str = "#FFFFFF",
    text_color_hex: str = "#0F172A",
    highlight_red_hex: str = "#DC2626",
    is_chronic_fn: Optional[Callable[[str, int, int], bool]] = None,
    font_family: str = "Segoe UI",
) -> None:
    """Apply executive styling to a python-pptx Table with optional alert highlights."""
    rows = len(table.rows)
    cols = len(table.columns)

    safe_hdr_fg = ensure_accessible_fg(header_fg_hex, header_bg_hex)
    for c_idx in range(cols):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = hex_to_rgbcolor(header_bg_hex)
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.color.rgb = hex_to_rgbcolor(safe_hdr_fg)
            p.font.name = font_family
            p.font.size = Pt(11)

    for r_idx in range(1, rows):
        row_bg = alt_row_bg_hex if r_idx % 2 == 1 else base_row_bg_hex
        safe_row_fg = ensure_accessible_fg(text_color_hex, row_bg)
        safe_alert_fg = ensure_accessible_fg(highlight_red_hex, row_bg)
        for c_idx in range(cols):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = hex_to_rgbcolor(row_bg)

            cell_text = cell.text.strip()
            is_alert = is_chronic_fn(cell_text, r_idx, c_idx) if is_chronic_fn else False

            for p in cell.text_frame.paragraphs:
                p.font.name = font_family
                p.font.size = Pt(10)
                if is_alert:
                    p.font.bold = True
                    p.font.color.rgb = hex_to_rgbcolor(safe_alert_fg)
                else:
                    p.font.color.rgb = hex_to_rgbcolor(safe_row_fg)


def replace_template_tags(slide: Any, replacements: Dict[str, Any]) -> int:
    """Replace placeholder tags (e.g. '{{TITLE}}') across text boxes and tables."""

    def _replace_in_paragraph(p: Any, tag: str, val: Any) -> int:
        local_count = 0
        tag_found = False
        for run in p.runs:
            if tag in run.text:
                run.text = run.text.replace(tag, str(val))
                local_count += 1
                tag_found = True
        if not tag_found and tag in p.text:
            new_text = p.text.replace(tag, str(val))
            if p.runs:
                p.runs[0].text = new_text
                for r in p.runs[1:]:
                    r.text = ""
            else:
                p.text = new_text
            local_count += 1
        return local_count

    count = 0
    for shape in slide.shapes:
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                for tag, val in replacements.items():
                    if tag in p.text:
                        count += _replace_in_paragraph(p, tag, val)

        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        for tag, val in replacements.items():
                            if tag in p.text:
                                count += _replace_in_paragraph(p, tag, val)

    return count


def find_shapes_by_text(slide: Any, query: str) -> List[Any]:
    """Find and return all shapes on a slide whose text matches `query` (case-insensitive)."""
    q_low = query.lower()
    matched: List[Any] = []
    for shape in slide.shapes:
        if shape.has_text_frame and q_low in shape.text_frame.text.lower():
            matched.append(shape)
        elif shape.has_table:
            found = False
            for row in shape.table.rows:
                for cell in row.cells:
                    if q_low in cell.text_frame.text.lower():
                        matched.append(shape)
                        found = True
                        break
                if found:
                    break
    return matched


def _series_fields(series_item: Any) -> Tuple[str, List[float], Optional[str]]:
    if isinstance(series_item, dict):
        return (
            str(series_item.get("name", "")),
            list(series_item.get("values", [])),
            series_item.get("color"),
        )
    return (
        str(getattr(series_item, "name", "")),
        list(getattr(series_item, "values", [])),
        getattr(series_item, "color", None),
    )


def _resolve_chart_palette(chart_elem: ChartElement, theme: Optional[ThemeConfig]) -> List[str]:
    if chart_elem.palette:
        return list(chart_elem.palette)
    if theme is not None:
        return [
            theme.primary_color,
            theme.accent_color,
            theme.highlight_green_color,
            theme.highlight_amber_color,
            theme.secondary_color,
            theme.text_secondary_color,
        ]
    return list(DEFAULT_CHART_PALETTE)


def add_native_chart(
    slide: Any,
    chart_elem: ChartElement,
    theme: Optional[ThemeConfig] = None,
) -> Optional[Any]:
    """
    Render a native editable PowerPoint OOXML chart via python-pptx.

    Returns the created GraphicFrame shape, or None if the chart type or data
    cannot be natively constructed (signaling graceful Matplotlib fallback).
    """
    c_type = chart_elem.chart_type.lower()
    xl_type = NATIVE_CHART_TYPE_MAP.get(c_type)
    if xl_type is None or not chart_elem.series:
        return None

    active_theme = theme or ThemeConfig()
    palette = _resolve_chart_palette(chart_elem, active_theme)

    max_len = max((len(_series_fields(s)[1]) for s in chart_elem.series), default=0)
    if max_len == 0:
        return None

    categories = list(chart_elem.categories)
    if not categories:
        categories = [f"Category {i + 1}" for i in range(max_len)]
    elif len(categories) < max_len:
        categories.extend(f"Item {i + 1}" for i in range(len(categories), max_len))

    chart_data = CategoryChartData()
    chart_data.categories = categories

    series_to_plot = chart_elem.series[:1] if c_type in ("pie", "donut") else chart_elem.series
    has_fractional = False
    for s_idx, s in enumerate(series_to_plot):
        s_name, vals, _s_color = _series_fields(s)
        padded = [float(v) for v in vals[: len(categories)]]
        if len(padded) < len(categories):
            padded.extend([0.0] * (len(categories) - len(padded)))
        if any(abs(v - round(v)) > 1e-6 for v in padded):
            has_fractional = True
        chart_data.add_series(s_name or f"Series {s_idx + 1}", padded)

    chart_shape = slide.shapes.add_chart(
        xl_type,
        Inches(chart_elem.left),
        Inches(chart_elem.top),
        Inches(chart_elem.width),
        Inches(chart_elem.height),
        chart_data,
    )
    chart = chart_shape.chart

    text_primary_rgb = hex_to_rgbcolor(active_theme.text_primary_color)
    text_secondary_rgb = hex_to_rgbcolor(active_theme.text_secondary_color)
    grid_rgb = hex_to_rgbcolor(active_theme.card_border_color)

    chart.font.name = active_theme.font_body
    chart.font.size = Pt(10)
    chart.font.color.rgb = text_primary_rgb

    if chart_elem.chart_title:
        chart.has_title = True
        title_tf = chart.chart_title.text_frame
        title_tf.text = chart_elem.chart_title
        for p in title_tf.paragraphs:
            p.font.name = active_theme.font_title
            p.font.size = Pt(12)
            p.font.bold = True
            p.font.color.rgb = text_primary_rgb
    else:
        chart.has_title = False

    plot = chart.plots[0]

    # Apply theme palette to series / pie slices
    if c_type in ("pie", "donut"):
        for p_idx, point in enumerate(plot.series[0].points):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = hex_to_rgbcolor(palette[p_idx % len(palette)])
    elif c_type == "line":
        for s_idx, series_obj in enumerate(plot.series):
            _, _, s_color = _series_fields(series_to_plot[s_idx])
            rgb = hex_to_rgbcolor(s_color or palette[s_idx % len(palette)])
            series_obj.format.line.color.rgb = rgb
            series_obj.format.line.width = Pt(2.5)
            series_obj.smooth = False
            series_obj.marker.style = XL_MARKER_STYLE.CIRCLE
            series_obj.marker.size = 7
            series_obj.marker.format.fill.solid()
            series_obj.marker.format.fill.fore_color.rgb = rgb
            series_obj.marker.format.line.color.rgb = rgb
    else:
        for s_idx, series_obj in enumerate(plot.series):
            _, _, s_color = _series_fields(series_to_plot[s_idx])
            rgb = hex_to_rgbcolor(s_color or palette[s_idx % len(palette)])
            series_obj.format.fill.solid()
            series_obj.format.fill.fore_color.rgb = rgb
            series_obj.format.line.fill.background()

    # Clean data labels
    plot.has_data_labels = bool(chart_elem.show_values)
    if chart_elem.show_values:
        dl = plot.data_labels
        dl.font.name = active_theme.font_body
        dl.font.size = Pt(10)
        dl.font.bold = True
        dl.font.color.rgb = text_primary_rgb
        if c_type in ("pie", "donut"):
            dl.show_percentage = True
            dl.show_value = False
            dl.show_category_name = False
        else:
            dl.number_format = "#,##0.0" if has_fractional else "#,##0"
            if c_type in ("bar", "column", "grouped_bar", "horizontal_bar"):
                dl.position = XL_LABEL_POSITION.OUTSIDE_END
            elif c_type == "line":
                dl.position = XL_LABEL_POSITION.ABOVE

    # Legend positioning
    want_legend = chart_elem.show_legend and (
        len(series_to_plot) > 1 or c_type in ("pie", "donut")
    )
    chart.has_legend = want_legend
    if want_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = active_theme.font_body
        chart.legend.font.size = Pt(10)
        chart.legend.font.color.rgb = text_secondary_rgb

    # Axes styling (non-radial charts only)
    if c_type not in ("pie", "donut"):
        cat_axis = chart.category_axis
        cat_axis.has_major_gridlines = False
        cat_axis.tick_labels.font.name = active_theme.font_body
        cat_axis.tick_labels.font.size = Pt(10)
        cat_axis.tick_labels.font.color.rgb = text_secondary_rgb
        cat_axis.format.line.color.rgb = grid_rgb
        if chart_elem.xlabel:
            cat_axis.has_title = True
            cat_axis.axis_title.text_frame.text = chart_elem.xlabel
            for p in cat_axis.axis_title.text_frame.paragraphs:
                p.font.name = active_theme.font_body
                p.font.size = Pt(10)
                p.font.color.rgb = text_secondary_rgb

        val_axis = chart.value_axis
        val_axis.has_major_gridlines = True
        val_axis.major_gridlines.format.line.color.rgb = grid_rgb
        val_axis.major_gridlines.format.line.width = Pt(0.75)
        val_axis.tick_labels.font.name = active_theme.font_body
        val_axis.tick_labels.font.size = Pt(10)
        val_axis.tick_labels.font.color.rgb = text_secondary_rgb
        val_axis.format.line.color.rgb = grid_rgb
        if chart_elem.ylabel:
            val_axis.has_title = True
            val_axis.axis_title.text_frame.text = chart_elem.ylabel
            for p in val_axis.axis_title.text_frame.paragraphs:
                p.font.name = active_theme.font_body
                p.font.size = Pt(10)
                p.font.color.rgb = text_secondary_rgb

    return chart_shape


def render_chart_to_figure(
    chart_elem: ChartElement,
    theme: Optional[ThemeConfig] = None,
) -> Figure:
    """Render an executive Matplotlib Figure from a ChartElement specification."""
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    active_theme = theme or ThemeConfig()
    palette = _resolve_chart_palette(chart_elem, active_theme)

    bg_hex = active_theme.background_color
    text_pri = active_theme.text_primary_color
    text_sec = active_theme.text_secondary_color
    spine_hex = active_theme.card_border_color
    grid_hex = "#1E293B" if is_dark_color(bg_hex) else "#F1F5F9"

    c_type = chart_elem.chart_type.lower()
    fig_w = max(4.0, float(chart_elem.width))
    fig_h = max(3.0, float(chart_elem.height))
    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=chart_elem.dpi)
    fig.patch.set_facecolor(bg_hex)
    ax.set_facecolor(bg_hex)

    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    for spine in ("left", "bottom"):
        ax.spines[spine].set_color(spine_hex)
        ax.spines[spine].set_linewidth(1.0)
    ax.tick_params(colors=text_sec)
    ax.grid(axis="y", color=grid_hex, linestyle="--", linewidth=0.8, zorder=0)

    cats = chart_elem.categories
    series = chart_elem.series

    if c_type in ("bar", "column", "grouped_bar"):
        x = list(range(len(cats)))
        num_series = max(1, len(series))
        bar_width = 0.8 / num_series

        for s_idx, s in enumerate(series):
            s_name, vals, s_color = _series_fields(s)
            color = s_color or palette[s_idx % len(palette)]
            offset = (s_idx - (num_series - 1) / 2) * bar_width
            x_pos = [i + offset for i in x[: len(vals)]]
            bars = ax.bar(
                x_pos,
                vals,
                width=bar_width,
                color=color,
                label=s_name or f"Series {s_idx + 1}",
                zorder=3,
            )

            if chart_elem.show_values:
                for bar in bars:
                    h = bar.get_height()
                    if h != 0:
                        ax.annotate(
                            f"{h:,.0f}" if abs(h) >= 10 else f"{h:,.1f}",
                            xy=(bar.get_x() + bar.get_width() / 2, h),
                            xytext=(0, 3),
                            textcoords="offset points",
                            ha="center",
                            va="bottom",
                            fontsize=9,
                            fontweight="bold",
                            color=text_pri,
                        )
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontsize=10, color=text_pri)

    elif c_type == "stacked_bar":
        x = list(range(len(cats)))
        bottom = [0.0] * len(cats)
        for s_idx, s in enumerate(series):
            s_name, vals, s_color = _series_fields(s)
            color = s_color or palette[s_idx % len(palette)]
            bars = ax.bar(
                x[: len(vals)],
                vals,
                bottom=bottom[: len(vals)],
                color=color,
                label=s_name or f"Series {s_idx + 1}",
                zorder=3,
            )
            bottom = [b + v for b, v in zip(bottom, vals)]
            if chart_elem.show_values:
                lbl_color = pick_accessible_text_color(color)
                for bar in bars:
                    h = bar.get_height()
                    if h != 0:
                        ax.annotate(
                            f"{h:,.0f}" if abs(h) >= 10 else f"{h:,.1f}",
                            xy=(bar.get_x() + bar.get_width() / 2, bar.get_y() + h / 2),
                            ha="center",
                            va="center",
                            fontsize=8.5,
                            fontweight="bold",
                            color=lbl_color,
                        )
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontsize=10, color=text_pri)

    elif c_type == "horizontal_bar":
        ax.grid(axis="x", color=grid_hex, linestyle="--", linewidth=0.8, zorder=0)
        ax.grid(axis="y", visible=False)
        y = list(range(len(cats)))
        if series:
            _s_name, vals, s_color = _series_fields(series[0])
            color = s_color or palette[0]
            bars = ax.barh(y[: len(vals)], vals, height=0.6, color=color, zorder=3)
            if chart_elem.show_values:
                for bar in bars:
                    w = bar.get_width()
                    ax.annotate(
                        f" {w:,.0f}" if abs(w) >= 10 else f" {w:,.1f}",
                        xy=(w, bar.get_y() + bar.get_height() / 2),
                        xytext=(3, 0),
                        textcoords="offset points",
                        ha="left",
                        va="center",
                        fontsize=9,
                        fontweight="bold",
                        color=text_pri,
                    )
        ax.set_yticks(y)
        ax.set_yticklabels(cats, fontsize=10, color=text_pri)
        ax.invert_yaxis()

    elif c_type == "line":
        x = list(range(len(cats)))
        for s_idx, s in enumerate(series):
            s_name, vals, s_color = _series_fields(s)
            color = s_color or palette[s_idx % len(palette)]
            xs = x[: len(vals)]
            ax.plot(
                xs,
                vals,
                color=color,
                linewidth=2.5,
                marker="o",
                markersize=6,
                label=s_name or f"Series {s_idx + 1}",
                zorder=3,
            )
            if chart_elem.show_values:
                for xi, v in zip(xs, vals):
                    ax.annotate(
                        f"{v:,.0f}" if abs(v) >= 10 else f"{v:,.1f}",
                        xy=(xi, v),
                        xytext=(0, 6),
                        textcoords="offset points",
                        ha="center",
                        fontsize=8.5,
                        fontweight="bold",
                        color=text_pri,
                    )
        ax.set_xticks(x)
        ax.set_xticklabels(cats, fontsize=10, color=text_pri)

    elif c_type in ("pie", "donut"):
        ax.grid(False)
        ax.axis("equal")
        for spine in ax.spines.values():
            spine.set_visible(False)
        if series:
            _s_name, vals, _s_color = _series_fields(series[0])
            wedgeprops = (
                {"width": 0.4, "edgecolor": bg_hex, "linewidth": 2}
                if c_type == "donut"
                else {"edgecolor": bg_hex, "linewidth": 2}
            )
            slice_colors = [palette[i % len(palette)] for i in range(len(vals))]
            ax.pie(
                vals,
                labels=cats if len(cats) == len(vals) else None,
                autopct="%1.1f%%",
                startangle=90,
                colors=slice_colors,
                wedgeprops=wedgeprops,
                textprops={"fontsize": 9, "color": text_pri, "weight": "bold"},
            )

    if chart_elem.chart_title:
        ax.set_title(
            chart_elem.chart_title,
            fontsize=12,
            fontweight="bold",
            color=text_pri,
            pad=12,
            loc="left",
        )
    if chart_elem.xlabel:
        ax.set_xlabel(chart_elem.xlabel, fontsize=10, color=text_sec, labelpad=8)
    if chart_elem.ylabel:
        ax.set_ylabel(chart_elem.ylabel, fontsize=10, color=text_sec, labelpad=8)
    if chart_elem.show_legend and len(series) > 1 and c_type not in ("pie", "donut"):
        handles, _labels = ax.get_legend_handles_labels()
        if handles:
            leg = ax.legend(
                frameon=True,
                facecolor=active_theme.card_bg_color,
                edgecolor=active_theme.card_border_color,
                fontsize=9,
                loc="upper right",
            )
            for text_item in leg.get_texts():
                text_item.set_color(text_pri)

    fig.tight_layout()
    return fig


class PresentationCompiler:
    """Compiles a PresentationDSL specification into a native .pptx file."""

    def __init__(self, dsl: PresentationDSL):
        self.dsl = dsl

    def compile(
        self,
        output_path: str,
        run_pre_check: bool = True,
        auto_fix: bool = True,
    ) -> Tuple[bool, str]:
        """Compile the presentation DSL to `output_path`, returning (success, message)."""
        deck_dsl = self.dsl

        if run_pre_check:
            auditor = DeterministicGeometricAuditor()
            report = auditor.audit_presentation(deck_dsl)
            if not report.is_valid:
                if auto_fix:
                    deck_dsl, _applied_fixes, is_now_valid = auto_resolve_violations(deck_dsl)
                    if not is_now_valid:
                        post = auditor.audit_presentation(deck_dsl)
                        return (
                            False,
                            f"Geometric pre-check failed with {len(post.all_suggested_patches)} unresolved violation(s).",
                        )
                else:
                    return (
                        False,
                        f"Geometric pre-check failed: {len(report.all_suggested_patches)} layout violation(s) detected.",
                    )

        meta = deck_dsl.meta
        if meta.template_path and os.path.exists(meta.template_path):
            prs = open_presentation(meta.template_path)
        else:
            prs = Presentation()
            prs.slide_width = Inches(meta.slide_width)
            prs.slide_height = Inches(meta.slide_height)

        if meta.title:
            prs.core_properties.title = meta.title
        if meta.author:
            prs.core_properties.author = meta.author
        if meta.subtitle:
            prs.core_properties.subject = meta.subtitle

        blank_layout = (
            prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
        )

        total_slides = len(deck_dsl.slides)
        for slide_idx, slide_dsl in enumerate(deck_dsl.slides, start=1):
            is_template_slide = (
                slide_dsl.template_slide_idx is not None
                and slide_dsl.template_slide_idx < len(prs.slides)
            )
            if is_template_slide:
                assert slide_dsl.template_slide_idx is not None
                slide = prs.slides[slide_dsl.template_slide_idx]
            else:
                slide = prs.slides.add_slide(blank_layout)

            self._apply_slide_background(slide, slide_dsl, meta, is_template_slide)
            self._render_slide_headers(slide, slide_dsl, meta)

            sorted_elements = sorted(
                slide_dsl.elements, key=lambda e: getattr(e, "z_index", 0)
            )
            for elem in sorted_elements:
                self._render_element(slide, elem, meta, slide_dsl)

            self._render_slide_footer(
                slide, slide_dsl, meta, slide_idx, total_slides, is_template_slide
            )

            if slide_dsl.notes:
                notes_frame = slide.notes_slide.notes_text_frame
                if notes_frame is not None:
                    notes_frame.text = slide_dsl.notes.strip()

        abs_out = os.path.abspath(output_path)
        os.makedirs(os.path.dirname(abs_out), exist_ok=True)
        prs.save(abs_out)
        return True, f"Successfully compiled {len(deck_dsl.slides)} slides to {abs_out}"

    def _apply_slide_background(
        self,
        slide: Any,
        slide_dsl: SlideDSL,
        meta: PresentationMeta,
        is_template_slide: bool,
    ) -> None:
        """Apply explicit slide background or theme canvas color cleanly."""
        if is_template_slide and not slide_dsl.background_color:
            return
        bg_hex = slide_dsl.background_color or meta.theme.background_color
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = hex_to_rgbcolor(bg_hex)

    def _render_slide_headers(
        self, slide: Any, slide_dsl: SlideDSL, meta: PresentationMeta
    ) -> None:
        """Render optional category label, slide title, and subtitle."""
        theme = meta.theme
        slide_bg = slide_dsl.background_color or theme.background_color
        header_left = 0.65
        header_width = max(4.0, meta.slide_width - 1.30)

        cat_fg = ensure_accessible_fg(theme.primary_color, slide_bg)
        title_fg = ensure_accessible_fg(theme.text_primary_color, slide_bg)
        sub_fg = ensure_accessible_fg(theme.text_secondary_color, slide_bg)

        if slide_dsl.category:
            cat_box = slide.shapes.add_textbox(
                Inches(header_left), Inches(0.38), Inches(header_width), Inches(0.25)
            )
            tf = cat_box.text_frame
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = slide_dsl.category.upper()
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = hex_to_rgbcolor(cat_fg)
            p.font.name = theme.font_title

        if slide_dsl.title:
            t_top = Inches(0.64) if slide_dsl.category else Inches(0.46)
            t_box = slide.shapes.add_textbox(
                Inches(header_left), t_top, Inches(header_width), Inches(0.46)
            )
            tf = t_box.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = slide_dsl.title
            p.font.size = Pt(20)
            p.font.bold = True
            p.font.color.rgb = hex_to_rgbcolor(title_fg)
            p.font.name = theme.font_title

        if slide_dsl.subtitle:
            s_top = Inches(1.13) if slide_dsl.category else Inches(0.98)
            s_box = slide.shapes.add_textbox(
                Inches(header_left), s_top, Inches(header_width), Inches(0.32)
            )
            tf = s_box.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = slide_dsl.subtitle
            p.font.size = Pt(11)
            p.font.color.rgb = hex_to_rgbcolor(sub_fg)
            p.font.name = theme.font_body

    def _render_slide_footer(
        self,
        slide: Any,
        slide_dsl: SlideDSL,
        meta: PresentationMeta,
        slide_idx: int,
        total_slides: int,
        is_template_slide: bool,
    ) -> None:
        """Render non-intrusive bottom footer text and/or slide number outside safe content zone."""
        if is_template_slide and not slide_dsl.footer:
            return

        theme = meta.theme
        slide_bg = slide_dsl.background_color or theme.background_color
        muted_fg = ensure_accessible_fg(theme.text_secondary_color, slide_bg)

        footer_top = max(0.5, meta.slide_height - 0.58)  # 6.92" on 7.5" canvas (bottom=7.14 <= 7.15)
        footer_h = 0.22

        if slide_dsl.footer:
            f_width = max(3.0, meta.slide_width - 2.30)
            f_box = slide.shapes.add_textbox(
                Inches(0.65), Inches(footer_top), Inches(f_width), Inches(footer_h)
            )
            tf = f_box.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = slide_dsl.footer
            p.alignment = PP_ALIGN.LEFT
            p.font.size = Pt(10)
            p.font.color.rgb = hex_to_rgbcolor(muted_fg)
            p.font.name = theme.font_body

        if slide_dsl.show_slide_number and not is_template_slide:
            num_w = 0.85
            num_left = max(0.65, meta.slide_width - 0.65 - num_w)
            n_box = slide.shapes.add_textbox(
                Inches(num_left), Inches(footer_top), Inches(num_w), Inches(footer_h)
            )
            tf = n_box.text_frame
            tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.text = f"{slide_idx} / {total_slides}"
            p.alignment = PP_ALIGN.RIGHT
            p.font.size = Pt(10)
            p.font.color.rgb = hex_to_rgbcolor(muted_fg)
            p.font.name = theme.font_body

    def _render_element(
        self,
        slide: Any,
        elem: ElementDSL,
        meta: PresentationMeta,
        slide_dsl: Optional[SlideDSL] = None,
    ) -> None:
        """Dispatch a DSL element to its python-pptx rendering implementation."""
        theme = meta.theme
        slide_bg = (slide_dsl.background_color if slide_dsl else None) or theme.background_color

        if isinstance(elem, KPICardElement):
            card_bg = elem.bg_color or theme.card_bg_color
            add_kpi_card(
                slide=slide,
                left=Inches(elem.left),
                top=Inches(elem.top),
                width=Inches(elem.width),
                height=Inches(elem.height),
                title=elem.title,
                value=elem.value,
                subtitle=elem.subtitle,
                accent_color_hex=elem.accent_color or theme.accent_color,
                bg_color_hex=card_bg,
                border_color_hex=elem.border_color or theme.card_border_color,
                font_family=theme.font_body,
                title_color_hex=theme.text_secondary_color,
                value_color_hex=theme.text_primary_color,
                subtitle_color_hex=theme.text_secondary_color,
            )

        elif isinstance(elem, KPIRowElement):
            for card in elem.get_expanded_cards():
                self._render_element(slide, card, meta, slide_dsl)

        elif isinstance(elem, ChartElement):
            rendered_native = False
            if elem.render_mode == "native":
                native_shape = add_native_chart(slide, elem, theme=theme)
                rendered_native = native_shape is not None
            if not rendered_native:
                fig = render_chart_to_figure(elem, theme=theme)
                embed_matplotlib_fig(
                    slide=slide,
                    fig=fig,
                    left=Inches(elem.left),
                    top=Inches(elem.top),
                    width=Inches(elem.width),
                    height=Inches(elem.height),
                    dpi=elem.dpi,
                )

        elif isinstance(elem, TableElement):
            num_cols = len(elem.headers)
            if num_cols == 0:
                return
            num_rows = len(elem.rows) + 1
            table_shape = slide.shapes.add_table(
                rows=num_rows,
                cols=num_cols,
                left=Inches(elem.left),
                top=Inches(elem.top),
                width=Inches(elem.width),
                height=Inches(elem.height),
            )
            table = table_shape.table

            if elem.col_widths:
                for c_idx, w in enumerate(elem.col_widths):
                    if c_idx < len(table.columns):
                        table.columns[c_idx].width = Inches(w)

            for c_idx, h in enumerate(elem.headers):
                table.cell(0, c_idx).text = str(h)

            for r_idx, row_data in enumerate(elem.rows):
                for c_idx, val in enumerate(row_data):
                    if c_idx < num_cols:
                        table.cell(r_idx + 1, c_idx).text = str(val)

            chronic_vals = {str(v).strip() for v in (elem.chronic_values or [])}
            chronic_col = elem.chronic_column

            def check_alert(cell_text: str, _row: int, col: int) -> bool:
                if not chronic_vals:
                    return False
                if chronic_col is not None:
                    return (col == chronic_col) and (cell_text.strip() in chronic_vals)
                return cell_text.strip() in chronic_vals

            hdr_bg = elem.header_bg or theme.primary_color
            hdr_fg = elem.header_fg or pick_accessible_text_color(hdr_bg)
            format_table_cells(
                table=table,
                header_bg_hex=hdr_bg,
                header_fg_hex=hdr_fg,
                alt_row_bg_hex=elem.alt_row_bg or theme.card_bg_color,
                base_row_bg_hex=elem.base_row_bg or theme.background_color,
                text_color_hex=theme.text_primary_color,
                highlight_red_hex=elem.highlight_red or theme.highlight_red_color,
                is_chronic_fn=check_alert if chronic_vals else None,
                font_family=theme.font_body,
            )

        elif isinstance(elem, TextBoxElement):
            tb_top_in = elem.top
            tb_height_in = elem.height
            if elem.accent_bar_color and elem.height > 0.25:
                bar_h_in = 0.06
                bar = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(elem.left),
                    Inches(elem.top),
                    Inches(elem.width),
                    Inches(bar_h_in),
                )
                bar.fill.solid()
                bar.fill.fore_color.rgb = hex_to_rgbcolor(elem.accent_bar_color)
                bar.line.fill.background()
                tb_top_in = elem.top + bar_h_in
                tb_height_in = max(0.18, elem.height - bar_h_in)

            tb = slide.shapes.add_textbox(
                Inches(elem.left),
                Inches(tb_top_in),
                Inches(elem.width),
                Inches(tb_height_in),
            )
            surface_bg = elem.bg_color or slide_bg
            if elem.bg_color:
                tb.fill.solid()
                tb.fill.fore_color.rgb = hex_to_rgbcolor(elem.bg_color)
            if elem.border_color:
                tb.line.color.rgb = hex_to_rgbcolor(elem.border_color)
                tb.line.width = Pt(1)

            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.10)
            tf.margin_top = tf.margin_bottom = Inches(0.08)

            align_map = {
                "LEFT": PP_ALIGN.LEFT,
                "CENTER": PP_ALIGN.CENTER,
                "RIGHT": PP_ALIGN.RIGHT,
                "JUSTIFY": PP_ALIGN.JUSTIFY,
            }
            target_align = align_map.get(elem.align.upper(), PP_ALIGN.LEFT)
            base_fg_hex = ensure_accessible_fg(
                elem.font_color or theme.text_primary_color, surface_bg
            )
            code_fg_hex = ensure_accessible_fg(theme.primary_color, surface_bg)
            font_name = elem.font_name or theme.font_body

            used_first = False
            if elem.paragraphs:
                for idx, para in enumerate(elem.paragraphs):
                    p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                    used_first = True
                    p_fg = ensure_accessible_fg(
                        para.get("color") or elem.font_color or theme.text_primary_color,
                        surface_bg,
                    )
                    _populate_paragraph(
                        p,
                        str(para.get("text", "")),
                        align=target_align,
                        font_size_pt=float(para.get("font_size", elem.font_size)),
                        base_bold=bool(para.get("bold", elem.font_bold)),
                        base_italic=bool(para.get("italic", False)),
                        color_hex=p_fg,
                        font_name=para.get("font_name") or font_name,
                        rich_text=elem.rich_text,
                        code_color_hex=code_fg_hex,
                    )
                    if idx > 0:
                        p.space_before = Pt(4)
            else:
                if elem.text:
                    for idx, line in enumerate(elem.text.split("\n")):
                        p = tf.paragraphs[0] if not used_first else tf.add_paragraph()
                        used_first = True
                        _populate_paragraph(
                            p,
                            line,
                            align=target_align,
                            font_size_pt=elem.font_size,
                            base_bold=elem.font_bold,
                            base_italic=False,
                            color_hex=base_fg_hex,
                            font_name=font_name,
                            rich_text=elem.rich_text,
                            code_color_hex=code_fg_hex,
                        )
                        if idx > 0:
                            p.space_before = Pt(4)

                if elem.bullet_points:
                    for bp in elem.bullet_points:
                        p = tf.paragraphs[0] if not used_first else tf.add_paragraph()
                        used_first = True
                        bp_str = str(bp)
                        nested = _NESTED_BULLET_PATTERN.match(bp_str) if elem.rich_text else None
                        if nested:
                            prefix = "    \u25E6  "
                            bp_body = nested.group(2)
                        else:
                            top_b = _TOP_BULLET_PATTERN.match(bp_str) if elem.rich_text else None
                            prefix = "\u2022  "
                            bp_body = top_b.group(1) if top_b else bp_str

                        _populate_paragraph(
                            p,
                            bp_body,
                            align=target_align,
                            font_size_pt=elem.font_size,
                            base_bold=elem.font_bold,
                            base_italic=False,
                            color_hex=base_fg_hex,
                            font_name=font_name,
                            rich_text=elem.rich_text,
                            code_color_hex=code_fg_hex,
                            prefix=prefix,
                        )
                        if nested:
                            p.level = 1
                        p.space_before = Pt(4)

        elif isinstance(elem, TwoColumnSplitElement):
            if elem.left_element is not None:
                left_elem = parse_element(elem.left_element).model_copy(
                    update={
                        "left": elem.left,
                        "top": elem.top,
                        "width": elem.left_width,
                        "height": elem.height,
                    }
                )
                self._render_element(slide, left_elem, meta, slide_dsl)

            if elem.right_element is not None:
                right_elem = parse_element(elem.right_element).model_copy(
                    update={
                        "left": elem.left + elem.left_width + elem.split_gap,
                        "top": elem.top,
                        "width": elem.right_width,
                        "height": elem.height,
                    }
                )
                self._render_element(slide, right_elem, meta, slide_dsl)

        elif isinstance(elem, TemplateTagsElement):
            replace_template_tags(slide, elem.replacements)

        elif isinstance(elem, ImageElement):
            if elem.image_path and os.path.exists(elem.image_path):
                slide.shapes.add_picture(
                    elem.image_path,
                    Inches(elem.left),
                    Inches(elem.top),
                    width=Inches(elem.width),
                    height=Inches(elem.height),
                )
            elif elem.image_base64:
                raw_bytes = base64.b64decode(elem.image_base64)
                stream = io.BytesIO(raw_bytes)
                slide.shapes.add_picture(
                    stream,
                    Inches(elem.left),
                    Inches(elem.top),
                    width=Inches(elem.width),
                    height=Inches(elem.height),
                )


def compile_presentation_dsl(
    spec: Union[str, Dict[str, Any], PresentationDSL],
    output_pptx_path: str,
    export_pdf: bool = False,
    export_png: bool = False,
    png_dir: Optional[str] = None,
    run_pre_check: bool = True,
    auto_fix: bool = True,
    renderer_backend: str = "auto",
) -> Tuple[bool, str]:
    """
    Compile a PresentationDSL file path, JSON string, dict, or model into a `.pptx`
    file and optionally render vector PDF / slide PNG exports.
    """
    if isinstance(spec, str):
        if os.path.exists(spec):
            with open(spec, "r", encoding="utf-8") as f:
                dsl = PresentationDSL.from_json(f.read())
        else:
            dsl = PresentationDSL.from_json(spec)
    elif isinstance(spec, dict):
        dsl = PresentationDSL.from_dict(spec)
    elif isinstance(spec, PresentationDSL):
        dsl = spec
    else:
        raise ValueError(f"Invalid presentation specification: {type(spec).__name__}")

    compiler = PresentationCompiler(dsl)
    ok, msg = compiler.compile(
        output_pptx_path,
        run_pre_check=run_pre_check,
        auto_fix=auto_fix,
    )
    if not ok:
        return False, msg

    if export_pdf or export_png:
        base_no_ext = os.path.splitext(output_pptx_path)[0]
        pdf_path = f"{base_no_ext}.pdf" if export_pdf else None
        p_dir = png_dir or (f"{base_no_ext}_slides" if export_png else None)
        render_res = render_presentation(
            pptx_path=output_pptx_path,
            out_pdf_path=pdf_path,
            out_png_dir=p_dir,
            backend=renderer_backend,
        )
        if not render_res.success:
            return True, f"{msg} (Warning: render export skipped/failed: {render_res.message})"

    return True, msg
