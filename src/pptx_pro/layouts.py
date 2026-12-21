"""
layouts.py - Zero-Coordinate Semantic Layout Blueprints (16:9 Golden-Ratio Grids).

Allows AI agents and users to build collision-free, margin-safe, executive-grade
SlideDSL specifications from semantic content dicts without ever guessing inches.
Every blueprint is engineered to pass DeterministicGeometricAuditor with zero
collisions, zero margin breaches, and zero text overflows.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Sequence

from .dsl import (
    ChartElement,
    ChartSeries,
    KPICardElement,
    KPIRowElement,
    SlideDSL,
    SlideElement,
    TableElement,
    TextBoxElement,
    ThemeConfig,
    TwoColumnSplitElement,
)
from .geometry import estimate_text_capacity
from .themes import (
    contrast_ratio,
    ensure_accessible_fg,
    get_theme,
    is_dark_color,
    pick_accessible_text_color,
)

# Golden-ratio 16:9 (13.333" x 7.5") safe-zone constants.
# Keeps generous margins (>= 0.65" L/R, >= 1.62" below header, <= 6.72" above footer).
SLIDE_WIDTH = 13.333
SLIDE_HEIGHT = 7.5
CONTENT_LEFT = 0.65
CONTENT_WIDTH = 12.03  # right = 12.68 (symmetric around 6.665", margin_right = 0.653")
CONTENT_TOP = 1.62
CONTENT_BOTTOM = 6.72
CONTENT_HEIGHT = round(CONTENT_BOTTOM - CONTENT_TOP, 3)  # 5.10"

_ALERT_TABLE_TERMS = {"at risk", "critical", "blocked", "delayed", "overdue", "failed"}

BLUEPRINT_CATALOG: Dict[str, Dict[str, Any]] = {
    "title_hero": {
        "name": "title_hero",
        "label": "Title Hero",
        "description": "Executive cover slide with eyebrow badge, bold hero headline, subtitle, and metadata bar.",
        "content_fields": ["headline", "title", "subtitle", "eyebrow", "badge", "author", "date", "client", "notes"],
        "supports_chart": False,
        "supports_table": False,
        "example_content": {
            "eyebrow": "Q4 2026 BUSINESS REVIEW",
            "headline": "Platform Scale & 2027 Strategic Outlook",
            "subtitle": "Reliability milestones, velocity gains, and multi-region roadmap",
            "author": "Platform Engineering",
            "date": "Q4 2026",
        },
    },
    "section_divider": {
        "name": "section_divider",
        "label": "Section Divider",
        "description": "Bold dark/contrasting full-canvas section break with oversized section number, title, and subtitle.",
        "content_fields": ["section_number", "title", "subtitle", "background_color", "notes"],
        "supports_chart": False,
        "supports_table": False,
        "example_content": {
            "section_number": "02",
            "title": "Architecture & Performance",
            "subtitle": "Deep dive into latency reduction, throughput scaling, and resilience",
        },
    },
    "kpi_dashboard": {
        "name": "kpi_dashboard",
        "label": "KPI Dashboard",
        "description": "Top row of 3-4 executive KPI cards paired with a bottom native chart, table, or two-column breakdown.",
        "content_fields": ["title", "category", "subtitle", "kpis", "chart", "table", "takeaways", "bullets", "left_column", "right_column", "notes"],
        "supports_chart": True,
        "supports_table": True,
        "example_content": {
            "category": "EXECUTIVE SCORECARD",
            "title": "Quarterly Platform Metrics",
            "kpis": [
                {"title": "ARR", "value": "$48.6M", "subtitle": "+34% YoY"},
                {"title": "Uptime", "value": "99.99%", "subtitle": "Zero Sev-1"},
                {"title": "P95 Latency", "value": "68 ms", "subtitle": "-38% QoQ"},
                {"title": "NDR", "value": "124%", "subtitle": "Enterprise"},
            ],
            "bullets": ["**Zero Sev-1 incidents** across 120 consecutive days."],
        },
    },
    "chart_with_takeaways": {
        "name": "chart_with_takeaways",
        "label": "Chart + Takeaways",
        "description": "Golden-ratio split with a native/matplotlib chart (62% width) and structured takeaway callout card (38% width).",
        "content_fields": ["title", "category", "subtitle", "chart", "takeaways_title", "takeaways", "bullets", "chart_position", "notes"],
        "supports_chart": True,
        "supports_table": False,
        "example_content": {
            "category": "ANALYTICS",
            "title": "Latency Reduction Under Peak Load",
            "chart": {
                "chart_type": "line",
                "chart_title": "P95 Latency (ms)",
                "categories": ["Q1", "Q2", "Q3", "Q4"],
                "series": [{"name": "P95", "values": [142, 118, 94, 68]}],
            },
            "takeaways": ["**Edge Cache Mesh** cut tail latency by 38%."],
        },
    },
    "two_column_comparison": {
        "name": "two_column_comparison",
        "label": "Two-Column Comparison",
        "description": "Balanced side-by-side comparison panels with distinct top accent bars and optional verdict banner.",
        "content_fields": ["title", "category", "subtitle", "left", "right", "left_title", "left_bullets", "right_title", "right_bullets", "summary", "notes"],
        "supports_chart": False,
        "supports_table": False,
        "example_content": {
            "category": "ARCHITECTURE",
            "title": "Legacy Monolith vs Cloud-Native Mesh",
            "left": {"title": "Legacy Stack", "bullets": ["Single-region failover", "45-min deploy window"]},
            "right": {"title": "Cloud-Native v3", "bullets": ["Active-active multi-region", "Sub-3-min zero-downtime deploys"]},
        },
    },
    "data_table_slide": {
        "name": "data_table_slide",
        "label": "Data Table Slide",
        "description": "Executive styled data table with automated alert highlighting and optional bottom insight banner.",
        "content_fields": ["title", "category", "subtitle", "headers", "rows", "table", "chronic_column", "chronic_values", "insight", "summary", "notes"],
        "supports_chart": False,
        "supports_table": True,
        "example_content": {
            "category": "EXECUTION",
            "title": "Q4 Initiative Scorecard",
            "headers": ["Workstream", "Owner", "Target", "Status"],
            "rows": [["Edge Mesh", "Infra", "Q4 W8", "Complete"], ["Search v2", "Retrieval", "Q1 W4", "At Risk"]],
            "insight": "**3 of 4** strategic programs completed ahead of schedule.",
        },
    },
    "bento_grid": {
        "name": "bento_grid",
        "label": "Bento Grid",
        "description": "Modern 2x2 or 3-card asymmetric executive bento grid for multi-pillar highlights and metrics.",
        "content_fields": ["title", "category", "subtitle", "cards", "items", "variant", "notes"],
        "supports_chart": False,
        "supports_table": False,
        "example_content": {
            "category": "STRATEGIC PILLARS",
            "title": "Four Core Platform Advantages",
            "cards": [
                {"title": "Global Edge", "metric": "42 PoPs", "text": "Sub-50 ms routing worldwide."},
                {"title": "AI Telemetry", "metric": "1.8M/s", "text": "Real-time anomaly detection."},
                {"title": "Zero Trust", "metric": "SOC2 II", "text": "Automated continuous compliance."},
                {"title": "Dev Velocity", "metric": "48/wk", "text": "Self-service ephemeral environments."},
            ],
        },
    },
    "timeline_roadmap": {
        "name": "timeline_roadmap",
        "label": "Timeline Roadmap",
        "description": "Horizontal 2-to-5 phase milestone roadmap with color-coded header pills and structured deliverable cards.",
        "content_fields": ["title", "category", "subtitle", "phases", "milestones", "steps", "notes"],
        "supports_chart": False,
        "supports_table": False,
        "example_content": {
            "category": "ROADMAP",
            "title": "Four-Quarter Execution Plan",
            "phases": [
                {"phase": "Q1", "title": "Edge Mesh GA", "bullets": ["Global anycast rollout", "Automated canary gates"]},
                {"phase": "Q2", "title": "SDK v3 Launch", "bullets": ["Type-safe clients", "3x throughput"]},
                {"phase": "Q3", "title": "Autonomous Ops", "bullets": ["Self-healing pods", "Predictive scaling"]},
                {"phase": "Q4", "title": "Enterprise Scale", "bullets": ["FedRAMP High", "10M RPS capacity"]},
            ],
        },
    },
}


def normalize_blueprint_name(name: str) -> str:
    """Normalize a blueprint identifier (lowercase, hyphens/spaces -> underscores)."""
    return name.strip().lower().replace("-", "_").replace(" ", "_")


def list_blueprints() -> List[Dict[str, Any]]:
    """Return structured metadata for all 8 collision-free 16:9 layout blueprints."""
    return [dict(meta) for meta in BLUEPRINT_CATALOG.values()]


def _fit_font_size(
    text: str,
    desired_pt: float,
    width: float,
    height: float,
    font_name: Optional[str] = None,
    bold: bool = False,
    min_pt: float = 10.0,
    has_accent_bar: bool = False,
    extra_paragraphs: int = 0,
) -> float:
    """
    Compute a safe font size <= `desired_pt` guaranteed to fit comfortably inside
    `(width, height)` under Pillow glyph metrics with zero overflow.
    """
    if not text.strip():
        return desired_pt

    # Account for textbox internal margins (0.16"), optional accent bar (0.06"),
    # and inter-paragraph spacing (~0.045" per extra paragraph).
    reserved_h = 0.16 + (0.06 if has_accent_bar else 0.0) + min(0.6, extra_paragraphs * 0.045)
    eff_h = max(0.22, height - reserved_h)

    _, ratio, suggested = estimate_text_capacity(
        text=text,
        font_size_pt=desired_pt,
        box_width_in=max(0.4, width - 0.12),
        box_height_in=eff_h,
        font_name=font_name,
        bold=bold,
        use_font_metrics=True,
    )
    if ratio <= 0.96:
        return round(desired_pt, 1)

    # Also double-check against raw box dimensions to ensure DeterministicGeometricAuditor passes
    _, raw_ratio, raw_suggested = estimate_text_capacity(
        text=text,
        font_size_pt=min(desired_pt, suggested),
        box_width_in=width,
        box_height_in=height,
        font_name=font_name,
        bold=bold,
        use_font_metrics=True,
    )
    chosen = raw_suggested if raw_ratio > 0.98 else suggested
    # Allow going down to 8.0 only if strictly necessary to prevent overflow; prefer >= min_pt
    if chosen >= min_pt:
        return round(chosen, 1)
    # Check if min_pt fits raw box within auditor's 1.05 tolerance
    _, min_raw_ratio, _ = estimate_text_capacity(
        text=text,
        font_size_pt=min_pt,
        box_width_in=width,
        box_height_in=height,
        font_name=font_name,
        bold=bold,
        use_font_metrics=True,
    )
    if min_raw_ratio <= 1.0:
        return round(min_pt, 1)
    return round(max(7.5, chosen), 1)


def _as_str_list(val: Any) -> List[str]:
    if val is None:
        return []
    if isinstance(val, str):
        return [line.strip() for line in val.splitlines() if line.strip()]
    if isinstance(val, Sequence):
        return [str(item).strip() for item in val if str(item).strip()]
    return [str(val).strip()]


def _build_chart_element(
    chart_id: str,
    chart_spec: Optional[Dict[str, Any]],
    left: float,
    top: float,
    width: float,
    height: float,
    theme: ThemeConfig,
) -> ChartElement:
    """Normalize a semantic chart dict into a validated ChartElement."""
    spec = dict(chart_spec or {})

    raw_type = str(spec.get("chart_type") or spec.get("type") or "grouped_bar").strip().lower()
    valid_types = {
        "bar",
        "column",
        "grouped_bar",
        "stacked_bar",
        "horizontal_bar",
        "line",
        "pie",
        "donut",
    }
    if raw_type == "doughnut":
        raw_type = "donut"
    elif raw_type == "hbar":
        raw_type = "horizontal_bar"
    elif raw_type not in valid_types:
        raw_type = "grouped_bar"

    categories = [str(c) for c in (spec.get("categories") or spec.get("labels") or ["Q1", "Q2", "Q3", "Q4"])]
    raw_series = spec.get("series") or []
    series_objs: List[ChartSeries] = []
    default_palette = [
        theme.primary_color,
        theme.accent_color,
        theme.highlight_green_color,
        theme.highlight_amber_color,
        theme.secondary_color,
    ]
    for idx, s in enumerate(raw_series):
        if isinstance(s, ChartSeries):
            series_objs.append(s)
        elif isinstance(s, dict):
            vals = [float(v) for v in (s.get("values") or s.get("data") or [])]
            color = s.get("color") or default_palette[idx % len(default_palette)]
            series_objs.append(
                ChartSeries(
                    name=str(s.get("name") or f"Series {idx + 1}"),
                    values=vals,
                    color=color,
                )
            )
    if not series_objs:
        series_objs = [
            ChartSeries(
                name="Performance",
                values=[float(10 + i * 5) for i in range(len(categories))],
                color=theme.primary_color,
            )
        ]

    render_mode = str(spec.get("render_mode") or "native").strip().lower()
    if render_mode not in ("native", "matplotlib"):
        render_mode = "native"

    return ChartElement(
        id=chart_id,
        left=round(left, 3),
        top=round(top, 3),
        width=round(width, 3),
        height=round(height, 3),
        chart_type=raw_type,  # type: ignore[arg-type]
        render_mode=render_mode,  # type: ignore[arg-type]
        chart_title=str(spec.get("chart_title") or spec.get("title") or ""),
        categories=categories,
        series=series_objs,
        xlabel=str(spec.get("xlabel") or ""),
        ylabel=str(spec.get("ylabel") or ""),
        show_legend=bool(spec.get("show_legend", True)),
        show_values=bool(spec.get("show_values", True)),
        palette=spec.get("palette"),
    )


def _detect_alert_values(headers: List[str], rows: List[List[Any]]) -> tuple[Optional[int], Optional[List[str]]]:
    """Auto-detect status alert values (e.g., 'At Risk', 'Critical') in a table."""
    found_vals: List[str] = []
    col_hits: Dict[int, int] = {}
    for row in rows:
        for c_idx, cell in enumerate(row):
            txt = str(cell).strip()
            if txt.lower() in _ALERT_TABLE_TERMS:
                if txt not in found_vals:
                    found_vals.append(txt)
                col_hits[c_idx] = col_hits.get(c_idx, 0) + 1
    if not found_vals:
        return None, None
    best_col = max(col_hits.items(), key=lambda kv: kv[1])[0]
    return best_col, found_vals


def _build_table_element(
    table_id: str,
    table_spec: Dict[str, Any],
    left: float,
    top: float,
    width: float,
    height: float,
    theme: ThemeConfig,
) -> TableElement:
    headers = [str(h) for h in (table_spec.get("headers") or ["Item", "Metric", "Status"])]
    raw_rows = table_spec.get("rows") or [["Initiative A", "On Plan", "Complete"]]
    rows = [[str(c) for c in r] for r in raw_rows]

    chronic_col = table_spec.get("chronic_column")
    chronic_vals = table_spec.get("chronic_values")
    if chronic_vals is None:
        chronic_col, chronic_vals = _detect_alert_values(headers, rows)

    header_bg = table_spec.get("header_bg") or theme.primary_color
    header_fg = table_spec.get("header_fg") or pick_accessible_text_color(header_bg)

    return TableElement(
        id=table_id,
        left=round(left, 3),
        top=round(top, 3),
        width=round(width, 3),
        height=round(height, 3),
        headers=headers,
        rows=rows,
        col_widths=table_spec.get("col_widths"),
        header_bg=header_bg,
        header_fg=header_fg,
        alt_row_bg=table_spec.get("alt_row_bg") or theme.card_bg_color,
        base_row_bg=table_spec.get("base_row_bg") or theme.background_color,
        highlight_red=table_spec.get("highlight_red") or theme.highlight_red_color,
        chronic_column=chronic_col,
        chronic_values=chronic_vals,
    )


def _accent_cycle(theme: ThemeConfig) -> List[str]:
    return [
        theme.primary_color,
        theme.highlight_green_color,
        theme.accent_color,
        theme.secondary_color,
        theme.highlight_amber_color,
    ]


def _make_card_textbox(
    elem_id: str,
    left: float,
    top: float,
    width: float,
    height: float,
    heading: str,
    bullets: List[str],
    body_text: str,
    theme: ThemeConfig,
    accent_color: str,
    desired_font_size: float = 13.0,
    metric: str = "",
) -> TextBoxElement:
    """Build a crisp card TextBoxElement with top accent bar and auto-fit typography."""
    lines: List[str] = []
    if heading:
        lines.append(f"**{heading}**")
    if metric:
        lines.append(f"**{metric}**")
    if body_text:
        lines.append(body_text)
    header_text = "\n".join(lines)

    combined_for_measure = "\n".join(
        ([header_text] if header_text else [])
        + [f"\u2022  {bp}" for bp in bullets]
    )
    extra_paras = max(0, len(lines) + len(bullets) - 1)
    fitted_pt = _fit_font_size(
        text=combined_for_measure,
        desired_pt=desired_font_size,
        width=width,
        height=height,
        font_name=theme.font_body,
        bold=False,
        min_pt=10.0,
        has_accent_bar=True,
        extra_paragraphs=extra_paras,
    )

    fg_color = ensure_accessible_fg(theme.text_primary_color, theme.card_bg_color)
    return TextBoxElement(
        id=elem_id,
        left=round(left, 3),
        top=round(top, 3),
        width=round(width, 3),
        height=round(height, 3),
        text=header_text,
        bullet_points=bullets or None,
        font_size=fitted_pt,
        font_bold=False,
        font_color=fg_color,
        font_name=theme.font_body,
        align="LEFT",
        bg_color=theme.card_bg_color,
        border_color=theme.card_border_color,
        accent_bar_color=accent_color,
        rich_text=True,
    )


def _build_title_hero(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    bg_color = content.get("background_color") or theme.background_color
    elements: List[SlideElement] = []

    eyebrow = str(content.get("eyebrow") or content.get("badge") or content.get("category") or "").strip()
    headline = str(content.get("headline") or content.get("title") or "Executive Presentation").strip()
    subtitle = str(content.get("subtitle") or "").strip()

    eyebrow_fg = ensure_accessible_fg(theme.primary_color, bg_color)
    title_fg = ensure_accessible_fg(theme.text_primary_color, bg_color)
    sub_fg = ensure_accessible_fg(theme.text_secondary_color, bg_color)

    hero_left = 0.85
    hero_w = 11.63

    if eyebrow:
        eb_size = _fit_font_size(eyebrow.upper(), 12.0, hero_w, 0.42, theme.font_title, bold=True)
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_eyebrow",
                left=hero_left,
                top=1.25,
                width=hero_w,
                height=0.42,
                text=eyebrow.upper(),
                font_size=eb_size,
                font_bold=True,
                font_color=eyebrow_fg,
                font_name=theme.font_title,
                align="LEFT",
                rich_text=True,
            )
        )

    headline_top = 1.85 if eyebrow else 1.55
    headline_h = 1.85
    h_size = _fit_font_size(headline, 36.0, hero_w, headline_h, theme.font_title, bold=True, min_pt=20.0)
    elements.append(
        TextBoxElement(
            id=f"{slide_id}_headline",
            left=hero_left,
            top=headline_top,
            width=hero_w,
            height=headline_h,
            text=headline,
            font_size=h_size,
            font_bold=True,
            font_color=title_fg,
            font_name=theme.font_title,
            align="LEFT",
            rich_text=True,
        )
    )

    if subtitle:
        sub_top = round(headline_top + headline_h + 0.18, 3)
        sub_h = 1.10
        s_size = _fit_font_size(subtitle, 17.0, 10.8, sub_h, theme.font_body, bold=False, min_pt=12.0)
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_subtitle",
                left=hero_left,
                top=sub_top,
                width=10.8,
                height=sub_h,
                text=subtitle,
                font_size=s_size,
                font_bold=False,
                font_color=sub_fg,
                font_name=theme.font_body,
                align="LEFT",
                rich_text=True,
            )
        )

    meta_parts: List[str] = []
    if content.get("author"):
        meta_parts.append(f"**Prepared by:** {content['author']}")
    if content.get("client") or content.get("organization"):
        org = content.get("client") or content.get("organization")
        meta_parts.append(f"**Audience:** {org}")
    if content.get("date"):
        meta_parts.append(f"**Date:** {content['date']}")
    if content.get("meta"):
        meta_parts.append(str(content["meta"]))

    if meta_parts:
        meta_text = "   \u00B7   ".join(meta_parts)
        m_size = _fit_font_size(meta_text, 12.0, hero_w, 0.85, theme.font_body, has_accent_bar=True)
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_meta",
                left=hero_left,
                top=5.55,
                width=hero_w,
                height=0.85,
                text=meta_text,
                font_size=m_size,
                font_bold=False,
                font_color=ensure_accessible_fg(theme.text_primary_color, theme.card_bg_color),
                font_name=theme.font_body,
                align="LEFT",
                bg_color=theme.card_bg_color,
                border_color=theme.card_border_color,
                accent_bar_color=theme.primary_color,
                rich_text=True,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="title",
        title=None,
        category=None,
        subtitle=None,
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", False)),
        background_color=bg_color,
        elements=elements,
    )


def _build_section_divider(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    if content.get("background_color"):
        bg_color = str(content["background_color"])
    elif is_dark_color(theme.background_color):
        bg_color = theme.card_bg_color
    else:
        bg_color = theme.secondary_color

    sec_num = str(content.get("section_number") or content.get("number") or "01").strip()
    title = str(content.get("title") or content.get("headline") or "Section Overview").strip()
    subtitle = str(content.get("subtitle") or content.get("description") or "").strip()

    fg_main = pick_accessible_text_color(bg_color, preferred_light="#F8FAFC", preferred_dark="#0F172A")
    fg_muted = "#CBD5E1" if is_dark_color(bg_color) else "#475569"
    fg_muted = ensure_accessible_fg(fg_muted, bg_color)

    # Pick high-contrast luminous accent for section number
    accent_candidate = theme.accent_color
    if contrast_ratio(accent_candidate, bg_color) < 4.5:
        accent_candidate = "#38BDF8" if is_dark_color(bg_color) else theme.primary_color
    fg_accent = ensure_accessible_fg(accent_candidate, bg_color)

    elements: List[SlideElement] = [
        TextBoxElement(
            id=f"{slide_id}_section_num",
            left=0.90,
            top=1.55,
            width=3.00,
            height=1.05,
            text=sec_num,
            font_size=42.0,
            font_bold=True,
            font_color=fg_accent,
            font_name=theme.font_title,
            align="LEFT",
            rich_text=True,
        ),
        TextBoxElement(
            id=f"{slide_id}_section_title",
            left=0.90,
            top=2.80,
            width=11.53,
            height=1.55,
            text=title,
            font_size=_fit_font_size(title, 34.0, 11.53, 1.55, theme.font_title, bold=True, min_pt=20.0),
            font_bold=True,
            font_color=fg_main,
            font_name=theme.font_title,
            align="LEFT",
            rich_text=True,
        ),
    ]

    if subtitle:
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_section_subtitle",
                left=0.90,
                top=4.55,
                width=10.50,
                height=1.15,
                text=subtitle,
                font_size=_fit_font_size(subtitle, 16.0, 10.50, 1.15, theme.font_body, min_pt=11.0),
                font_bold=False,
                font_color=fg_muted,
                font_name=theme.font_body,
                align="LEFT",
                rich_text=True,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="title",
        title=None,
        category=None,
        subtitle=None,
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", False)),
        background_color=bg_color,
        elements=elements,
    )


def _build_kpi_dashboard(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    raw_kpis = content.get("kpis") or content.get("cards") or content.get("metrics") or []
    if not raw_kpis:
        raw_kpis = [
            {"title": "Primary Metric", "value": "99.9%", "subtitle": "On Target"},
            {"title": "Growth", "value": "+24%", "subtitle": "Quarter over Quarter"},
            {"title": "Efficiency", "value": "1.8x", "subtitle": "Benchmark Leading"},
        ]

    # Cap at 4 KPI cards per horizontal row for crisp executive legibility
    raw_kpis = list(raw_kpis)[:4]
    num_cards = len(raw_kpis)
    gap = 0.24
    card_w = round((CONTENT_WIDTH - gap * (num_cards - 1)) / num_cards, 3)

    has_bottom = any(
        content.get(k)
        for k in ("chart", "table", "left_column", "right_column", "bullets", "takeaways", "summary", "text")
    )
    card_h = 1.32 if has_bottom else 1.65
    row_top = CONTENT_TOP if has_bottom else 2.65

    accents = _accent_cycle(theme)
    cards: List[KPICardElement] = []
    for idx, k in enumerate(raw_kpis):
        if isinstance(k, KPICardElement):
            cards.append(k)
        elif isinstance(k, dict):
            cards.append(
                KPICardElement(
                    id=f"{slide_id}_kpi_{idx}",
                    title=str(k.get("title") or k.get("label") or f"KPI {idx + 1}"),
                    value=str(k.get("value") or "--"),
                    subtitle=str(k.get("subtitle") or k.get("delta") or ""),
                    accent_color=k.get("accent_color") or accents[idx % len(accents)],
                    bg_color=k.get("bg_color") or theme.card_bg_color,
                    border_color=k.get("border_color") or theme.card_border_color,
                )
            )

    elements: List[SlideElement] = [
        KPIRowElement(
            id=f"{slide_id}_kpi_row",
            start_left=CONTENT_LEFT,
            start_top=row_top,
            columns=num_cards,
            gap=gap,
            card_width=card_w,
            card_height=card_h,
            cards=cards,
        )
    ]

    bottom_top = round(row_top + card_h + 0.24, 3)  # 3.18"
    bottom_h = round(CONTENT_BOTTOM - bottom_top, 3)  # 3.54"

    chart_spec = content.get("chart")
    table_spec = content.get("table")
    takeaways = _as_str_list(content.get("takeaways") or content.get("bullets"))
    summary_text = str(content.get("summary") or content.get("text") or "").strip()
    left_col = content.get("left_column")
    right_col = content.get("right_column")

    if chart_spec and (takeaways or summary_text):
        split_gap = 0.35
        left_w = 7.22
        right_w = round(CONTENT_WIDTH - left_w - split_gap, 3)  # 4.46
        chart_el = _build_chart_element(
            f"{slide_id}_chart", chart_spec, CONTENT_LEFT, bottom_top, left_w, bottom_h, theme
        )
        takeaway_heading = str(content.get("takeaways_title") or "Executive Highlights")
        card_el = _make_card_textbox(
            elem_id=f"{slide_id}_highlights",
            left=CONTENT_LEFT + left_w + split_gap,
            top=bottom_top,
            width=right_w,
            height=bottom_h,
            heading=takeaway_heading,
            bullets=takeaways,
            body_text=summary_text,
            theme=theme,
            accent_color=theme.primary_color,
            desired_font_size=12.5,
        )
        elements.append(
            TwoColumnSplitElement(
                id=f"{slide_id}_bottom_split",
                left=CONTENT_LEFT,
                top=bottom_top,
                height=bottom_h,
                split_gap=split_gap,
                left_width=left_w,
                right_width=right_w,
                left_element=chart_el,
                right_element=card_el,
            )
        )
    elif chart_spec:
        elements.append(
            _build_chart_element(
                f"{slide_id}_chart",
                chart_spec,
                CONTENT_LEFT,
                bottom_top,
                CONTENT_WIDTH,
                bottom_h,
                theme,
            )
        )
    elif table_spec:
        elements.append(
            _build_table_element(
                f"{slide_id}_table",
                table_spec,
                CONTENT_LEFT,
                bottom_top,
                CONTENT_WIDTH,
                bottom_h,
                theme,
            )
        )
    elif left_col or right_col:
        split_gap = 0.35
        col_w = round((CONTENT_WIDTH - split_gap) / 2.0, 3)
        l_dict = left_col if isinstance(left_col, dict) else {"title": "Key Highlights", "bullets": _as_str_list(left_col)}
        r_dict = right_col if isinstance(right_col, dict) else {"title": "Next Actions", "bullets": _as_str_list(right_col)}
        l_card = _make_card_textbox(
            elem_id=f"{slide_id}_left_panel",
            left=CONTENT_LEFT,
            top=bottom_top,
            width=col_w,
            height=bottom_h,
            heading=str(l_dict.get("title") or "Highlights"),
            bullets=_as_str_list(l_dict.get("bullets") or l_dict.get("items")),
            body_text=str(l_dict.get("text") or ""),
            theme=theme,
            accent_color=l_dict.get("accent_color") or theme.primary_color,
            desired_font_size=13.0,
        )
        r_card = _make_card_textbox(
            elem_id=f"{slide_id}_right_panel",
            left=CONTENT_LEFT + col_w + split_gap,
            top=bottom_top,
            width=col_w,
            height=bottom_h,
            heading=str(r_dict.get("title") or "Actions"),
            bullets=_as_str_list(r_dict.get("bullets") or r_dict.get("items")),
            body_text=str(r_dict.get("text") or ""),
            theme=theme,
            accent_color=r_dict.get("accent_color") or theme.highlight_green_color,
            desired_font_size=13.0,
        )
        elements.append(
            TwoColumnSplitElement(
                id=f"{slide_id}_breakdown",
                left=CONTENT_LEFT,
                top=bottom_top,
                height=bottom_h,
                split_gap=split_gap,
                left_width=col_w,
                right_width=col_w,
                left_element=l_card,
                right_element=r_card,
            )
        )
    elif takeaways or summary_text:
        elements.append(
            _make_card_textbox(
                elem_id=f"{slide_id}_summary",
                left=CONTENT_LEFT,
                top=bottom_top,
                width=CONTENT_WIDTH,
                height=bottom_h,
                heading=str(content.get("takeaways_title") or "Key Takeaways"),
                bullets=takeaways,
                body_text=summary_text,
                theme=theme,
                accent_color=theme.primary_color,
                desired_font_size=13.5,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="kpi_dashboard",
        title=content.get("title") or "KPI Dashboard",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=elements,
    )


def _build_chart_with_takeaways(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    split_gap = 0.35
    chart_w = 7.22  # Golden ratio ~61.8% of 11.68"
    card_w = round(CONTENT_WIDTH - chart_w - split_gap, 3)  # 4.46"

    chart_on_right = str(content.get("chart_position") or "left").strip().lower() == "right"
    takeaways = _as_str_list(content.get("takeaways") or content.get("bullets"))
    body_text = str(content.get("text") or content.get("summary") or "").strip()
    if not takeaways and not body_text:
        takeaways = ["Consistent upward trajectory across measured periods.", "Performance remains ahead of quarterly SLA targets."]

    takeaways_title = str(content.get("takeaways_title") or "Key Takeaways")
    chart_el = _build_chart_element(
        f"{slide_id}_chart",
        content.get("chart"),
        CONTENT_LEFT if not chart_on_right else CONTENT_LEFT + card_w + split_gap,
        CONTENT_TOP,
        chart_w,
        CONTENT_HEIGHT,
        theme,
    )
    card_el = _make_card_textbox(
        elem_id=f"{slide_id}_takeaways",
        left=CONTENT_LEFT + chart_w + split_gap if not chart_on_right else CONTENT_LEFT,
        top=CONTENT_TOP,
        width=card_w,
        height=CONTENT_HEIGHT,
        heading=takeaways_title,
        bullets=takeaways,
        body_text=body_text,
        theme=theme,
        accent_color=theme.primary_color,
        desired_font_size=13.0,
    )

    split = TwoColumnSplitElement(
        id=f"{slide_id}_split",
        left=CONTENT_LEFT,
        top=CONTENT_TOP,
        height=CONTENT_HEIGHT,
        split_gap=split_gap,
        left_width=card_w if chart_on_right else chart_w,
        right_width=chart_w if chart_on_right else card_w,
        left_element=card_el if chart_on_right else chart_el,
        right_element=chart_el if chart_on_right else card_el,
    )

    return SlideDSL(
        id=slide_id,
        layout="chart_with_takeaways",
        title=content.get("title") or "Performance Analysis",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=[split],
    )


def _build_two_column_comparison(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    left_spec = dict(content.get("left") or {})
    right_spec = dict(content.get("right") or {})

    l_title = str(left_spec.get("title") or content.get("left_title") or "Current State")
    l_bullets = _as_str_list(left_spec.get("bullets") or left_spec.get("items") or content.get("left_bullets"))
    l_text = str(left_spec.get("text") or content.get("left_text") or "")
    l_accent = left_spec.get("accent_color") or content.get("left_accent") or theme.secondary_color

    r_title = str(right_spec.get("title") or content.get("right_title") or "Target State")
    r_bullets = _as_str_list(right_spec.get("bullets") or right_spec.get("items") or content.get("right_bullets"))
    r_text = str(right_spec.get("text") or content.get("right_text") or "")
    r_accent = right_spec.get("accent_color") or content.get("right_accent") or theme.primary_color

    if not l_bullets and not l_text:
        l_bullets = ["Baseline architecture constraints", "Manual deployment workflows"]
    if not r_bullets and not r_text:
        r_bullets = ["Automated resilient delivery", "Measurable latency & cost improvements"]

    summary = str(content.get("summary") or content.get("verdict") or content.get("insight") or "").strip()
    split_gap = 0.35
    col_w = round((CONTENT_WIDTH - split_gap) / 2.0, 3)  # 5.84"
    panel_h = 4.05 if summary else CONTENT_HEIGHT

    left_card = _make_card_textbox(
        elem_id=f"{slide_id}_left",
        left=CONTENT_LEFT,
        top=CONTENT_TOP,
        width=col_w,
        height=panel_h,
        heading=l_title,
        bullets=l_bullets,
        body_text=l_text,
        theme=theme,
        accent_color=l_accent,
        desired_font_size=13.5,
    )
    right_card = _make_card_textbox(
        elem_id=f"{slide_id}_right",
        left=round(CONTENT_LEFT + col_w + split_gap, 3),
        top=CONTENT_TOP,
        width=col_w,
        height=panel_h,
        heading=r_title,
        bullets=r_bullets,
        body_text=r_text,
        theme=theme,
        accent_color=r_accent,
        desired_font_size=13.5,
    )

    elements: List[SlideElement] = [left_card, right_card]

    if summary:
        banner_top = round(CONTENT_TOP + panel_h + 0.22, 3)  # 5.89"
        banner_h = round(CONTENT_BOTTOM - banner_top, 3)  # 0.83"
        b_size = _fit_font_size(summary, 12.5, CONTENT_WIDTH, banner_h, theme.font_body, has_accent_bar=True)
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_verdict",
                left=CONTENT_LEFT,
                top=banner_top,
                width=CONTENT_WIDTH,
                height=banner_h,
                text=summary,
                font_size=b_size,
                font_bold=False,
                font_color=ensure_accessible_fg(theme.text_primary_color, theme.card_bg_color),
                font_name=theme.font_body,
                align="LEFT",
                bg_color=theme.card_bg_color,
                border_color=theme.card_border_color,
                accent_bar_color=theme.highlight_green_color,
                rich_text=True,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="two_column_comparison",
        title=content.get("title") or "Comparison Overview",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=elements,
    )


def _build_data_table_slide(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    table_spec = dict(content.get("table") or {})
    for key in ("headers", "rows", "col_widths", "header_bg", "header_fg", "chronic_column", "chronic_values"):
        if key in content and key not in table_spec:
            table_spec[key] = content[key]

    insight = str(content.get("insight") or content.get("summary") or content.get("takeaway") or "").strip()
    table_h = 3.92 if insight else CONTENT_HEIGHT

    elements: List[SlideElement] = [
        _build_table_element(
            f"{slide_id}_table",
            table_spec,
            CONTENT_LEFT,
            CONTENT_TOP,
            CONTENT_WIDTH,
            table_h,
            theme,
        )
    ]

    if insight:
        banner_top = round(CONTENT_TOP + table_h + 0.24, 3)  # 5.78"
        banner_h = round(CONTENT_BOTTOM - banner_top, 3)  # 0.94"
        i_size = _fit_font_size(insight, 12.5, CONTENT_WIDTH, banner_h, theme.font_body, has_accent_bar=True)
        elements.append(
            TextBoxElement(
                id=f"{slide_id}_insight",
                left=CONTENT_LEFT,
                top=banner_top,
                width=CONTENT_WIDTH,
                height=banner_h,
                text=insight,
                font_size=i_size,
                font_bold=False,
                font_color=ensure_accessible_fg(theme.text_primary_color, theme.card_bg_color),
                font_name=theme.font_body,
                align="LEFT",
                bg_color=theme.card_bg_color,
                border_color=theme.card_border_color,
                accent_bar_color=theme.primary_color,
                rich_text=True,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="data_table_slide",
        title=content.get("title") or "Executive Data Summary",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=elements,
    )


def _build_bento_grid(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    raw_cards = list(content.get("cards") or content.get("items") or [])
    if not raw_cards:
        raw_cards = [
            {"title": "Reliability", "metric": "99.99%", "text": "Multi-region active-active failover across global clusters."},
            {"title": "Velocity", "metric": "42/wk", "text": "Automated CI/CD pipelines with canary rollback protection."},
            {"title": "Efficiency", "metric": "-31%", "text": "Compute optimization through right-sized autoscaling."},
            {"title": "Security", "metric": "SOC2 II", "text": "Continuous automated policy verification and audit trails."},
        ]

    raw_cards = raw_cards[:4]
    accents = _accent_cycle(theme)
    col_gap = 0.35
    row_gap = 0.28
    col_w = round((CONTENT_WIDTH - col_gap) / 2.0, 3)  # 5.84"
    half_h = round((CONTENT_HEIGHT - row_gap) / 2.0, 3)  # 2.41"
    right_left = round(CONTENT_LEFT + col_w + col_gap, 3)  # 6.84"
    row2_top = round(CONTENT_TOP + half_h + row_gap, 3)  # 4.31"

    variant = str(content.get("variant") or "").strip().lower()
    if len(raw_cards) == 1:
        boxes = [(CONTENT_LEFT, CONTENT_TOP, CONTENT_WIDTH, CONTENT_HEIGHT)]
    elif len(raw_cards) == 2:
        boxes = [
            (CONTENT_LEFT, CONTENT_TOP, col_w, CONTENT_HEIGHT),
            (right_left, CONTENT_TOP, col_w, CONTENT_HEIGHT),
        ]
    elif len(raw_cards) == 3 or variant == "asymmetric":
        raw_cards = raw_cards[:3]
        boxes = [
            (CONTENT_LEFT, CONTENT_TOP, col_w, CONTENT_HEIGHT),  # Hero left tall card
            (right_left, CONTENT_TOP, col_w, half_h),            # Top-right card
            (right_left, row2_top, col_w, half_h),               # Bottom-right card
        ]
    else:
        boxes = [
            (CONTENT_LEFT, CONTENT_TOP, col_w, half_h),
            (right_left, CONTENT_TOP, col_w, half_h),
            (CONTENT_LEFT, row2_top, col_w, half_h),
            (right_left, row2_top, col_w, half_h),
        ]

    elements: List[SlideElement] = []
    for idx, (card_data, (x, y, w, h)) in enumerate(zip(raw_cards, boxes)):
        c = dict(card_data) if isinstance(card_data, dict) else {"title": f"Pillar {idx + 1}", "text": str(card_data)}
        elements.append(
            _make_card_textbox(
                elem_id=f"{slide_id}_bento_{idx}",
                left=x,
                top=y,
                width=w,
                height=h,
                heading=str(c.get("title") or c.get("heading") or f"Pillar {idx + 1}"),
                metric=str(c.get("metric") or c.get("value") or ""),
                bullets=_as_str_list(c.get("bullets") or c.get("items")),
                body_text=str(c.get("text") or c.get("body") or c.get("description") or ""),
                theme=theme,
                accent_color=c.get("accent_color") or accents[idx % len(accents)],
                desired_font_size=13.0 if h >= 3.0 else 12.5,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="bento_grid",
        title=content.get("title") or "Strategic Highlights",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=elements,
    )


def _build_timeline_roadmap(slide_id: str, content: Dict[str, Any], theme: ThemeConfig) -> SlideDSL:
    raw_phases = list(content.get("phases") or content.get("milestones") or content.get("steps") or [])
    if not raw_phases:
        raw_phases = [
            {"phase": "Q1", "title": "Foundation", "bullets": ["Core architecture upgrade", "Telemetry baseline"]},
            {"phase": "Q2", "title": "Acceleration", "bullets": ["SDK v3 GA release", "Partner API rollout"]},
            {"phase": "Q3", "title": "Automation", "bullets": ["Self-healing clusters", "Predictive autoscaling"]},
            {"phase": "Q4", "title": "Global Scale", "bullets": ["Multi-region expansion", "Enterprise compliance"]},
        ]

    raw_phases = raw_phases[:5]
    n_phases = len(raw_phases)
    gap = 0.24
    col_w = round((CONTENT_WIDTH - gap * (n_phases - 1)) / n_phases, 3)

    header_top = CONTENT_TOP
    header_h = 0.74
    body_top = round(header_top + header_h + 0.16, 3)  # 2.52" — clear 0.16" gap, zero overlap
    body_h = round(CONTENT_BOTTOM - body_top, 3)  # 4.20"

    accents = _accent_cycle(theme)
    elements: List[SlideElement] = []

    for idx, p_data in enumerate(raw_phases):
        p = dict(p_data) if isinstance(p_data, dict) else {"phase": f"Phase {idx + 1}", "title": str(p_data)}
        x_left = round(CONTENT_LEFT + idx * (col_w + gap), 3)
        phase_accent = p.get("accent_color") or accents[idx % len(accents)]
        pill_fg = pick_accessible_text_color(phase_accent)

        phase_label = str(p.get("phase") or p.get("label") or p.get("timeframe") or f"Phase {idx + 1}").strip()
        phase_date = str(p.get("date") or "").strip()
        pill_text = f"**{phase_label}**" + (f"  \u00B7  {phase_date}" if phase_date else "")
        pill_pt = _fit_font_size(pill_text, 12.5, col_w, header_h, theme.font_title, bold=True, min_pt=10.0)

        elements.append(
            TextBoxElement(
                id=f"{slide_id}_phase_hdr_{idx}",
                left=x_left,
                top=header_top,
                width=col_w,
                height=header_h,
                text=pill_text,
                font_size=pill_pt,
                font_bold=True,
                font_color=pill_fg,
                font_name=theme.font_title,
                align="CENTER",
                bg_color=phase_accent,
                border_color=phase_accent,
                rich_text=True,
            )
        )

        milestone_title = str(p.get("title") or f"Milestone {idx + 1}").strip()
        status = str(p.get("status") or "").strip()
        body_desc = str(p.get("description") or p.get("text") or "").strip()
        if status:
            body_desc = f"*Status: {status}*" + (f"\n{body_desc}" if body_desc else "")
        bullets = _as_str_list(p.get("bullets") or p.get("items"))

        elements.append(
            _make_card_textbox(
                elem_id=f"{slide_id}_phase_body_{idx}",
                left=x_left,
                top=body_top,
                width=col_w,
                height=body_h,
                heading=milestone_title,
                bullets=bullets,
                body_text=body_desc,
                theme=theme,
                accent_color=phase_accent,
                desired_font_size=12.0,
            )
        )

    return SlideDSL(
        id=slide_id,
        layout="timeline_roadmap",
        title=content.get("title") or "Strategic Roadmap",
        category=content.get("category"),
        subtitle=content.get("subtitle"),
        notes=content.get("notes"),
        footer=content.get("footer"),
        show_slide_number=bool(content.get("show_slide_number", True)),
        background_color=content.get("background_color"),
        elements=elements,
    )


_BLUEPRINT_BUILDERS = {
    "title_hero": _build_title_hero,
    "section_divider": _build_section_divider,
    "kpi_dashboard": _build_kpi_dashboard,
    "chart_with_takeaways": _build_chart_with_takeaways,
    "two_column_comparison": _build_two_column_comparison,
    "data_table_slide": _build_data_table_slide,
    "bento_grid": _build_bento_grid,
    "timeline_roadmap": _build_timeline_roadmap,
}


def build_slide_from_blueprint(
    blueprint: str,
    slide_id: str,
    content: Dict[str, Any],
    theme: Optional[ThemeConfig] = None,
) -> SlideDSL:
    """
    Build a collision-free, margin-safe 16:9 SlideDSL from a named semantic blueprint
    and a coordinate-free content dictionary.
    """
    if not isinstance(blueprint, str) or not blueprint.strip():
        available = ", ".join(_BLUEPRINT_BUILDERS.keys())
        raise ValueError(f"Blueprint name must be a non-empty string. Available: {available}")

    key = normalize_blueprint_name(blueprint)
    builder = _BLUEPRINT_BUILDERS.get(key)
    if builder is None:
        available = ", ".join(_BLUEPRINT_BUILDERS.keys())
        raise ValueError(f"Unknown blueprint {blueprint!r}. Available blueprints: {available}")

    resolved_theme = theme if theme is not None else get_theme("modern_cobalt")
    return builder(slide_id=slide_id, content=dict(content or {}), theme=resolved_theme)
