"""
markdown_parser.py - Intuitive Markdown-to-PPTX Parser & Zero-Coordinate Compiler.

Converts structured Markdown decks (with optional YAML-like frontmatter, `---`
slide separators, `<!-- layout: ... -->` / `<!-- notes: ... -->` directives,
`> KPI: Label | Value | Subtitle` callouts, GFM pipe tables, fenced ```chart
JSON blocks, and rich inline markdown) into collision-free PresentationDSL specs
powered by `layouts.py` and `themes.py`.
"""

from __future__ import annotations

import json
import re
from typing import Any, Dict, List, Optional, Tuple

from .compiler import PresentationCompiler
from .dsl import PresentationDSL, PresentationMeta, SlideDSL
from .layouts import (
    CONTENT_HEIGHT,
    CONTENT_LEFT,
    CONTENT_TOP,
    CONTENT_WIDTH,
    _build_chart_element,
    _make_card_textbox,
    build_slide_from_blueprint,
    normalize_blueprint_name,
)
from .themes import get_theme, normalize_theme_name

_FRONTMATTER_KV_RE = re.compile(r"^([A-Za-z_][A-Za-z0-9_-]*)\s*:\s*(.*)$")
_HTML_COMMENT_RE = re.compile(r"<!--(.*?)-->", re.DOTALL)
_DIRECTIVE_RE = re.compile(r"^\s*([A-Za-z_][A-Za-z0-9_-]*)\s*:\s*(.*)$", re.DOTALL)
_KPI_LINE_RE = re.compile(r"^>\s*KPI\s*:\s*(.+)$", re.IGNORECASE)
_TABLE_SEP_RE = re.compile(r"^\s*\|?[\s:-]+(?:\|[\s:-]+)+\|?\s*$")
_NESTED_BULLET_RE = re.compile(r"^(\s{2,})[-*]\s+(.*)$")
_TOP_BULLET_RE = re.compile(r"^[-*]\s+(.*)$")
_ORDERED_BULLET_RE = re.compile(r"^\d+\.\s+(.*)$")
_TIMELINE_PREFIX_RE = re.compile(
    r"^(?:q[1-4]|phase\s*\d+|step\s*\d+|stage\s*\d+|h[12]|week\s*\d+|month\s*\d+|20\d{2})\b",
    re.IGNORECASE,
)


def _strip_quotes(val: str) -> str:
    s = val.strip()
    if len(s) >= 2 and ((s[0] == '"' and s[-1] == '"') or (s[0] == "'" and s[-1] == "'")):
        return s[1:-1]
    return s


def _extract_frontmatter(text: str) -> Tuple[Dict[str, str], str]:
    """Extract optional leading YAML-like `--- ... ---` frontmatter block."""
    cleaned = text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = cleaned.split("\n")
    if not lines or lines[0].strip() != "---":
        return {}, cleaned

    fm: Dict[str, str] = {}
    end_idx: Optional[int] = None
    for idx in range(1, len(lines)):
        stripped = lines[idx].strip()
        if stripped == "---":
            end_idx = idx
            break
        if not stripped or stripped.startswith("#"):
            continue
        m = _FRONTMATTER_KV_RE.match(stripped)
        if not m:
            # Not valid frontmatter — treat whole document as normal markdown slides
            return {}, cleaned
        fm[m.group(1).strip().lower().replace("-", "_")] = _strip_quotes(m.group(2))

    if end_idx is None:
        return {}, cleaned

    remainder = "\n".join(lines[end_idx + 1 :])
    return fm, remainder


def _split_slides(body: str) -> List[str]:
    """Split Markdown document on horizontal `---` dividers outside fenced code blocks."""
    slides: List[str] = []
    current: List[str] = []
    in_fence = False

    for line in body.split("\n"):
        stripped = line.strip()
        if stripped.startswith("```"):
            in_fence = not in_fence
            current.append(line)
            continue

        if not in_fence and stripped == "---":
            chunk = "\n".join(current).strip()
            if chunk:
                slides.append(chunk)
            current = []
        else:
            current.append(line)

    tail = "\n".join(current).strip()
    if tail:
        slides.append(tail)
    return slides


def _parse_pipe_row(line: str) -> List[str]:
    stripped = line.strip()
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        stripped = stripped[:-1]
    return [cell.strip() for cell in stripped.split("|")]


def _split_phase_heading(heading: str, idx: int) -> Tuple[str, str]:
    for sep in ("|", "\u00B7", ":"):
        if sep in heading:
            left, right = heading.split(sep, 1)
            if left.strip() and right.strip():
                return left.strip(), right.strip()
    return f"Phase {idx + 1}", heading.strip()


def _parse_slide_block(raw_block: str) -> Dict[str, Any]:
    """Parse a single Markdown slide chunk into structured semantic content."""
    directives: Dict[str, str] = {}

    def _capture_comment(match: re.Match[str]) -> str:
        inner = match.group(1).strip()
        dm = _DIRECTIVE_RE.match(inner)
        if dm:
            key = dm.group(1).strip().lower().replace("-", "_")
            val = dm.group(2).strip()
            if key == "notes" and "notes" in directives:
                directives["notes"] = f"{directives['notes']}\n{val}"
            else:
                directives[key] = val
        return ""

    without_comments = _HTML_COMMENT_RE.sub(_capture_comment, raw_block)

    title: Optional[str] = None
    subtitle: Optional[str] = None
    kpis: List[Dict[str, Any]] = []
    insights: List[str] = []
    chart_spec: Optional[Dict[str, Any]] = None
    table_spec: Optional[Dict[str, Any]] = None
    top_bullets: List[str] = []
    top_paragraphs: List[str] = []
    subsections: List[Dict[str, Any]] = []
    current_sub: Optional[Dict[str, Any]] = None

    lines = without_comments.split("\n")
    idx = 0
    n_lines = len(lines)

    while idx < n_lines:
        raw_line = lines[idx]
        stripped = raw_line.strip()

        if not stripped:
            idx += 1
            continue

        # 1. Fenced code block (```chart or ```json)
        if stripped.startswith("```"):
            fence_lang = stripped[3:].strip().lower()
            code_lines: List[str] = []
            idx += 1
            while idx < n_lines and not lines[idx].strip().startswith("```"):
                code_lines.append(lines[idx])
                idx += 1
            idx += 1  # consume closing ```

            raw_code = "\n".join(code_lines).strip()
            if "chart" in fence_lang or fence_lang == "json":
                try:
                    parsed = json.loads(raw_code)
                    if isinstance(parsed, dict) and (
                        "chart" in fence_lang
                        or "series" in parsed
                        or "chart_type" in parsed
                    ):
                        chart_spec = parsed
                        continue
                except json.JSONDecodeError:
                    pass
            if raw_code:
                target_list = current_sub["paragraphs"] if current_sub is not None else top_paragraphs
                target_list.append(raw_code)
            continue

        # 2. Headings (# Title, ## Subtitle, ### Subsection)
        if stripped.startswith("### "):
            heading_text = stripped[4:].strip()
            current_sub = {"heading": heading_text, "bullets": [], "paragraphs": []}
            subsections.append(current_sub)
            idx += 1
            continue

        if stripped.startswith("## "):
            h2_text = stripped[3:].strip()
            if subtitle is None and current_sub is None:
                subtitle = h2_text
            else:
                current_sub = {"heading": h2_text, "bullets": [], "paragraphs": []}
                subsections.append(current_sub)
            idx += 1
            continue

        if stripped.startswith("# "):
            if title is None:
                title = stripped[2:].strip()
            elif subtitle is None:
                subtitle = stripped[2:].strip()
            idx += 1
            continue

        # 3. KPI callout (> KPI: Label | Value | Subtitle [| #Accent]) or Insight blockquote
        kpi_match = _KPI_LINE_RE.match(stripped)
        if kpi_match:
            parts = [p.strip() for p in kpi_match.group(1).split("|")]
            kpi_item: Dict[str, Any] = {
                "title": parts[0] if len(parts) >= 1 else "KPI",
                "value": parts[1] if len(parts) >= 2 else "--",
                "subtitle": parts[2] if len(parts) >= 3 else "",
            }
            if len(parts) >= 4 and parts[3].startswith("#"):
                kpi_item["accent_color"] = parts[3]
            kpis.append(kpi_item)
            idx += 1
            continue

        if stripped.startswith(">"):
            quote_text = stripped[1:].strip()
            if quote_text:
                insights.append(quote_text)
            idx += 1
            continue

        # 4. Markdown pipe table
        if (
            "|" in stripped
            and idx + 1 < n_lines
            and _TABLE_SEP_RE.match(lines[idx + 1])
        ):
            headers = _parse_pipe_row(stripped)
            idx += 2  # skip header + separator
            rows: List[List[str]] = []
            while idx < n_lines:
                row_line = lines[idx].strip()
                if not row_line or "|" not in row_line:
                    break
                row_cells = _parse_pipe_row(row_line)
                # Normalize row length to header count
                if len(row_cells) < len(headers):
                    row_cells.extend([""] * (len(headers) - len(row_cells)))
                rows.append(row_cells[: len(headers)])
                idx += 1
            table_spec = {"headers": headers, "rows": rows}
            continue

        # 5. Bullet lists (nested & top-level)
        nested_b = _NESTED_BULLET_RE.match(raw_line)
        if nested_b:
            entry = f"  - {nested_b.group(2).strip()}"
            if current_sub is not None:
                current_sub["bullets"].append(entry)
            else:
                top_bullets.append(entry)
            idx += 1
            continue

        top_b = _TOP_BULLET_RE.match(stripped)
        if top_b:
            entry = top_b.group(1).strip()
            if current_sub is not None:
                current_sub["bullets"].append(entry)
            else:
                top_bullets.append(entry)
            idx += 1
            continue

        ord_b = _ORDERED_BULLET_RE.match(stripped)
        if ord_b:
            entry = ord_b.group(1).strip()
            if current_sub is not None:
                current_sub["bullets"].append(entry)
            else:
                top_bullets.append(entry)
            idx += 1
            continue

        # 6. Plain paragraph text
        if current_sub is not None:
            current_sub["paragraphs"].append(stripped)
        else:
            top_paragraphs.append(stripped)
        idx += 1

    return {
        "directives": directives,
        "title": title,
        "subtitle": subtitle,
        "kpis": kpis,
        "insights": insights,
        "chart": chart_spec,
        "table": table_spec,
        "bullets": top_bullets,
        "paragraphs": top_paragraphs,
        "subsections": subsections,
    }


def _infer_layout(parsed: Dict[str, Any], slide_index: int, frontmatter: Dict[str, str]) -> str:
    directives = parsed["directives"]
    explicit = directives.get("layout") or directives.get("blueprint")
    if explicit:
        return normalize_blueprint_name(explicit)

    has_kpis = bool(parsed["kpis"])
    has_chart = parsed["chart"] is not None
    has_table = parsed["table"] is not None
    subs = parsed["subsections"]
    has_text = bool(parsed["bullets"] or parsed["paragraphs"] or parsed["insights"])

    if slide_index == 0 and not has_kpis and not has_chart and not has_table and not subs:
        if frontmatter or not parsed["bullets"]:
            return "title_hero"

    if has_kpis:
        return "kpi_dashboard"
    if has_chart:
        return "chart_with_takeaways" if (has_text or subs) else "_single_chart"
    if has_table:
        return "data_table_slide"
    if len(subs) == 2:
        return "two_column_comparison"
    if len(subs) >= 3:
        if any(_TIMELINE_PREFIX_RE.match(s["heading"]) for s in subs):
            return "timeline_roadmap"
        return "bento_grid"
    if not has_text and not subs and (parsed["title"] or parsed["subtitle"]):
        return "section_divider"
    return "_content_card"


def _build_slide_from_parsed(
    parsed: Dict[str, Any],
    slide_index: int,
    frontmatter: Dict[str, str],
    theme_cfg: Any,
) -> SlideDSL:
    slide_id = f"slide_{slide_index + 1}"
    directives = parsed["directives"]
    layout_name = _infer_layout(parsed, slide_index, frontmatter)

    category = (
        directives.get("category")
        or directives.get("eyebrow")
        or directives.get("badge")
        or None
    )
    notes = directives.get("notes")
    bg_color = (
        directives.get("background_color")
        or directives.get("background")
        or directives.get("bg")
        or None
    )
    footer = directives.get("footer") or frontmatter.get("footer") or None

    raw_show_num = directives.get("show_slide_number") or directives.get("slide_number")
    if raw_show_num is not None:
        show_slide_num: Optional[bool] = raw_show_num.strip().lower() not in ("false", "0", "no", "off")
    elif "show_slide_number" in frontmatter:
        show_slide_num = frontmatter["show_slide_number"].strip().lower() not in ("false", "0", "no", "off")
    else:
        show_slide_num = None

    title = parsed["title"] or (frontmatter.get("title") if slide_index == 0 else None)
    subtitle = parsed["subtitle"] or (frontmatter.get("subtitle") if slide_index == 0 else None)
    insight_text = " ".join(parsed["insights"]).strip()
    body_text = "\n".join(parsed["paragraphs"]).strip()
    subs = parsed["subsections"]

    base_content: Dict[str, Any] = {
        "title": title,
        "subtitle": subtitle,
        "category": category,
        "notes": notes,
        "footer": footer,
        "background_color": bg_color,
    }
    if show_slide_num is not None:
        base_content["show_slide_number"] = show_slide_num

    if layout_name == "title_hero":
        content = {
            **base_content,
            "eyebrow": category or frontmatter.get("eyebrow") or frontmatter.get("badge") or "",
            "headline": title or frontmatter.get("title") or "Executive Presentation",
            "subtitle": subtitle or body_text or frontmatter.get("subtitle") or "",
            "author": directives.get("author") or frontmatter.get("author") or "",
            "date": directives.get("date") or frontmatter.get("date") or "",
            "client": directives.get("client") or frontmatter.get("client") or "",
        }
        return build_slide_from_blueprint("title_hero", slide_id, content, theme=theme_cfg)

    if layout_name == "section_divider":
        sec_num = (
            directives.get("section")
            or directives.get("section_number")
            or f"{slide_index + 1:02d}"
        )
        content = {
            **base_content,
            "section_number": sec_num,
            "title": title or "Section Overview",
            "subtitle": subtitle or body_text or insight_text,
        }
        return build_slide_from_blueprint("section_divider", slide_id, content, theme=theme_cfg)

    if layout_name == "kpi_dashboard":
        content = {
            **base_content,
            "kpis": parsed["kpis"],
            "chart": parsed["chart"],
            "table": parsed["table"],
            "takeaways": parsed["bullets"] or (subs[0]["bullets"] if len(subs) == 1 else []),
            "takeaways_title": subs[0]["heading"] if len(subs) == 1 else "Executive Highlights",
            "summary": body_text or insight_text,
        }
        if len(subs) >= 2 and not parsed["chart"] and not parsed["table"]:
            content["left_column"] = {
                "title": subs[0]["heading"],
                "bullets": subs[0]["bullets"],
                "text": "\n".join(subs[0]["paragraphs"]),
            }
            content["right_column"] = {
                "title": subs[1]["heading"],
                "bullets": subs[1]["bullets"],
                "text": "\n".join(subs[1]["paragraphs"]),
            }
        return build_slide_from_blueprint("kpi_dashboard", slide_id, content, theme=theme_cfg)

    if layout_name == "chart_with_takeaways":
        takeaways = list(parsed["bullets"])
        takeaways_title = "Key Takeaways"
        extra_text = body_text
        if subs:
            takeaways_title = subs[0]["heading"]
            takeaways = list(subs[0]["bullets"]) + takeaways
            if subs[0]["paragraphs"]:
                extra_text = "\n".join(subs[0]["paragraphs"])
        if insight_text and not takeaways and not extra_text:
            extra_text = insight_text
        elif insight_text:
            takeaways.append(insight_text)
        content = {
            **base_content,
            "chart": parsed["chart"],
            "takeaways_title": takeaways_title,
            "takeaways": takeaways,
            "text": extra_text,
            "chart_position": directives.get("chart_position", "left"),
        }
        return build_slide_from_blueprint("chart_with_takeaways", slide_id, content, theme=theme_cfg)

    if layout_name == "two_column_comparison":
        if len(subs) >= 2:
            left_col = {
                "title": subs[0]["heading"],
                "bullets": subs[0]["bullets"],
                "text": "\n".join(subs[0]["paragraphs"]),
            }
            right_col = {
                "title": subs[1]["heading"],
                "bullets": subs[1]["bullets"],
                "text": "\n".join(subs[1]["paragraphs"]),
            }
        else:
            mid = max(1, len(parsed["bullets"]) // 2)
            left_col = {"title": "Current State", "bullets": parsed["bullets"][:mid]}
            right_col = {"title": "Target State", "bullets": parsed["bullets"][mid:]}
        content = {
            **base_content,
            "left": left_col,
            "right": right_col,
            "summary": insight_text or body_text,
        }
        return build_slide_from_blueprint("two_column_comparison", slide_id, content, theme=theme_cfg)

    if layout_name == "data_table_slide":
        content = {
            **base_content,
            "table": parsed["table"] or {},
            "insight": insight_text or body_text or (" ".join(parsed["bullets"]) if parsed["bullets"] else ""),
        }
        return build_slide_from_blueprint("data_table_slide", slide_id, content, theme=theme_cfg)

    if layout_name == "bento_grid":
        cards: List[Dict[str, Any]] = []
        for s in subs[:4]:
            h_raw = s["heading"]
            if "|" in h_raw:
                c_title, c_metric = [p.strip() for p in h_raw.split("|", 1)]
            else:
                c_title, c_metric = h_raw, ""
            cards.append(
                {
                    "title": c_title,
                    "metric": c_metric,
                    "bullets": s["bullets"],
                    "text": "\n".join(s["paragraphs"]),
                }
            )
        if not cards and parsed["bullets"]:
            for idx_b, b in enumerate(parsed["bullets"][:4]):
                cards.append({"title": f"Highlight {idx_b + 1}", "text": b})
        content = {
            **base_content,
            "cards": cards,
            "variant": directives.get("variant", ""),
        }
        return build_slide_from_blueprint("bento_grid", slide_id, content, theme=theme_cfg)

    if layout_name == "timeline_roadmap":
        phases: List[Dict[str, Any]] = []
        for idx_p, s in enumerate(subs[:5]):
            p_label, p_title = _split_phase_heading(s["heading"], idx_p)
            phases.append(
                {
                    "phase": p_label,
                    "title": p_title,
                    "bullets": s["bullets"],
                    "text": "\n".join(s["paragraphs"]),
                }
            )
        if not phases and parsed["bullets"]:
            for idx_p, b in enumerate(parsed["bullets"][:4]):
                p_label, p_title = _split_phase_heading(b, idx_p)
                phases.append({"phase": p_label, "title": p_title})
        content = {
            **base_content,
            "phases": phases,
        }
        return build_slide_from_blueprint("timeline_roadmap", slide_id, content, theme=theme_cfg)

    if layout_name == "_single_chart" and parsed["chart"] is not None:
        chart_el = _build_chart_element(
            f"{slide_id}_chart",
            parsed["chart"],
            CONTENT_LEFT,
            CONTENT_TOP,
            CONTENT_WIDTH,
            CONTENT_HEIGHT,
            theme_cfg,
        )
        return SlideDSL(
            id=slide_id,
            layout="chart",
            title=title or "Chart Analysis",
            category=category,
            subtitle=subtitle,
            notes=notes,
            footer=footer,
            show_slide_number=True if show_slide_num is None else show_slide_num,
            background_color=bg_color,
            elements=[chart_el],
        )

    # Fallback: clean executive content card slide
    heading = subs[0]["heading"] if subs else ""
    bullets = list(parsed["bullets"])
    paragraphs = list(parsed["paragraphs"])
    for s in subs:
        bullets.extend(s["bullets"])
        paragraphs.extend(s["paragraphs"])
    if insight_text:
        paragraphs.append(insight_text)

    card = _make_card_textbox(
        elem_id=f"{slide_id}_content",
        left=CONTENT_LEFT,
        top=CONTENT_TOP,
        width=CONTENT_WIDTH,
        height=CONTENT_HEIGHT,
        heading=heading,
        bullets=bullets,
        body_text="\n".join(paragraphs).strip(),
        theme=theme_cfg,
        accent_color=theme_cfg.primary_color,
        desired_font_size=14.0,
    )
    return SlideDSL(
        id=slide_id,
        layout="content",
        title=title or "Overview",
        category=category,
        subtitle=subtitle,
        notes=notes,
        footer=footer,
        show_slide_number=True if show_slide_num is None else show_slide_num,
        background_color=bg_color,
        elements=[card],
    )


def parse_markdown_to_dsl(
    markdown_text: str,
    *,
    theme: str = "modern_cobalt",
    template_path: Optional[str] = None,
) -> PresentationDSL:
    """
    Parse a Markdown presentation string into a validated, collision-free PresentationDSL.

    Supports optional YAML-like frontmatter, `---` slide separators, HTML directive
    comments (`<!-- layout: ... -->`, `<!-- notes: ... -->`, `<!-- category: ... -->`),
    `> KPI: Label | Value | Subtitle` rows, GFM pipe tables, fenced ```chart JSON blocks,
    and rich inline markdown formatting.
    """
    frontmatter, body = _extract_frontmatter(markdown_text or "")

    # Explicit non-default theme argument overrides frontmatter; otherwise honor frontmatter theme
    norm_arg_theme = normalize_theme_name(theme)
    if norm_arg_theme != "modern_cobalt":
        resolved_theme_name = norm_arg_theme
    elif frontmatter.get("theme"):
        resolved_theme_name = normalize_theme_name(frontmatter["theme"])
    else:
        resolved_theme_name = "modern_cobalt"

    theme_cfg = get_theme(resolved_theme_name)
    raw_slides = _split_slides(body)

    slides: List[SlideDSL] = []
    for idx, chunk in enumerate(raw_slides):
        parsed = _parse_slide_block(chunk)
        slides.append(_build_slide_from_parsed(parsed, idx, frontmatter, theme_cfg))

    if not slides:
        slides.append(
            build_slide_from_blueprint(
                "title_hero",
                "slide_1",
                {
                    "headline": frontmatter.get("title") or "Executive Presentation",
                    "subtitle": frontmatter.get("subtitle") or "",
                    "author": frontmatter.get("author") or "",
                    "date": frontmatter.get("date") or "",
                },
                theme=theme_cfg,
            )
        )

    deck_title = frontmatter.get("title") or (
        slides[0].title or "Executive Presentation"
    )
    resolved_template = template_path or frontmatter.get("template") or frontmatter.get("template_path") or None
    meta = PresentationMeta(
        title=deck_title,
        subtitle=frontmatter.get("subtitle", ""),
        client=frontmatter.get("client", ""),
        author=frontmatter.get("author", ""),
        date=frontmatter.get("date", ""),
        theme_preset=resolved_theme_name,
        theme=theme_cfg,
        template_path=resolved_template,
    )
    return PresentationDSL(meta=meta, slides=slides)


def compile_markdown_deck(
    markdown_text: str,
    output_pptx: str,
    *,
    theme: str = "modern_cobalt",
    auto_fix: bool = True,
    template_path: Optional[str] = None,
) -> Tuple[bool, str, PresentationDSL]:
    """
    Parse a Markdown deck into PresentationDSL and compile it directly into a `.pptx` file.

    Returns `(success, message, dsl)`.
    """
    dsl = parse_markdown_to_dsl(markdown_text, theme=theme, template_path=template_path)
    compiler = PresentationCompiler(dsl)
    ok, msg = compiler.compile(output_pptx, run_pre_check=True, auto_fix=auto_fix)
    return ok, msg, dsl
