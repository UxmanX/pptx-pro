"""
hydrator.py - Native `.potx` Loader & Corporate Master Template Hydration Engine.

Solves two real-world gaps in Python PowerPoint automation:
  1. Transparent `.potx` (and `.ppsx`) opening: `python-pptx` rejects `.potx` files
     because `[Content_Types].xml` declares `presentationml.template.main+xml`.
     `open_presentation()` normalizes that content type cleanly in memory with zero
     corruption to slide masters, layouts, themes, fonts, or media.
  2. True corporate template hydration (`hydrate_template`):
     - Inspects Slide Master layouts, native placeholder indices/types, `{{tag}}`
       tokens, and brand palette/fonts directly from `ppt/theme/theme1.xml`.
     - Hydrates existing template slides via formatting-preserving run-span
       `{{tag}}` / `<<tag>>` replacement across text boxes, groups, tables, and notes.
     - Instantiates new slides from the corporate template's own Slide Layouts and
       populates native placeholders (`TITLE`, `SUBTITLE`, `BODY`, `OBJECT`,
       `TABLE`, `CHART`, `PICTURE`) plus native editable OOXML charts, styled tables,
       rich inline markdown, and speaker notes using the corporate brand palette.
"""

from __future__ import annotations

import io
import json
import os
import re
import zipfile
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple, Union

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.util import Inches, Pt

from .dsl import (
    ChartElement,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TableElement,
    ThemeConfig,
    parse_element,
)

EMU_PER_INCH: float = 914400.0

_POTX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
)
_PPSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
)
_PPTX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
)

_TAG_TOKEN_RE = re.compile(r"(\{\{[^{}\r\n]+?\}\}|<<[^<>\r\n]+?>>)")

_TITLE_PH_TYPES = {
    PP_PLACEHOLDER.TITLE,
    PP_PLACEHOLDER.CENTER_TITLE,
    PP_PLACEHOLDER.VERTICAL_TITLE,
}
_SUBTITLE_PH_TYPES = {PP_PLACEHOLDER.SUBTITLE}
_BODY_PH_TYPES = {
    PP_PLACEHOLDER.BODY,
    PP_PLACEHOLDER.OBJECT,
    PP_PLACEHOLDER.VERTICAL_BODY,
    PP_PLACEHOLDER.VERTICAL_OBJECT,
}
_PICTURE_PH_TYPES = {PP_PLACEHOLDER.PICTURE}
_TABLE_PH_TYPES = {PP_PLACEHOLDER.TABLE, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY}
_CHART_PH_TYPES = {PP_PLACEHOLDER.CHART, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY}


# ---------------------------------------------------------------------------
# 1. Transparent .potx / .ppsx / .pptx Loader
# ---------------------------------------------------------------------------


def is_potx_archive(source_path: str) -> bool:
    """Return True if the OOXML archive declares a `.potx` template or `.ppsx` slideshow main type."""
    if not os.path.isfile(source_path) or not zipfile.is_zipfile(source_path):
        return False
    try:
        with zipfile.ZipFile(source_path, "r") as zf:
            if "[Content_Types].xml" not in zf.namelist():
                return False
            ct_xml = zf.read("[Content_Types].xml").decode("utf-8", errors="ignore")
            return _POTX_CONTENT_TYPE in ct_xml or _PPSX_CONTENT_TYPE in ct_xml
    except Exception:
        return False


def convert_potx_to_pptx_bytes(source_path: str) -> io.BytesIO:
    """
    Rewrite `[Content_Types].xml` in memory from `.potx`/`.ppsx` main content type
    to standard `.pptx` presentation main content type while preserving 100% of
    other archive entries, slide masters, themes, layouts, and media verbatim.
    """
    buf = io.BytesIO()
    with zipfile.ZipFile(source_path, "r") as zin:
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    text = raw.decode("utf-8")
                    text = text.replace(_POTX_CONTENT_TYPE, _PPTX_CONTENT_TYPE)
                    text = text.replace(_PPSX_CONTENT_TYPE, _PPTX_CONTENT_TYPE)
                    raw = text.encode("utf-8")
                zout.writestr(item, raw)
    buf.seek(0)
    return buf


def open_presentation(source_path: str) -> Presentation:
    """
    Open any `.pptx`, `.potx`, or `.ppsx` file as a `python-pptx` `Presentation`.

    Transparently converts `.potx`/`.ppsx` content types in memory so `python-pptx`
    loads corporate master templates without throwing content-type errors.
    """
    abs_path = os.path.abspath(source_path)
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Presentation file not found: {abs_path}")

    if is_potx_archive(abs_path):
        return Presentation(convert_potx_to_pptx_bytes(abs_path))
    return Presentation(abs_path)


# ---------------------------------------------------------------------------
# 2. Formatting-Preserving Run-Span Text & Tag Replacement
# ---------------------------------------------------------------------------


def _replace_in_paragraph_preserving_runs(
    paragraph: Any,
    pattern: re.Pattern[str],
    replacement: str,
) -> int:
    """
    Replace all regex matches across a paragraph's runs while preserving the font
    family, size, color, bold, and italic styling of each run — even when PowerPoint
    has split a word or `{{tag}}` across multiple `<a:r>` XML runs.
    """
    runs = list(paragraph.runs)
    if not runs:
        raw_text = paragraph.text or ""
        if not raw_text:
            return 0
        new_text, count = pattern.subn(replacement, raw_text)
        if count > 0:
            paragraph.text = new_text
        return count

    full_text = "".join(r.text or "" for r in runs)
    matches = list(pattern.finditer(full_text))
    if not matches:
        return 0

    # Compute character spans for each run
    run_spans: List[Tuple[int, int]] = []
    cursor = 0
    for r in runs:
        t = r.text or ""
        run_spans.append((cursor, cursor + len(t)))
        cursor += len(t)

    # Apply replacements from right to left so earlier run indices stay valid
    for match in reversed(matches):
        m_start, m_end = match.span()
        repl_val = match.expand(replacement)

        start_run_idx: Optional[int] = None
        end_run_idx: Optional[int] = None
        for idx, (r_start, r_end) in enumerate(run_spans):
            if start_run_idx is None and r_start <= m_start < r_end:
                start_run_idx = idx
            if r_start < m_end <= r_end:
                end_run_idx = idx
                break

        if start_run_idx is None or end_run_idx is None:
            continue

        s_r_start, _ = run_spans[start_run_idx]
        e_r_start, _ = run_spans[end_run_idx]
        s_local = m_start - s_r_start
        e_local = m_end - e_r_start

        if start_run_idx == end_run_idx:
            orig = runs[start_run_idx].text or ""
            runs[start_run_idx].text = orig[:s_local] + repl_val + orig[e_local:]
        else:
            start_orig = runs[start_run_idx].text or ""
            end_orig = runs[end_run_idx].text or ""
            runs[start_run_idx].text = start_orig[:s_local] + repl_val
            for mid_idx in range(start_run_idx + 1, end_run_idx):
                runs[mid_idx].text = ""
            runs[end_run_idx].text = end_orig[e_local:]

    return len(matches)


def replace_text_in_text_frame(
    text_frame: Any,
    find: str,
    replace: str,
    *,
    case_sensitive: bool = True,
    regex: bool = False,
) -> int:
    """Replace occurrences in every paragraph of a text frame while preserving run styles."""
    if not find:
        return 0
    flags = 0 if case_sensitive else re.IGNORECASE
    pat_str = find if regex else re.escape(find)
    pattern = re.compile(pat_str, flags)
    # Escape backreferences when not in regex mode so `match.expand` stays literal
    safe_repl = replace if regex else replace.replace("\\", "\\\\")

    total = 0
    for para in text_frame.paragraphs:
        total += _replace_in_paragraph_preserving_runs(para, pattern, safe_repl)
    return total


def _iter_shapes_recursive(shapes: Any) -> List[Any]:
    """Yield every shape including nested shapes inside group shapes."""
    result: List[Any] = []
    for shape in shapes:
        result.append(shape)
        try:
            if hasattr(shape, "shapes"):
                result.extend(_iter_shapes_recursive(shape.shapes))
        except Exception:
            pass
    return result


def replace_text_in_slide(
    slide: Any,
    find: str,
    replace: str,
    *,
    case_sensitive: bool = True,
    regex: bool = False,
    include_tables: bool = True,
    include_notes: bool = True,
) -> int:
    """Replace occurrences across all shapes, group shapes, tables, and notes on a slide."""
    count = 0
    for shape in _iter_shapes_recursive(slide.shapes):
        try:
            if getattr(shape, "has_table", False):
                if include_tables:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            count += replace_text_in_text_frame(
                                cell.text_frame,
                                find,
                                replace,
                                case_sensitive=case_sensitive,
                                regex=regex,
                            )
                continue
        except Exception:
            pass

        try:
            if getattr(shape, "has_text_frame", False):
                count += replace_text_in_text_frame(
                    shape.text_frame,
                    find,
                    replace,
                    case_sensitive=case_sensitive,
                    regex=regex,
                )
        except Exception:
            pass

    if include_notes:
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                count += replace_text_in_text_frame(
                    slide.notes_slide.notes_text_frame,
                    find,
                    replace,
                    case_sensitive=case_sensitive,
                    regex=regex,
                )
        except Exception:
            pass

    return count


def apply_tag_replacements_to_slide(slide: Any, tags: Dict[str, Any]) -> int:
    """
    Replace template tags on a slide with run-level formatting preservation.

    Accepts both wrapped keys (`"{{client}}"`, `"<<date>>"`) and bare keys
    (`"client"` automatically matches `{{client}}`, `{{ client }}`, and `<<client>>`).
    """
    total = 0
    for raw_key, raw_val in tags.items():
        val = "" if raw_val is None else str(raw_val)
        key = str(raw_key).strip()
        if not key:
            continue
        if (key.startswith("{{") and key.endswith("}}")) or (
            key.startswith("<<") and key.endswith(">>")
        ):
            total += replace_text_in_slide(slide, key, val)
        else:
            # Match {{key}}, {{ key }}, and <<key>> while keeping `val` strictly literal
            escaped = re.escape(key)
            pat = rf"(?:\{{\{{\s*{escaped}\s*\}}\}}|<<\s*{escaped}\s*>>)"
            safe_val = val.replace("\\", "\\\\")
            total += replace_text_in_slide(slide, pat, safe_val, regex=True)
    return total


def scan_template_tags_in_presentation(prs: Presentation) -> List[str]:
    """Scan all slides, tables, and speaker notes for `{{tag}}` and `<<tag>>` tokens."""
    found: Set[str] = set()
    for slide in prs.slides:
        for shape in _iter_shapes_recursive(slide.shapes):
            try:
                if getattr(shape, "has_table", False):
                    for row in shape.table.rows:
                        for cell in row.cells:
                            for m in _TAG_TOKEN_RE.findall(cell.text or ""):
                                found.add(m.strip())
                    continue
            except Exception:
                pass
            try:
                if getattr(shape, "has_text_frame", False):
                    for m in _TAG_TOKEN_RE.findall(shape.text_frame.text or ""):
                        found.add(m.strip())
            except Exception:
                pass
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                for m in _TAG_TOKEN_RE.findall(slide.notes_slide.notes_text_frame.text or ""):
                    found.add(m.strip())
        except Exception:
            pass
    return sorted(found)


# ---------------------------------------------------------------------------
# 3. Corporate Theme Extraction & Layout Placeholder Discovery
# ---------------------------------------------------------------------------


def extract_template_theme_config(template_path: str) -> Tuple[ThemeConfig, Dict[str, str], Dict[str, str]]:
    """
    Extract real brand theme colors and fonts from `ppt/theme/theme*.xml` and build
    a `ThemeConfig` harmonized with the corporate master template.
    """
    from .linter import _extract_theme_info_from_zip
    from .themes import ensure_accessible_fg, is_dark_color

    theme_colors: Dict[str, str] = {}
    theme_fonts: Dict[str, str] = {}
    if os.path.isfile(template_path) and zipfile.is_zipfile(template_path):
        with zipfile.ZipFile(template_path, "r") as zf:
            theme_colors, theme_fonts = _extract_theme_info_from_zip(zf)

    bg_hex = theme_colors.get("lt1", "#FFFFFF")
    dark_canvas = is_dark_color(bg_hex)
    primary_hex = theme_colors.get("accent1", "#2563EB")
    secondary_hex = theme_colors.get("dk2", theme_colors.get("dk1", "#0F172A"))
    accent_hex = theme_colors.get("accent2", theme_colors.get("accent3", "#0EA5E9"))
    text_pri = ensure_accessible_fg(theme_colors.get("dk1", "#0F172A"), bg_hex)
    text_sec = ensure_accessible_fg(
        theme_colors.get("dk2", "#64748B" if not dark_canvas else "#CBD5E1"),
        bg_hex,
    )
    card_bg = theme_colors.get("lt2", "#1E293B" if dark_canvas else "#F8FAFC")
    card_border = "#334155" if dark_canvas else "#E2E8F0"

    cfg = ThemeConfig(
        primary_color=primary_hex,
        secondary_color=secondary_hex,
        accent_color=accent_hex,
        background_color=bg_hex,
        card_bg_color=card_bg,
        card_border_color=card_border,
        text_primary_color=text_pri,
        text_secondary_color=text_sec,
        font_title=theme_fonts.get("major") or "Segoe UI",
        font_body=theme_fonts.get("minor") or "Segoe UI",
    )
    return cfg, theme_colors, theme_fonts


def extract_layout_placeholders(layout: Any) -> List[Dict[str, Any]]:
    """Return structured placeholder metadata for a single `SlideLayout`."""
    items: List[Dict[str, Any]] = []
    for ph in layout.placeholders:
        try:
            ph_fmt = ph.placeholder_format
            ph_idx = int(ph_fmt.idx)
            ph_type = ph_fmt.type.name if hasattr(ph_fmt.type, "name") else str(ph_fmt.type)
        except Exception:
            ph_idx = -1
            ph_type = "UNKNOWN"
        try:
            left_in = round(float(ph.left) / EMU_PER_INCH, 3) if ph.left is not None else 0.0
            top_in = round(float(ph.top) / EMU_PER_INCH, 3) if ph.top is not None else 0.0
            w_in = round(float(ph.width) / EMU_PER_INCH, 3) if ph.width is not None else 0.0
            h_in = round(float(ph.height) / EMU_PER_INCH, 3) if ph.height is not None else 0.0
        except Exception:
            left_in = top_in = w_in = h_in = 0.0

        items.append(
            {
                "idx": ph_idx,
                "name": str(getattr(ph, "name", f"Placeholder {ph_idx}")),
                "placeholder_type": ph_type,
                "left": left_in,
                "top": top_in,
                "width": w_in,
                "height": h_in,
            }
        )
    items.sort(key=lambda d: d["idx"])
    return items


def inspect_template(template_path: str) -> Dict[str, Any]:
    """
    Inspect a `.potx` or `.pptx` corporate template: slide masters, layouts with
    native placeholder maps, existing slides, `{{tag}}` tokens, and extracted theme.
    """
    abs_path = os.path.abspath(template_path)
    potx_flag = is_potx_archive(abs_path)
    theme_cfg, theme_colors, theme_fonts = extract_template_theme_config(abs_path)
    prs = open_presentation(abs_path)

    slide_w_in = round(float(prs.slide_width) / EMU_PER_INCH, 4)
    slide_h_in = round(float(prs.slide_height) / EMU_PER_INCH, 4)

    layouts_flat: List[Dict[str, Any]] = []
    for l_idx, layout in enumerate(prs.slide_layouts):
        phs = extract_layout_placeholders(layout)
        layouts_flat.append(
            {
                "index": l_idx,
                "name": getattr(layout, "name", None) or f"Layout {l_idx + 1}",
                "placeholder_count": len(phs),
                "placeholders": phs,
            }
        )

    tags = scan_template_tags_in_presentation(prs)
    return {
        "template_path": abs_path,
        "is_potx": potx_flag,
        "slide_width_in": slide_w_in,
        "slide_height_in": slide_h_in,
        "existing_slide_count": len(prs.slides),
        "layout_count": len(layouts_flat),
        "layouts": layouts_flat,
        "template_tags": tags,
        "theme_colors": theme_colors,
        "theme_fonts": theme_fonts,
        "derived_theme": theme_cfg.to_dict(),
    }


# ---------------------------------------------------------------------------
# 4. Placeholder & Layout Hydration Helpers
# ---------------------------------------------------------------------------


def _remove_slide_cleanly(prs: Presentation, slide_zero_idx: int) -> None:
    """Delete a slide by 0-based index and drop its OPC relationship cleanly."""
    sld_id_lst = prs.slides._sldIdLst
    sld_id = sld_id_lst[slide_zero_idx]
    r_id = sld_id.rId
    prs.part.drop_rel(r_id)
    sld_id_lst.remove(sld_id)


def find_slide_layout(
    prs: Presentation,
    layout_ref: Optional[Union[str, int]] = None,
    *,
    prefer_title_slide: bool = False,
    prefer_blank: bool = False,
) -> Any:
    """Resolve a SlideLayout by integer index, exact name, case-insensitive substring, or smart fallback."""
    layouts = list(prs.slide_layouts)
    if not layouts:
        raise ValueError("Presentation contains no slide layouts.")

    if isinstance(layout_ref, int):
        if 0 <= layout_ref < len(layouts):
            return layouts[layout_ref]
        raise IndexError(
            f"layout_index {layout_ref} out of range (0..{len(layouts) - 1})."
        )

    if isinstance(layout_ref, str) and layout_ref.strip():
        needle = layout_ref.strip().lower()
        # 1. Exact case-insensitive match
        for lay in layouts:
            if (getattr(lay, "name", "") or "").strip().lower() == needle:
                return lay
        # 2. Substring match
        for lay in layouts:
            if needle in (getattr(lay, "name", "") or "").strip().lower():
                return lay
        # 3. Numeric string fallback
        if needle.isdigit():
            idx = int(needle)
            if 0 <= idx < len(layouts):
                return layouts[idx]
        available = [getattr(lay, "name", f"Layout {i}") for i, lay in enumerate(layouts)]
        raise ValueError(
            f"Slide layout {layout_ref!r} not found. Available layouts: {available}"
        )

    if prefer_blank:
        for lay in layouts:
            if (getattr(lay, "name", "") or "").strip().lower() == "blank":
                return lay
        return layouts[6] if len(layouts) > 6 else layouts[-1]

    if prefer_title_slide:
        for lay in layouts:
            name_low = (getattr(lay, "name", "") or "").strip().lower()
            if "title slide" in name_low or name_low == "title":
                return lay
        return layouts[0]

    # Default content layout: prefer "Title and Content", else first layout with title + body
    for lay in layouts:
        if "title and content" in (getattr(lay, "name", "") or "").strip().lower():
            return lay
    for lay in layouts:
        ph_types = {
            ph.placeholder_format.type
            for ph in lay.placeholders
            if hasattr(ph, "placeholder_format")
        }
        if (ph_types & _TITLE_PH_TYPES) and (ph_types & _BODY_PH_TYPES):
            return lay
    return layouts[1] if len(layouts) > 1 else layouts[0]


def _find_placeholder_on_slide(
    slide: Any,
    *,
    allowed_types: Optional[Set[Any]] = None,
    idx: Optional[int] = None,
    name: Optional[str] = None,
    used_indices: Optional[Set[int]] = None,
) -> Optional[Any]:
    """Find a placeholder shape on a slide by explicit idx, name, or placeholder type."""
    used = used_indices or set()
    placeholders = list(slide.placeholders)

    if idx is not None:
        for ph in placeholders:
            if int(ph.placeholder_format.idx) == idx:
                return ph
        return None

    if name is not None:
        needle = name.strip().lower()
        for ph in placeholders:
            if (ph.name or "").strip().lower() == needle:
                return ph
        for ph in placeholders:
            if needle in (ph.name or "").strip().lower():
                return ph
        return None

    if allowed_types:
        for ph in placeholders:
            ph_idx = int(ph.placeholder_format.idx)
            if ph_idx in used:
                continue
            if ph.placeholder_format.type in allowed_types:
                return ph
    return None


def _populate_placeholder_text(
    shape: Any,
    value: Union[str, Sequence[str]],
    *,
    rich_text: bool = True,
    preserve_master_style: bool = True,
) -> None:
    """
    Fill a native placeholder's text frame while letting PowerPoint inherit master
    typography (font family, size, color, bullet styles) when `preserve_master_style=True`.
    """
    from .compiler import _NESTED_BULLET_PATTERN, _TOP_BULLET_PATTERN, parse_rich_text_runs

    tf = shape.text_frame
    tf.word_wrap = True

    lines: List[str] = []
    if isinstance(value, str):
        lines = value.splitlines() or [""]
    else:
        lines = [str(item) for item in value] or [""]

    # Capture existing run formatting if present on first paragraph before clearing
    captured_font_name: Optional[str] = None
    captured_font_size: Optional[Any] = None
    captured_font_color: Optional[Any] = None
    captured_bold: Optional[bool] = None
    captured_italic: Optional[bool] = None
    if preserve_master_style and tf.paragraphs:
        p0 = tf.paragraphs[0]
        src_font = p0.runs[0].font if p0.runs else p0.font
        captured_font_name = src_font.name
        captured_font_size = src_font.size
        captured_bold = src_font.bold
        captured_italic = src_font.italic
        try:
            if src_font.color and src_font.color.type is not None and src_font.color.rgb is not None:
                captured_font_color = src_font.color.rgb
        except Exception:
            captured_font_color = None

    tf.clear()
    for line_idx, raw_line in enumerate(lines):
        p = tf.paragraphs[0] if line_idx == 0 else tf.add_paragraph()
        text = raw_line
        level = 0
        if rich_text:
            nested = _NESTED_BULLET_PATTERN.match(text)
            if nested:
                level = 1
                text = nested.group(2)
            else:
                top_b = _TOP_BULLET_PATTERN.match(text)
                if top_b:
                    text = top_b.group(1)
        p.level = level

        segments = parse_rich_text_runs(text) if rich_text else [(text, False, False, False)]
        for seg_text, is_bold, is_italic, is_code in segments:
            if not seg_text and len(segments) > 1:
                continue
            run = p.add_run()
            run.text = seg_text
            if captured_font_name and not is_code:
                run.font.name = captured_font_name
            elif is_code:
                run.font.name = "Consolas"
            if captured_font_size is not None:
                run.font.size = captured_font_size
            if captured_font_color is not None:
                run.font.color.rgb = captured_font_color
            if is_bold or captured_bold is True:
                run.font.bold = True
            if is_italic or captured_italic is True:
                run.font.italic = True


def _insert_table_in_box(
    slide: Any,
    table_spec: Dict[str, Any],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    theme: ThemeConfig,
) -> None:
    """Render a styled TableElement inside the given bounding box using the template theme."""
    from .compiler import PresentationCompiler

    t_data = dict(table_spec)
    t_data.setdefault("id", "hydrated_table")
    t_data["type"] = "table"
    t_data["left"] = left_in
    t_data["top"] = top_in
    t_data["width"] = width_in
    t_data["height"] = height_in
    table_elem = TableElement.model_validate(t_data)
    meta = PresentationMeta(theme=theme)
    compiler = PresentationCompiler(PresentationDSL(meta=meta, slides=[]))
    compiler._render_element(slide, table_elem, meta, None)


def _insert_chart_in_box(
    slide: Any,
    chart_spec: Dict[str, Any],
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    theme: ThemeConfig,
) -> None:
    """Render a native editable OOXML ChartElement inside the given bounding box."""
    from .compiler import PresentationCompiler

    c_data = dict(chart_spec)
    c_data.setdefault("id", "hydrated_chart")
    c_data["type"] = "chart"
    c_data.setdefault("render_mode", "native")
    c_data["left"] = left_in
    c_data["top"] = top_in
    c_data["width"] = width_in
    c_data["height"] = height_in
    chart_elem = ChartElement.model_validate(c_data)
    meta = PresentationMeta(theme=theme)
    compiler = PresentationCompiler(PresentationDSL(meta=meta, slides=[]))
    compiler._render_element(slide, chart_elem, meta, None)


def _remove_shape_element(shape: Any) -> None:
    """Remove a shape's underlying XML node from its parent spTree cleanly."""
    el = getattr(shape, "_element", None)
    if el is not None:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def _fit_box_preserving_aspect(
    image_path: str,
    left_in: float,
    top_in: float,
    box_w_in: float,
    box_h_in: float,
) -> Tuple[float, float, float, float]:
    """Fit an image proportionally inside a target box, centered without stretching."""
    try:
        from PIL import Image

        with Image.open(image_path) as img:
            px_w, px_h = img.size
        if px_w > 0 and px_h > 0 and box_w_in > 0 and box_h_in > 0:
            img_ratio = float(px_w) / float(px_h)
            box_ratio = float(box_w_in) / float(box_h_in)
            if img_ratio >= box_ratio:
                fit_w = box_w_in
                fit_h = box_w_in / img_ratio
            else:
                fit_h = box_h_in
                fit_w = box_h_in * img_ratio
            fit_left = left_in + (box_w_in - fit_w) / 2.0
            fit_top = top_in + (box_h_in - fit_h) / 2.0
            return (fit_left, fit_top, fit_w, fit_h)
    except Exception:
        pass
    return (left_in, top_in, box_w_in, box_h_in)


def _insert_picture_in_placeholder_or_box(
    slide: Any,
    image_path: str,
    placeholder: Optional[Any],
    fallback_box: Tuple[float, float, float, float],
) -> None:
    """Insert an image into a PICTURE placeholder (if supported) or letterbox-fitted within a target box."""
    abs_img = os.path.abspath(image_path)
    if not os.path.isfile(abs_img):
        raise FileNotFoundError(f"Image file not found: {abs_img}")

    if placeholder is not None and hasattr(placeholder, "insert_picture"):
        try:
            placeholder.insert_picture(abs_img)
            return
        except Exception:
            pass

    if placeholder is not None:
        left_in = float(placeholder.left) / EMU_PER_INCH
        top_in = float(placeholder.top) / EMU_PER_INCH
        w_in = float(placeholder.width) / EMU_PER_INCH
        h_in = float(placeholder.height) / EMU_PER_INCH
        _remove_shape_element(placeholder)
    else:
        left_in, top_in, w_in, h_in = fallback_box

    fit_left, fit_top, fit_w, fit_h = _fit_box_preserving_aspect(abs_img, left_in, top_in, w_in, h_in)
    slide.shapes.add_picture(
        abs_img,
        Inches(fit_left),
        Inches(fit_top),
        width=Inches(fit_w),
        height=Inches(fit_h),
    )


def hydrate_slide_content(
    slide: Any,
    slide_spec: Dict[str, Any],
    *,
    theme: ThemeConfig,
    slide_w_in: float,
    slide_h_in: float,
) -> Tuple[int, int]:
    """
    Populate a slide's native placeholders, tags, tables, charts, images, extra DSL
    elements, and speaker notes.

    Returns `(placeholders_filled_count, tags_replaced_count)`.
    """
    from .compiler import PresentationCompiler

    placeholders_filled = 0
    tags_replaced = 0
    used_ph_indices: Set[int] = set()
    rich_text = bool(slide_spec.get("rich_text", True))

    # 1. Explicit placeholder map (`placeholders`: {idx_or_name: value})
    raw_phs = slide_spec.get("placeholders") or {}
    if isinstance(raw_phs, dict):
        for ph_key, ph_val in raw_phs.items():
            key_str = str(ph_key).strip()
            ph = (
                _find_placeholder_on_slide(slide, idx=int(key_str))
                if key_str.isdigit()
                else _find_placeholder_on_slide(slide, name=key_str)
            )
            if ph is None:
                continue
            used_ph_indices.add(int(ph.placeholder_format.idx))
            if isinstance(ph_val, dict):
                ph_box = (
                    float(ph.left) / EMU_PER_INCH,
                    float(ph.top) / EMU_PER_INCH,
                    float(ph.width) / EMU_PER_INCH,
                    float(ph.height) / EMU_PER_INCH,
                )
                if "table" in ph_val:
                    _remove_shape_element(ph)
                    _insert_table_in_box(slide, ph_val["table"], *ph_box, theme)
                elif "chart" in ph_val:
                    _remove_shape_element(ph)
                    _insert_chart_in_box(slide, ph_val["chart"], *ph_box, theme)
                elif "image_path" in ph_val:
                    _insert_picture_in_placeholder_or_box(slide, ph_val["image_path"], ph, ph_box)
                elif "bullets" in ph_val:
                    _populate_placeholder_text(ph, ph_val["bullets"], rich_text=rich_text)
                elif "text" in ph_val:
                    _populate_placeholder_text(ph, str(ph_val["text"]), rich_text=rich_text)
            else:
                _populate_placeholder_text(ph, ph_val, rich_text=rich_text)
            placeholders_filled += 1

    # 2. Semantic title placeholder
    if slide_spec.get("title") is not None:
        title_ph = _find_placeholder_on_slide(
            slide, allowed_types=_TITLE_PH_TYPES, used_indices=used_ph_indices
        )
        if title_ph is not None:
            used_ph_indices.add(int(title_ph.placeholder_format.idx))
            _populate_placeholder_text(title_ph, str(slide_spec["title"]), rich_text=rich_text)
            placeholders_filled += 1
        else:
            tb = slide.shapes.add_textbox(
                Inches(0.65), Inches(0.45), Inches(max(4.0, slide_w_in - 1.3)), Inches(0.6)
            )
            _populate_placeholder_text(tb, str(slide_spec["title"]), rich_text=rich_text)
            if tb.text_frame.paragraphs:
                for run in tb.text_frame.paragraphs[0].runs:
                    run.font.size = Pt(24)
                    run.font.bold = True

    # 3. Semantic subtitle placeholder
    if slide_spec.get("subtitle") is not None:
        sub_ph = _find_placeholder_on_slide(
            slide, allowed_types=_SUBTITLE_PH_TYPES, used_indices=used_ph_indices
        )
        if sub_ph is not None:
            used_ph_indices.add(int(sub_ph.placeholder_format.idx))
            _populate_placeholder_text(sub_ph, str(slide_spec["subtitle"]), rich_text=rich_text)
            placeholders_filled += 1
        else:
            # Fallback to first unused body placeholder on title-like slides
            body_fallback = _find_placeholder_on_slide(
                slide, allowed_types=_BODY_PH_TYPES, used_indices=used_ph_indices
            )
            if body_fallback is not None and slide_spec.get("body") is None and slide_spec.get("bullets") is None:
                used_ph_indices.add(int(body_fallback.placeholder_format.idx))
                _populate_placeholder_text(body_fallback, str(slide_spec["subtitle"]), rich_text=rich_text)
                placeholders_filled += 1

    # 4. Semantic body / bullets placeholder
    body_val = slide_spec.get("body")
    if body_val is None and slide_spec.get("bullets") is not None:
        body_val = slide_spec["bullets"]
    if body_val is not None:
        body_ph = _find_placeholder_on_slide(
            slide, allowed_types=_BODY_PH_TYPES, used_indices=used_ph_indices
        )
        if body_ph is not None:
            used_ph_indices.add(int(body_ph.placeholder_format.idx))
            _populate_placeholder_text(body_ph, body_val, rich_text=rich_text)
            placeholders_filled += 1
        else:
            tb = slide.shapes.add_textbox(
                Inches(0.65),
                Inches(1.55),
                Inches(max(4.0, slide_w_in - 1.3)),
                Inches(max(2.0, slide_h_in - 2.3)),
            )
            _populate_placeholder_text(tb, body_val, rich_text=rich_text)

    has_table = isinstance(slide_spec.get("table"), dict)
    has_chart = isinstance(slide_spec.get("chart"), dict)
    has_picture = isinstance(slide_spec.get("picture") or slide_spec.get("image_path"), str) and bool(
        (slide_spec.get("picture") or slide_spec.get("image_path") or "").strip()
    )
    usable_w = max(4.0, slide_w_in - 1.3)
    usable_h = max(2.2, slide_h_in - 2.5)
    split_gap = 0.35
    left_w = round((usable_w - split_gap) * 0.52, 3)
    right_left = round(0.65 + left_w + split_gap, 3)
    right_w = round(max(2.2, usable_w - left_w - split_gap), 3)

    table_used_left_fallback = False
    chart_used_right_fallback = False

    # 5. Table into TABLE/OBJECT placeholder or safe content region
    if has_table:
        tbl_ph = _find_placeholder_on_slide(
            slide, allowed_types=_TABLE_PH_TYPES, used_indices=used_ph_indices
        )
        if tbl_ph is not None:
            used_ph_indices.add(int(tbl_ph.placeholder_format.idx))
            box = (
                float(tbl_ph.left) / EMU_PER_INCH,
                float(tbl_ph.top) / EMU_PER_INCH,
                float(tbl_ph.width) / EMU_PER_INCH,
                float(tbl_ph.height) / EMU_PER_INCH,
            )
            _remove_shape_element(tbl_ph)
            placeholders_filled += 1
        elif has_chart or has_picture:
            box = (0.65, 1.65, left_w, usable_h)
            table_used_left_fallback = True
        else:
            box = (0.65, 1.65, usable_w, usable_h)
        _insert_table_in_box(slide, slide_spec["table"], *box, theme)

    # 6. Native editable OOXML Chart into CHART/OBJECT placeholder or safe content region
    if has_chart:
        ch_ph = _find_placeholder_on_slide(
            slide, allowed_types=_CHART_PH_TYPES, used_indices=used_ph_indices
        )
        if ch_ph is not None:
            used_ph_indices.add(int(ch_ph.placeholder_format.idx))
            box = (
                float(ch_ph.left) / EMU_PER_INCH,
                float(ch_ph.top) / EMU_PER_INCH,
                float(ch_ph.width) / EMU_PER_INCH,
                float(ch_ph.height) / EMU_PER_INCH,
            )
            _remove_shape_element(ch_ph)
            placeholders_filled += 1
        elif table_used_left_fallback:
            box = (right_left, 1.65, right_w, usable_h)
            chart_used_right_fallback = True
        elif has_picture:
            box = (0.65, 1.65, left_w, usable_h)
        else:
            box = (0.65, 1.65, usable_w, usable_h)
        _insert_chart_in_box(slide, slide_spec["chart"], *box, theme)

    # 7. Picture into PICTURE placeholder or non-overlapping fallback box
    img_path = slide_spec.get("picture") or slide_spec.get("image_path")
    if isinstance(img_path, str) and img_path.strip():
        pic_ph = _find_placeholder_on_slide(
            slide, allowed_types=_PICTURE_PH_TYPES, used_indices=used_ph_indices
        )
        if pic_ph is not None:
            used_ph_indices.add(int(pic_ph.placeholder_format.idx))
            placeholders_filled += 1
        if chart_used_right_fallback:
            half_h = round(max(1.2, (usable_h - 0.25) / 2.0), 3)
            fallback = (right_left, round(1.65 + half_h + 0.25, 3), right_w, half_h)
        else:
            fallback = (right_left, 1.65, right_w, usable_h)
        _insert_picture_in_placeholder_or_box(slide, img_path, pic_ph, fallback)

    # 8. Optional extra PresentationDSL elements rendered onto the corporate slide
    extra_elements = slide_spec.get("elements") or []
    if extra_elements:
        meta = PresentationMeta(
            slide_width=slide_w_in,
            slide_height=slide_h_in,
            theme=theme,
        )
        compiler = PresentationCompiler(PresentationDSL(meta=meta, slides=[]))
        dummy_slide = SlideDSL(id="hydrated_extra", show_slide_number=False)
        for raw_el in extra_elements:
            elem = parse_element(raw_el)
            compiler._render_element(slide, elem, meta, dummy_slide)

    # 9. Slide-local tags
    if isinstance(slide_spec.get("tags"), dict) and slide_spec["tags"]:
        tags_replaced += apply_tag_replacements_to_slide(slide, slide_spec["tags"])

    # 10. Speaker notes
    if slide_spec.get("notes"):
        notes_frame = slide.notes_slide.notes_text_frame
        if notes_frame is not None:
            notes_frame.text = str(slide_spec["notes"]).strip()

    return placeholders_filled, tags_replaced


# ---------------------------------------------------------------------------
# 5. Main Public API: hydrate_template
# ---------------------------------------------------------------------------


def hydrate_template(
    template_path: str,
    output_pptx: str,
    hydration_spec: Union[str, Dict[str, Any]],
    *,
    run_lint: bool = True,
) -> Dict[str, Any]:
    """
    Hydrate a corporate `.potx` or `.pptx` master template into a production `.pptx` deck.

    Supports:
      - Native `.potx` templates (automatic in-memory content-type normalization)
      - Global `{{tag}}` / `<<tag>>` replacement across kept template slides
        (formatting-preserving across split XML runs, tables, groups, and notes)
      - Selective keeping/removing of pre-existing sample slides (`keep_existing_slides`
        or 1-based `keep_slide_indices`)
      - Per-slide updates on kept template slides (`existing_slide_updates`)
      - Instantiating new slides from the corporate template's Slide Layouts and
        populating native placeholders (`title`, `subtitle`, `body`, `placeholders`,
        `table`, `chart`, `picture`, `elements`, `notes`) harmonized with the
        template's extracted `ppt/theme/theme1.xml` colors and fonts.
    """
    abs_template = os.path.abspath(template_path)
    if not os.path.isfile(abs_template):
        raise FileNotFoundError(f"Template file not found: {abs_template}")

    if isinstance(hydration_spec, str):
        stripped = hydration_spec.strip()
        if stripped.startswith("{"):
            spec: Dict[str, Any] = json.loads(stripped)
        elif os.path.isfile(stripped):
            with open(stripped, "r", encoding="utf-8") as f:
                spec = json.load(f)
        else:
            spec = json.loads(stripped)
    elif isinstance(hydration_spec, dict):
        spec = dict(hydration_spec)
    else:
        raise TypeError("hydration_spec must be a dict, JSON string, or path to a JSON file.")

    potx_flag = is_potx_archive(abs_template)
    theme_cfg, theme_colors, theme_fonts = extract_template_theme_config(abs_template)
    prs = open_presentation(abs_template)
    slide_w_in = float(prs.slide_width) / EMU_PER_INCH
    slide_h_in = float(prs.slide_height) / EMU_PER_INCH

    # Core document properties
    cp_spec = spec.get("core_properties") or {}
    if isinstance(cp_spec, dict):
        if cp_spec.get("title"):
            prs.core_properties.title = str(cp_spec["title"])
        if cp_spec.get("author"):
            prs.core_properties.author = str(cp_spec["author"])
        if cp_spec.get("subject"):
            prs.core_properties.subject = str(cp_spec["subject"])

    tags_replaced = 0
    placeholders_filled = 0

    # 1. Handle existing template slides: keep all, keep subset, or clear sample slides
    keep_existing = bool(spec.get("keep_existing_slides", True))
    keep_indices_raw = spec.get("keep_slide_indices")
    initial_existing_count = len(prs.slides)

    if keep_indices_raw is not None:
        keep_set = {int(i) for i in keep_indices_raw}
        for idx_1based in range(initial_existing_count, 0, -1):
            if idx_1based not in keep_set:
                _remove_slide_cleanly(prs, idx_1based - 1)
    elif not keep_existing:
        for idx_zero in range(initial_existing_count - 1, -1, -1):
            _remove_slide_cleanly(prs, idx_zero)

    existing_kept_count = len(prs.slides)

    # 2. Apply global_tags to all kept existing slides
    global_tags = spec.get("global_tags") or spec.get("tags") or {}
    if isinstance(global_tags, dict) and global_tags:
        for slide in prs.slides:
            tags_replaced += apply_tag_replacements_to_slide(slide, global_tags)

    # 3. Apply targeted updates on kept template slides (1-based slide_index)
    for upd in spec.get("existing_slide_updates") or []:
        if not isinstance(upd, dict):
            continue
        s_idx = int(upd.get("slide_index", 0))
        if s_idx < 1 or s_idx > len(prs.slides):
            raise IndexError(
                f"existing_slide_updates slide_index {s_idx} out of range (1..{len(prs.slides)})."
            )
        target_slide = prs.slides[s_idx - 1]
        ph_n, tag_n = hydrate_slide_content(
            target_slide,
            upd,
            theme=theme_cfg,
            slide_w_in=slide_w_in,
            slide_h_in=slide_h_in,
        )
        placeholders_filled += ph_n
        tags_replaced += tag_n

    # 4. Instantiate new slides from corporate Slide Layouts
    slides_created = 0
    new_slide_specs = spec.get("slides") or []
    for idx_in_new, s_spec in enumerate(new_slide_specs):
        if not isinstance(s_spec, dict):
            continue
        layout_ref = s_spec.get("layout")
        if layout_ref is None and s_spec.get("layout_index") is not None:
            layout_ref = int(s_spec["layout_index"])

        is_cover_like = (
            idx_in_new == 0
            and existing_kept_count == 0
            and layout_ref is None
            and s_spec.get("body") is None
            and s_spec.get("bullets") is None
            and s_spec.get("table") is None
            and s_spec.get("chart") is None
        )
        layout = find_slide_layout(prs, layout_ref, prefer_title_slide=is_cover_like)
        slide = prs.slides.add_slide(layout)
        ph_n, tag_n = hydrate_slide_content(
            slide,
            s_spec,
            theme=theme_cfg,
            slide_w_in=slide_w_in,
            slide_h_in=slide_h_in,
        )
        if isinstance(global_tags, dict) and global_tags:
            tag_n += apply_tag_replacements_to_slide(slide, global_tags)
        placeholders_filled += ph_n
        tags_replaced += tag_n
        slides_created += 1

    abs_out = os.path.abspath(output_pptx)
    out_dir = os.path.dirname(abs_out)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    prs.save(abs_out)

    result: Dict[str, Any] = {
        "template_path": abs_template,
        "output_path": abs_out,
        "source_is_potx": potx_flag,
        "existing_slides_kept": existing_kept_count,
        "slides_created": slides_created,
        "total_slides": len(prs.slides),
        "placeholders_filled": placeholders_filled,
        "tags_replaced": tags_replaced,
        "extracted_theme_colors": theme_colors,
        "extracted_theme_fonts": theme_fonts,
    }

    if run_lint:
        from .linter import lint_pptx_file

        lint_rep = lint_pptx_file(abs_out)
        result["lint_score"] = lint_rep.score
        result["lint_grade"] = lint_rep.grade
        result["lint_is_valid"] = lint_rep.is_valid
        result["lint_error_count"] = lint_rep.error_count
        result["lint_warning_count"] = lint_rep.warning_count

    return result


__all__ = [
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
    "hydrate_slide_content",
    "hydrate_template",
]
