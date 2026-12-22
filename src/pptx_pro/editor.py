"""
editor.py - Surgical Atomic Editor for Existing PowerPoint (`.pptx` / `.potx`) Decks.

Applies an ordered batch of structured edit operations to an existing presentation
without mutating the source file, preserving slide masters, run-level typography,
native chart styling, and OOXML `.rels` integrity.

Supported operation types (`op`):
  1. `replace_text`      - Formatting-preserving find/replace (literal or regex) across slides, tables & notes
  2. `set_shape_text`    - Update a shape/placeholder by name, shape_id, or placeholder_idx (preserving style or rich markdown)
  3. `set_notes`         - Set or append speaker notes on a slide
  4. `update_table_cell` - Update one or many table cells while preserving cell formatting
  5. `update_chart_data` - Replace categories & series values on an existing native OOXML chart
  6. `add_element`       - Add a native chart, table, KPI card/row, rich-text box, or image onto an existing slide
  7. `add_slide`         - Append/insert a slide from any of the 8 semantic blueprints OR an existing master layout
  8. `duplicate_slide`   - Deep-copy a slide with OOXML relationship remapping (zero dangling `.rels`)
  9. `delete_slide`      - Safely remove slide(s) and drop OPC relationship references cleanly
  10. `reorder_slides`   - Reorder slides using a 1-based permutation
"""

from __future__ import annotations

import copy
import json
import os
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Pt

from .compiler import PresentationCompiler, hex_to_rgbcolor
from .dsl import PresentationDSL, PresentationMeta, SlideDSL, parse_element
from .hydrator import (
    EMU_PER_INCH,
    _iter_shapes_recursive,
    _populate_placeholder_text,
    _remove_slide_cleanly,
    extract_template_theme_config,
    find_slide_layout,
    hydrate_slide_content,
    open_presentation,
    replace_text_in_slide,
)
from .layouts import build_slide_from_blueprint
from .themes import get_theme

SUPPORTED_EDIT_OPS: Tuple[str, ...] = (
    "replace_text",
    "set_shape_text",
    "set_notes",
    "update_table_cell",
    "update_chart_data",
    "add_element",
    "add_slide",
    "duplicate_slide",
    "delete_slide",
    "reorder_slides",
)


# ---------------------------------------------------------------------------
# Internal Helpers
# ---------------------------------------------------------------------------


def _get_slide(prs: Presentation, slide_index: int) -> Any:
    total = len(prs.slides)
    if slide_index < 1 or slide_index > total:
        raise IndexError(f"slide_index {slide_index} out of range (1..{total}).")
    return prs.slides[slide_index - 1]


def _find_target_shape(
    slide: Any,
    *,
    shape_name: Optional[str] = None,
    shape_id: Optional[int] = None,
    placeholder_idx: Optional[int] = None,
) -> Any:
    all_shapes = _iter_shapes_recursive(slide.shapes)

    if shape_id is not None:
        for sh in all_shapes:
            if int(sh.shape_id) == int(shape_id):
                return sh
        raise ValueError(f"Shape with shape_id={shape_id} not found on slide.")

    if placeholder_idx is not None:
        for ph in slide.placeholders:
            if int(ph.placeholder_format.idx) == int(placeholder_idx):
                return ph
        raise ValueError(f"Placeholder with idx={placeholder_idx} not found on slide.")

    if shape_name is not None:
        needle = shape_name.strip().lower()
        for sh in all_shapes:
            if (sh.name or "").strip().lower() == needle:
                return sh
        for sh in all_shapes:
            if needle in (sh.name or "").strip().lower():
                return sh
        available = [sh.name for sh in slide.shapes]
        raise ValueError(
            f"Shape matching name {shape_name!r} not found on slide. Available: {available}"
        )

    raise ValueError("Specify at least one target: 'shape_name', 'shape_id', or 'placeholder_idx'.")


def _move_slide_to_position(prs: Presentation, from_zero_idx: int, to_zero_idx: int) -> None:
    sld_id_lst = prs.slides._sldIdLst
    count = len(sld_id_lst)
    if count <= 1:
        return
    to_clamped = max(0, min(to_zero_idx, count - 1))
    if from_zero_idx == to_clamped:
        return
    elem = sld_id_lst[from_zero_idx]
    sld_id_lst.remove(elem)
    sld_id_lst.insert(to_clamped, elem)


_NON_SHAREABLE_REL_KEYWORDS = (
    "/chart",
    "/diagram",
    "/comments",
    "/oleobject",
    "/package",
)


def _allocate_unique_partname(package: Any, original_partname: str) -> PackURI:
    """Allocate a collision-free OPC PackURI matching the original folder/prefix/extension."""
    existing = {str(p.partname).lower() for p in package.iter_parts()}
    head, tail = original_partname.rsplit("/", 1)
    stem, ext = os.path.splitext(tail)
    base_prefix = re.sub(r"\d+$", "", stem) or stem
    counter = 1
    while True:
        candidate = f"{head}/{base_prefix}{counter}{ext}"
        if candidate.lower() not in existing:
            return PackURI(candidate)
        counter += 1


def _clone_opc_part(package: Any, src_part: Any) -> Any:
    """
    Deep-clone a non-shareable OPC part (such as a ChartPart + its embedded Excel
    workbook, or SmartArt diagram parts) under fresh unique PackURIs so duplicated
    slides stay 100% independent with zero OOXML repair warnings.
    """
    new_partname = _allocate_unique_partname(package, str(src_part.partname))
    blob = src_part.blob

    # Preserve concrete python-pptx part subclass (e.g., ChartPart, XmlPart) when possible
    if hasattr(src_part, "_element") and src_part._element is not None:
        cloned_el = copy.deepcopy(src_part._element)
        cloned_part = src_part.__class__(new_partname, src_part.content_type, package, cloned_el)
    else:
        cloned_part = Part(new_partname, src_part.content_type, package, blob)

    child_rid_map: Dict[str, str] = {}
    for old_rid, rel in src_part.rels.items():
        if rel.is_external:
            new_rid = cloned_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            child_reltype = (rel.reltype or "").lower()
            if any(kw in child_reltype for kw in _NON_SHAREABLE_REL_KEYWORDS):
                cloned_child = _clone_opc_part(package, rel.target_part)
                new_rid = cloned_part.relate_to(cloned_child, rel.reltype)
            else:
                new_rid = cloned_part.relate_to(rel.target_part, rel.reltype)
        child_rid_map[old_rid] = new_rid

    # Rewrite any embedded rId attributes inside XML parts when newly allocated rIds differ
    if hasattr(cloned_part, "_element") and cloned_part._element is not None and child_rid_map:
        rel_attr_names = (qn("r:embed"), qn("r:id"), qn("r:link"))
        for node in cloned_part._element.iter():
            for attr in rel_attr_names:
                val = node.get(attr)
                if val and val in child_rid_map:
                    node.set(attr, child_rid_map[val])

    return cloned_part


def _duplicate_slide_safely(
    prs: Presentation,
    source_zero_idx: int,
    insert_at_1based: Optional[int] = None,
) -> int:
    """
    Deep-copy a slide cleanly with full OOXML relationship remapping (cloning
    non-shareable parts like charts/diagrams into unique OPC URIs while safely
    sharing immutable media/images) so zero dangling `.rels` or shared-part
    collisions are introduced. Returns the 1-based index of the newly created slide.
    """
    src_slide = prs.slides[source_zero_idx]
    dest_slide = prs.slides.add_slide(src_slide.slide_layout)

    # Remove default empty shapes instantiated from layout before cloning source spTree
    dest_sp_tree = dest_slide.shapes._spTree
    for child in list(dest_sp_tree):
        tag_local = child.tag.rsplit("}", 1)[-1]
        if tag_local not in ("nvGrpSpPr", "grpSpPr"):
            dest_sp_tree.remove(child)

    # Remap source slide relationships onto dest_slide.part, cloning non-shareable parts
    r_id_map: Dict[str, str] = {}
    package = prs.part.package
    for old_rid, rel in src_slide.part.rels.items():
        reltype_low = (rel.reltype or "").lower()
        if "slidelayout" in reltype_low or "notesslide" in reltype_low:
            continue
        try:
            if rel.is_external:
                new_rid = dest_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            elif any(kw in reltype_low for kw in _NON_SHAREABLE_REL_KEYWORDS):
                cloned_part = _clone_opc_part(package, rel.target_part)
                new_rid = dest_slide.part.relate_to(cloned_part, rel.reltype)
            else:
                new_rid = dest_slide.part.relate_to(rel.target_part, rel.reltype)
            r_id_map[old_rid] = new_rid
        except Exception:
            continue

    # Deep-copy shape XML nodes and rewrite embedded relationship ID attributes
    rel_attr_names = (qn("r:embed"), qn("r:id"), qn("r:link"))
    for child in src_slide.shapes._spTree:
        tag_local = child.tag.rsplit("}", 1)[-1]
        if tag_local in ("nvGrpSpPr", "grpSpPr"):
            continue
        cloned = copy.deepcopy(child)
        for node in cloned.iter():
            for attr in rel_attr_names:
                val = node.get(attr)
                if val and val in r_id_map:
                    node.set(attr, r_id_map[val])
        dest_sp_tree.append(cloned)

    # Copy explicit slide background XML if present
    src_cSld = src_slide._element.find(qn("p:cSld"))
    dest_cSld = dest_slide._element.find(qn("p:cSld"))
    if src_cSld is not None and dest_cSld is not None:
        src_bg = src_cSld.find(qn("p:bg"))
        if src_bg is not None:
            existing_bg = dest_cSld.find(qn("p:bg"))
            if existing_bg is not None:
                dest_cSld.remove(existing_bg)
            cloned_bg = copy.deepcopy(src_bg)
            for node in cloned_bg.iter():
                for attr in rel_attr_names:
                    val = node.get(attr)
                    if val and val in r_id_map:
                        node.set(attr, r_id_map[val])
            dest_cSld.insert(0, cloned_bg)

    # Copy speaker notes text if present
    try:
        if src_slide.has_notes_slide and src_slide.notes_slide.notes_text_frame is not None:
            notes_txt = src_slide.notes_slide.notes_text_frame.text
            if notes_txt:
                dest_tf = dest_slide.notes_slide.notes_text_frame
                if dest_tf is not None:
                    dest_tf.text = notes_txt
    except Exception:
        pass

    new_zero_idx = len(prs.slides) - 1
    target_zero_idx = (
        max(0, min(insert_at_1based - 1, new_zero_idx))
        if insert_at_1based is not None
        else source_zero_idx + 1
    )
    _move_slide_to_position(prs, new_zero_idx, target_zero_idx)
    return target_zero_idx + 1


def _update_cell_preserving_style(cell: Any, new_text: str) -> None:
    """Update a table cell's text while keeping its existing font family, size, color, and alignment."""
    tf = cell.text_frame
    font_name = None
    font_size = None
    font_bold = None
    font_italic = None
    font_rgb = None
    alignment = None

    if tf.paragraphs:
        p0 = tf.paragraphs[0]
        alignment = p0.alignment
        src_f = p0.runs[0].font if p0.runs else p0.font
        font_name = src_f.name
        font_size = src_f.size
        font_bold = src_f.bold
        font_italic = src_f.italic
        try:
            if src_f.color and src_f.color.type is not None and src_f.color.rgb is not None:
                font_rgb = src_f.color.rgb
        except Exception:
            font_rgb = None

    tf.clear()
    lines = str(new_text).splitlines() or [""]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        if alignment is not None:
            p.alignment = alignment
        run = p.add_run()
        run.text = line
        if font_name:
            run.font.name = font_name
        if font_size is not None:
            run.font.size = font_size
        if font_bold is not None:
            run.font.bold = font_bold
        if font_italic is not None:
            run.font.italic = font_italic
        if font_rgb is not None:
            run.font.color.rgb = font_rgb


# ---------------------------------------------------------------------------
# Main Public API: edit_pptx_deck
# ---------------------------------------------------------------------------


def edit_pptx_deck(
    source_pptx: str,
    output_pptx: str,
    operations: Union[str, Sequence[Dict[str, Any]]],
    *,
    run_lint: bool = True,
) -> Dict[str, Any]:
    """
    Apply an ordered list of atomic edit operations to an existing `.pptx` (or `.potx`)
    deck, writing the modified deck to `output_pptx` (never mutating `source_pptx`).

    Returns a structured summary with per-operation outcomes, slide count delta, and
    optional post-edit `lint_pptx_file` score and grade.
    """
    abs_source = os.path.abspath(source_pptx)
    if not os.path.isfile(abs_source):
        raise FileNotFoundError(f"Presentation file not found: {abs_source}")

    if isinstance(operations, str):
        stripped = operations.strip()
        if stripped.startswith("[") or stripped.startswith("{"):
            raw_ops = json.loads(stripped)
        elif os.path.isfile(stripped):
            with open(stripped, "r", encoding="utf-8") as f:
                raw_ops = json.load(f)
        else:
            raw_ops = json.loads(stripped)
        if isinstance(raw_ops, dict) and isinstance(raw_ops.get("operations"), list):
            ops_list: List[Dict[str, Any]] = raw_ops["operations"]
        elif isinstance(raw_ops, list):
            ops_list = raw_ops
        else:
            raise ValueError("operations JSON must be a list of operation dicts or {'operations': [...]}.")
    else:
        ops_list = [dict(o) for o in operations]

    if not ops_list:
        raise ValueError("At least one edit operation is required.")

    deck_theme, _theme_colors, _theme_fonts = extract_template_theme_config(abs_source)
    prs = open_presentation(abs_source)
    before_slide_count = len(prs.slides)
    slide_w_in = float(prs.slide_width) / EMU_PER_INCH
    slide_h_in = float(prs.slide_height) / EMU_PER_INCH

    results: List[Dict[str, Any]] = []

    for op_idx, op_spec in enumerate(ops_list):
        op_type = str(op_spec.get("op") or op_spec.get("type") or "").strip().lower()
        if op_type not in SUPPORTED_EDIT_OPS:
            raise ValueError(
                f"Operation #{op_idx + 1}: unknown op {op_type!r}. "
                f"Supported ops: {', '.join(SUPPORTED_EDIT_OPS)}"
            )

        if op_type == "replace_text":
            find_str = str(op_spec.get("find", ""))
            if not find_str:
                raise ValueError(f"Operation #{op_idx + 1} (replace_text): 'find' cannot be empty.")
            repl_str = str(op_spec.get("replace", ""))
            case_sensitive = bool(op_spec.get("case_sensitive", True))
            use_regex = bool(op_spec.get("regex", False))
            include_notes = bool(op_spec.get("include_notes", True))
            include_tables = bool(op_spec.get("include_tables", True))

            raw_indices = op_spec.get("slide_indices")
            if raw_indices is not None:
                target_slides = [_get_slide(prs, int(i)) for i in raw_indices]
            elif op_spec.get("slide_index") is not None:
                target_slides = [_get_slide(prs, int(op_spec["slide_index"]))]
            else:
                target_slides = list(prs.slides)

            total_repl = 0
            for sl in target_slides:
                total_repl += replace_text_in_slide(
                    sl,
                    find_str,
                    repl_str,
                    case_sensitive=case_sensitive,
                    regex=use_regex,
                    include_tables=include_tables,
                    include_notes=include_notes,
                )
            results.append(
                {"index": op_idx, "op": op_type, "replacements": total_repl}
            )

        elif op_type == "set_shape_text":
            s_idx = int(op_spec["slide_index"])
            slide = _get_slide(prs, s_idx)
            shape = _find_target_shape(
                slide,
                shape_name=op_spec.get("shape_name"),
                shape_id=op_spec.get("shape_id"),
                placeholder_idx=op_spec.get("placeholder_idx"),
            )
            if not getattr(shape, "has_text_frame", False):
                raise ValueError(f"Target shape '{shape.name}' does not have a text frame.")

            value: Union[str, List[str]]
            if op_spec.get("bullets") is not None:
                value = [str(b) for b in op_spec["bullets"]]
            else:
                value = str(op_spec.get("text", ""))

            _populate_placeholder_text(
                shape,
                value,
                rich_text=bool(op_spec.get("rich_text", True)),
                preserve_master_style=bool(op_spec.get("preserve_style", True)),
            )
            # Apply optional explicit font overrides
            font_size = op_spec.get("font_size")
            font_color = op_spec.get("font_color")
            font_bold = op_spec.get("bold")
            if font_size is not None or font_color is not None or font_bold is not None:
                for p in shape.text_frame.paragraphs:
                    for run in p.runs:
                        if font_size is not None:
                            run.font.size = Pt(float(font_size))
                        if font_color is not None:
                            run.font.color.rgb = hex_to_rgbcolor(str(font_color))
                        if font_bold is not None:
                            run.font.bold = bool(font_bold)

            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "slide_index": s_idx,
                    "shape_name": shape.name,
                    "shape_id": int(shape.shape_id),
                }
            )

        elif op_type == "set_notes":
            s_idx = int(op_spec["slide_index"])
            slide = _get_slide(prs, s_idx)
            notes_tf = slide.notes_slide.notes_text_frame
            if notes_tf is None:
                raise RuntimeError(f"Slide {s_idx} does not expose a writable notes text frame.")
            new_text = str(op_spec.get("text", ""))
            if bool(op_spec.get("append", False)) and notes_tf.text.strip():
                notes_tf.text = f"{notes_tf.text.rstrip()}\n{new_text}"
            else:
                notes_tf.text = new_text
            results.append(
                {"index": op_idx, "op": op_type, "slide_index": s_idx, "notes_length": len(notes_tf.text)}
            )

        elif op_type == "update_table_cell":
            s_idx = int(op_spec["slide_index"])
            slide = _get_slide(prs, s_idx)
            if op_spec.get("shape_name") or op_spec.get("shape_id") is not None:
                shape = _find_target_shape(
                    slide,
                    shape_name=op_spec.get("shape_name"),
                    shape_id=op_spec.get("shape_id"),
                )
                if not getattr(shape, "has_table", False):
                    raise ValueError(f"Shape '{shape.name}' is not a table.")
                table = shape.table
                table_name = shape.name
            else:
                tables = [sh for sh in _iter_shapes_recursive(slide.shapes) if getattr(sh, "has_table", False)]
                t_idx = int(op_spec.get("table_index", 0))
                if not tables or t_idx < 0 or t_idx >= len(tables):
                    raise IndexError(f"Table index {t_idx} out of range on slide {s_idx} ({len(tables)} tables).")
                table = tables[t_idx].table
                table_name = tables[t_idx].name

            cells_to_update = op_spec.get("cells")
            if cells_to_update is None:
                cells_to_update = [
                    {
                        "row": int(op_spec["row"]),
                        "col": int(op_spec["col"]),
                        "text": str(op_spec.get("text", "")),
                    }
                ]

            updated_count = 0
            for c_spec in cells_to_update:
                r = int(c_spec["row"])
                c = int(c_spec["col"])
                if r < 0 or r >= len(table.rows) or c < 0 or c >= len(table.columns):
                    raise IndexError(
                        f"Cell ({r}, {c}) out of bounds for table '{table_name}' "
                        f"({len(table.rows)}x{len(table.columns)})."
                    )
                _update_cell_preserving_style(table.cell(r, c), str(c_spec.get("text", "")))
                updated_count += 1

            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "slide_index": s_idx,
                    "table_name": table_name,
                    "cells_updated": updated_count,
                }
            )

        elif op_type == "update_chart_data":
            s_idx = int(op_spec["slide_index"])
            slide = _get_slide(prs, s_idx)
            if op_spec.get("shape_name") or op_spec.get("shape_id") is not None:
                shape = _find_target_shape(
                    slide,
                    shape_name=op_spec.get("shape_name"),
                    shape_id=op_spec.get("shape_id"),
                )
                if not getattr(shape, "has_chart", False):
                    raise ValueError(f"Shape '{shape.name}' is not a native chart.")
                chart = shape.chart
                chart_name = shape.name
            else:
                charts = [sh for sh in _iter_shapes_recursive(slide.shapes) if getattr(sh, "has_chart", False)]
                c_idx = int(op_spec.get("chart_index", 0))
                if not charts or c_idx < 0 or c_idx >= len(charts):
                    raise IndexError(f"Chart index {c_idx} out of range on slide {s_idx} ({len(charts)} charts).")
                chart = charts[c_idx].chart
                chart_name = charts[c_idx].name

            categories = [str(cat) for cat in op_spec.get("categories", [])]
            series_list = op_spec.get("series") or []
            if not categories or not series_list:
                raise ValueError("update_chart_data requires non-empty 'categories' and 'series'.")

            chart_data = CategoryChartData()
            chart_data.categories = categories
            for s_item in series_list:
                s_name = str(s_item.get("name", "Series"))
                s_vals = [float(v) for v in s_item.get("values", [])]
                chart_data.add_series(s_name, s_vals)

            chart.replace_data(chart_data)
            if op_spec.get("chart_title") is not None:
                chart.has_title = True
                chart.chart_title.text_frame.text = str(op_spec["chart_title"])

            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "slide_index": s_idx,
                    "chart_name": chart_name,
                    "series_count": len(series_list),
                    "category_count": len(categories),
                }
            )

        elif op_type == "add_element":
            s_idx = int(op_spec["slide_index"])
            slide = _get_slide(prs, s_idx)
            raw_el = op_spec.get("element")
            if not isinstance(raw_el, dict):
                raise ValueError("add_element requires an 'element' dict matching PresentationDSL.")
            theme_name = op_spec.get("theme_preset") or op_spec.get("theme")
            active_theme = get_theme(theme_name) if theme_name else deck_theme
            elem = parse_element(raw_el)
            meta = PresentationMeta(
                slide_width=slide_w_in,
                slide_height=slide_h_in,
                theme=active_theme,
            )
            compiler = PresentationCompiler(PresentationDSL(meta=meta, slides=[]))
            compiler._render_element(slide, elem, meta, SlideDSL(id=f"edit_{op_idx}", show_slide_number=False))
            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "slide_index": s_idx,
                    "element_type": getattr(elem, "type", type(elem).__name__),
                    "element_id": getattr(elem, "id", ""),
                }
            )

        elif op_type == "add_slide":
            theme_name = op_spec.get("theme_preset") or op_spec.get("theme")
            active_theme = get_theme(theme_name) if theme_name else deck_theme
            blueprint = op_spec.get("blueprint")
            position = op_spec.get("position")

            if blueprint:
                content = dict(op_spec.get("content") or {})
                for k in ("title", "subtitle", "category", "notes", "footer"):
                    if k in op_spec and k not in content:
                        content[k] = op_spec[k]
                slide_dsl = build_slide_from_blueprint(
                    str(blueprint),
                    f"added_slide_{op_idx + 1}",
                    content,
                    theme=active_theme,
                )
                blank_layout = find_slide_layout(prs, op_spec.get("layout"), prefer_blank=True)
                new_slide = prs.slides.add_slide(blank_layout)
                meta = PresentationMeta(
                    slide_width=slide_w_in,
                    slide_height=slide_h_in,
                    theme=active_theme,
                )
                compiler = PresentationCompiler(PresentationDSL(meta=meta, slides=[slide_dsl]))
                compiler._apply_slide_background(new_slide, slide_dsl, meta, is_template_slide=False)
                compiler._render_slide_headers(new_slide, slide_dsl, meta)
                for elem in sorted(slide_dsl.elements, key=lambda e: getattr(e, "z_index", 0)):
                    compiler._render_element(new_slide, elem, meta, slide_dsl)
                total_slides_now = len(prs.slides)
                display_slide_num = (
                    max(0, min(int(position) - 1, total_slides_now - 1)) + 1
                    if position is not None
                    else total_slides_now
                )
                compiler._render_slide_footer(
                    new_slide,
                    slide_dsl,
                    meta,
                    display_slide_num,
                    total_slides_now,
                    is_template_slide=False,
                )
                if slide_dsl.notes and new_slide.notes_slide.notes_text_frame is not None:
                    new_slide.notes_slide.notes_text_frame.text = slide_dsl.notes.strip()
            else:
                layout_ref = op_spec.get("layout")
                if layout_ref is None and op_spec.get("layout_index") is not None:
                    layout_ref = int(op_spec["layout_index"])
                layout = find_slide_layout(prs, layout_ref)
                new_slide = prs.slides.add_slide(layout)
                hydrate_slide_content(
                    new_slide,
                    op_spec,
                    theme=active_theme,
                    slide_w_in=slide_w_in,
                    slide_h_in=slide_h_in,
                )

            final_pos_1based = len(prs.slides)
            if position is not None:
                target_zero = max(0, min(int(position) - 1, len(prs.slides) - 1))
                _move_slide_to_position(prs, len(prs.slides) - 1, target_zero)
                final_pos_1based = target_zero + 1

            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "slide_index": final_pos_1based,
                    "blueprint": blueprint,
                    "layout_name": getattr(new_slide.slide_layout, "name", ""),
                }
            )

        elif op_type == "duplicate_slide":
            s_idx = int(op_spec["slide_index"])
            _get_slide(prs, s_idx)  # validate bounds
            insert_at = int(op_spec["insert_at"]) if op_spec.get("insert_at") is not None else None
            new_pos = _duplicate_slide_safely(prs, s_idx - 1, insert_at_1based=insert_at)
            results.append(
                {
                    "index": op_idx,
                    "op": op_type,
                    "source_slide_index": s_idx,
                    "new_slide_index": new_pos,
                }
            )

        elif op_type == "delete_slide":
            raw_indices = op_spec.get("slide_indices")
            if raw_indices is None:
                raw_indices = [int(op_spec["slide_index"])]
            unique_desc = sorted({int(i) for i in raw_indices}, reverse=True)
            for idx_1based in unique_desc:
                _get_slide(prs, idx_1based)  # validate before removing
            for idx_1based in unique_desc:
                _remove_slide_cleanly(prs, idx_1based - 1)
            results.append(
                {"index": op_idx, "op": op_type, "deleted_slide_indices": sorted(unique_desc)}
            )

        elif op_type == "reorder_slides":
            order = [int(i) for i in op_spec.get("slide_order", [])]
            n = len(prs.slides)
            if sorted(order) != list(range(1, n + 1)):
                raise ValueError(
                    f"reorder_slides 'slide_order' must be a permutation of 1..{n}, got {order}."
                )
            sld_id_lst = prs.slides._sldIdLst
            ordered_nodes = [sld_id_lst[i - 1] for i in order]
            for node in list(sld_id_lst):
                sld_id_lst.remove(node)
            for node in ordered_nodes:
                sld_id_lst.append(node)
            results.append({"index": op_idx, "op": op_type, "slide_order": order})

    abs_output = os.path.abspath(output_pptx)
    out_dir = os.path.dirname(abs_output)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    prs.save(abs_output)

    summary: Dict[str, Any] = {
        "source_path": abs_source,
        "output_path": abs_output,
        "before_slide_count": before_slide_count,
        "after_slide_count": len(prs.slides),
        "operations_applied": len(results),
        "operation_results": results,
    }

    if run_lint:
        from .linter import lint_pptx_file

        lint_rep = lint_pptx_file(abs_output)
        summary["lint_score"] = lint_rep.score
        summary["lint_grade"] = lint_rep.grade
        summary["lint_is_valid"] = lint_rep.is_valid
        summary["lint_error_count"] = lint_rep.error_count
        summary["lint_warning_count"] = lint_rep.warning_count

    return summary


__all__ = [
    "SUPPORTED_EDIT_OPS",
    "edit_pptx_deck",
]
