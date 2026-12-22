"""Tests for .potx loading, corporate template hydration, surgical existing-deck editing, and CLI."""

from __future__ import annotations

import json
import subprocess
import sys
import zipfile
from pathlib import Path
from typing import Any, Dict

import pytest
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from pptx_pro import (
    compile_markdown_deck,
    edit_pptx_deck,
    hydrate_template,
    inspect_pptx_file,
    inspect_template,
    is_potx_archive,
    lint_pptx_file,
    open_presentation,
)
from pptx_pro.hydrator import _POTX_CONTENT_TYPE, _PPTX_CONTENT_TYPE


def _hidden_subprocess_kwargs() -> Dict[str, Any]:
    kwargs: Dict[str, Any] = {}
    if sys.platform == "win32":
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0
        kwargs["startupinfo"] = si
        kwargs["creationflags"] = 0x08000000
    return kwargs


def _build_corporate_potx(dest_potx: Path) -> Path:
    """
    Create a realistic `.potx` archive with:
      - True `.potx` content type (`presentationml.template.main+xml`) that crashes raw python-pptx
      - Slide 1 (Title Slide layout) with a split-XML-run `{{client_name}}` tag across 3 styled runs,
        a table containing `{{quarter}}`, and speaker notes containing `{{presenter}}`.
    """
    tmp_pptx = dest_potx.with_suffix(".tmp.pptx")
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: cover slide with split-run tag + styled run formatting
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    title_shape = s1.shapes.title
    title_shape.left = Inches(0.8)
    title_shape.top = Inches(0.8)
    title_shape.width = Inches(11.7)
    title_shape.height = Inches(1.4)
    title_tf = title_shape.text_frame
    title_tf.clear()
    p = title_tf.paragraphs[0]
    for chunk in ("Executive Review: {{", "client_", "name}}"):
        r = p.add_run()
        r.text = chunk
        r.font.bold = True
        r.font.size = Pt(28)
        r.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)

    if len(s1.placeholders) > 1:
        sub_ph = s1.placeholders[1]
        sub_ph.left = Inches(0.8)
        sub_ph.top = Inches(2.6)
        sub_ph.width = Inches(11.7)
        sub_ph.height = Inches(1.0)
        sub_ph.text = "Prepared for <<region>> Leadership"

    tbl = s1.shapes.add_table(2, 2, Inches(0.8), Inches(4.5), Inches(5.5), Inches(1.4)).table
    tbl.cell(0, 0).text = "Period"
    tbl.cell(0, 1).text = "{{quarter}}"
    tbl.cell(1, 0).text = "Owner"
    tbl.cell(1, 1).text = "{{presenter}}"

    s1.notes_slide.notes_text_frame.text = "Speaker: {{presenter}} presenting to {{client_name}}"
    prs.save(str(tmp_pptx))

    # Convert [Content_Types].xml to genuine .potx template content type
    with zipfile.ZipFile(tmp_pptx, "r") as zin:
        with zipfile.ZipFile(dest_potx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "[Content_Types].xml":
                    txt = raw.decode("utf-8").replace(_PPTX_CONTENT_TYPE, _POTX_CONTENT_TYPE)
                    raw = txt.encode("utf-8")
                zout.writestr(item, raw)
    tmp_pptx.unlink()
    return dest_potx


def _make_sample_png(dest: Path) -> Path:
    img = Image.new("RGB", (320, 180), color=(37, 99, 235))
    img.save(str(dest), format="PNG")
    return dest


def test_potx_transparent_loading_inspection_and_linting(tmp_path: Path) -> None:
    potx = _build_corporate_potx(tmp_path / "corporate_master.potx")
    assert is_potx_archive(str(potx)) is True

    # Raw python-pptx rejects .potx files natively
    with pytest.raises(ValueError):
        Presentation(str(potx))

    # pptx-pro opens, inspects, and lints .potx seamlessly
    prs = open_presentation(str(potx))
    assert len(prs.slides) == 1

    insp = inspect_pptx_file(str(potx))
    assert insp.is_potx is True
    assert insp.slide_count == 1
    assert "{{client_name}}" in insp.template_tags
    assert "<<region>>" in insp.template_tags
    assert "{{quarter}}" in insp.template_tags
    assert "{{presenter}}" in insp.template_tags
    assert insp.slide_masters
    # Verify layout placeholder maps are populated
    first_master_layouts = insp.slide_masters[0]["layouts"]
    assert any(lay.get("placeholder_count", 0) >= 2 for lay in first_master_layouts)

    tpl_info = inspect_template(str(potx))
    assert tpl_info["is_potx"] is True
    assert tpl_info["layout_count"] >= 2

    lint_rep = lint_pptx_file(str(potx))
    assert lint_rep.is_valid is True


def test_hydrate_corporate_potx_preserves_formatting_and_fills_placeholders(tmp_path: Path) -> None:
    potx = _build_corporate_potx(tmp_path / "corp.potx")
    logo_png = _make_sample_png(tmp_path / "logo.png")
    out_pptx = tmp_path / "hydrated_q4.pptx"

    res = hydrate_template(
        template_path=str(potx),
        output_pptx=str(out_pptx),
        hydration_spec={
            "core_properties": {"title": "Northstar Q4 Board Review", "author": "Strategy Team"},
            "global_tags": {
                "client_name": "Northstar Logistics",
                "region": "North America",
                "quarter": "Q4 2026",
                "presenter": "Alex Rivera",
            },
            "keep_existing_slides": True,
            "slides": [
                {
                    "layout": "Title and Content",
                    "title": "Q4 Operating Highlights",
                    "body": [
                        "**Revenue Growth:** +34% YoY across core enterprise accounts",
                        "Zero Sev-1 reliability incidents across 120 days",
                    ],
                    "notes": "Discuss enterprise expansion trajectory.",
                },
                {
                    "layout": "Title Only",
                    "title": "Revenue by Quarter (Native Editable Chart)",
                    "chart": {
                        "chart_type": "bar",
                        "render_mode": "native",
                        "chart_title": "Quarterly ARR ($M)",
                        "categories": ["Q1", "Q2", "Q3", "Q4"],
                        "series": [{"name": "ARR", "values": [32.0, 37.5, 42.1, 48.6]}],
                    },
                },
                {
                    "layout": "Title Only",
                    "title": "Regional Scorecard",
                    "table": {
                        "headers": ["Region", "ARR", "Retention"],
                        "rows": [["North America", "$28.4M", "126%"], ["EMEA", "$20.2M", "121%"]],
                    },
                    "picture": str(logo_png),
                },
            ],
        },
        run_lint=True,
    )

    assert out_pptx.is_file()
    assert res["source_is_potx"] is True
    assert res["existing_slides_kept"] == 1
    assert res["slides_created"] == 3
    assert res["total_slides"] == 4
    assert res["tags_replaced"] >= 5
    assert res["placeholders_filled"] >= 4
    assert res["lint_error_count"] == 0

    # Verify split-run replacement preserved bold + RGB color on slide 1 title!
    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 4
    s1_title = prs.slides[0].shapes.title
    assert "Northstar Logistics" in s1_title.text
    assert "{{" not in s1_title.text
    styled_runs = [r for r in s1_title.text_frame.paragraphs[0].runs if r.text]
    assert styled_runs[0].font.bold is True
    assert str(styled_runs[0].font.color.rgb) == "1D4ED8"

    # Verify table & notes tags replaced on slide 1
    s1_tables = [sh.table for sh in prs.slides[0].shapes if sh.has_table]
    assert s1_tables[0].cell(0, 1).text == "Q4 2026"
    assert s1_tables[0].cell(1, 1).text == "Alex Rivera"
    assert "Alex Rivera" in prs.slides[0].notes_slide.notes_text_frame.text
    assert "Northstar Logistics" in prs.slides[0].notes_slide.notes_text_frame.text

    # Verify slide 3 has a real native editable PowerPoint chart
    s3_charts = [sh.chart for sh in prs.slides[2].shapes if sh.has_chart]
    assert len(s3_charts) == 1

    # Also test keep_existing_slides=False trims sample slides cleanly with 0 dangling .rels
    clean_out = tmp_path / "hydrated_clean.pptx"
    res2 = hydrate_template(
        template_path=str(potx),
        output_pptx=str(clean_out),
        hydration_spec={
            "keep_existing_slides": False,
            "slides": [
                {"layout": "Title Slide", "title": "Fresh Cover", "subtitle": "From .potx master"}
            ],
        },
    )
    assert res2["existing_slides_kept"] == 0
    assert res2["total_slides"] == 1
    assert res2["lint_is_valid"] is True


def test_markdown_compiler_supports_potx_template(tmp_path: Path) -> None:
    potx = _build_corporate_potx(tmp_path / "brand.potx")
    out_pptx = tmp_path / "md_on_potx.pptx"
    ok, _msg, _dsl = compile_markdown_deck(
        markdown_text="# Corporate Deck\n\n## Powered by .potx\n",
        output_pptx=str(out_pptx),
        template_path=str(potx),
    )
    assert ok is True
    assert out_pptx.is_file()
    assert lint_pptx_file(str(out_pptx)).is_valid is True


def test_edit_pptx_deck_all_ten_operations_and_ooxml_integrity(tmp_path: Path) -> None:
    # Build a 3-slide starter deck containing text, table, native chart, and embedded image
    repo_root = Path(__file__).resolve().parent.parent
    sample_md = (repo_root / "examples" / "showcase_deck.md").read_text(encoding="utf-8")
    src_pptx = tmp_path / "starter.pptx"
    ok, _, _ = compile_markdown_deck(sample_md, str(src_pptx), theme="modern_cobalt")
    assert ok is True

    # Embed a real image on slide 1 so duplicate_slide exercises relationship remapping
    img_path = _make_sample_png(tmp_path / "badge.png")
    prs_init = Presentation(str(src_pptx))
    prs_init.slides[0].shapes.add_picture(str(img_path), Inches(10.5), Inches(0.6), Inches(1.5), Inches(0.8))
    prs_init.save(str(src_pptx))

    out_pptx = tmp_path / "edited.pptx"
    ops = [
        # 1. replace_text across slides, tables, notes
        {"op": "replace_text", "find": "Nimbus Cloud", "replace": "Helios Cloud"},
        # 2. set_notes (replace + append)
        {"op": "set_notes", "slide_index": 1, "text": "Primary board talking point."},
        {"op": "set_notes", "slide_index": 1, "text": "Second line appended.", "append": True},
        # 3. update_table_cell on slide 5 (data_table_slide)
        {
            "op": "update_table_cell",
            "slide_index": 5,
            "table_index": 0,
            "cells": [{"row": 1, "col": 4, "text": "Shipped"}],
        },
        # 4. update_chart_data on slide 2 (kpi_dashboard has native chart)
        {
            "op": "update_chart_data",
            "slide_index": 2,
            "chart_index": 0,
            "chart_title": "Updated ARR by Quarter ($M)",
            "categories": ["Q1", "Q2", "Q3", "Q4"],
            "series": [
                {"name": "Enterprise", "values": [25.0, 29.0, 34.0, 41.0]},
                {"name": "Mid-Market", "values": [12.0, 14.0, 16.0, 19.0]},
            ],
        },
        # 5. add_element (textbox onto slide 1)
        {
            "op": "add_element",
            "slide_index": 1,
            "element": {
                "id": "added_callout",
                "type": "textbox",
                "left": 0.8,
                "top": 5.8,
                "width": 5.0,
                "height": 0.6,
                "text": "Confidential **Board Draft**",
                "font_size": 12.0,
            },
        },
        # 6. add_slide from semantic blueprint
        {
            "op": "add_slide",
            "blueprint": "section_divider",
            "content": {
                "section_number": "07",
                "title": "Appendix & Financials",
                "subtitle": "Detailed supporting schedules",
            },
        },
        # 7. duplicate_slide (slide 1 with embedded image -> exercises r:embed remapping)
        {"op": "duplicate_slide", "slide_index": 1, "insert_at": 2},
        # 8. set_shape_text on duplicated slide 2
        {
            "op": "set_shape_text",
            "slide_index": 2,
            "shape_name": "TextBox 2",
            "text": "Duplicated Cover Variant",
        },
        # 9. delete_slide (remove slide 6 -> original roadmap, now at index 7 after dup)
        {"op": "delete_slide", "slide_index": 7},
        # 10. reorder_slides (move last slide to position 2)
        {"op": "reorder_slides", "slide_order": [1, 7, 2, 3, 4, 5, 6]},
    ]

    res = edit_pptx_deck(str(src_pptx), str(out_pptx), ops, run_lint=True)
    assert out_pptx.is_file()
    assert res["operations_applied"] == 11
    assert res["before_slide_count"] == 6
    assert res["after_slide_count"] == 7

    # Zero OOXML or dangling relationship errors after duplicate + delete + reorder!
    lint_rep = lint_pptx_file(str(out_pptx))
    assert lint_rep.ooxml_issues == []

    insp = inspect_pptx_file(str(out_pptx))
    assert insp.slide_count == 7
    # Slide 1 should have replaced text & appended speaker notes
    all_s1_text = " ".join(sh.text for sh in insp.slides[0].shapes)
    assert "Helios Cloud" in all_s1_text
    assert "Nimbus Cloud" not in all_s1_text
    assert "Confidential Board Draft" in all_s1_text
    assert "Second line appended." in insp.slides[0].notes
    # Slide 2 is the moved section_divider ("Appendix & Financials")
    assert "Appendix & Financials" in " ".join(sh.text for sh in insp.slides[1].shapes)
    # Slide 3 is the duplicated cover with updated shape text
    assert "Duplicated Cover Variant" in " ".join(sh.text for sh in insp.slides[2].shapes)
    # Table cell update preserved on slide 7 (formerly slide 5 -> 6 after dup -> 7 after reorder)
    s7_tables = [sh for sh in insp.slides[6].shapes if sh.has_table]
    assert s7_tables and s7_tables[0].table_preview[1][4] == "Shipped"


def test_cli_edit_and_hydrate_commands(tmp_path: Path) -> None:
    potx = _build_corporate_potx(tmp_path / "cli_corp.potx")
    spec_path = tmp_path / "hydrate.json"
    spec_path.write_text(
        json.dumps(
            {
                "global_tags": {"client_name": "Atlas Bio", "quarter": "Q1 2027", "presenter": "Sam"},
                "slides": [{"layout": "Title and Content", "title": "CLI Slide", "body": ["Point A"]}],
            }
        ),
        encoding="utf-8",
    )
    hydrated_out = tmp_path / "cli_hydrated.pptx"
    p1 = subprocess.run(
        [
            sys.executable,
            "-m",
            "pptx_pro.cli",
            "hydrate",
            str(potx),
            "-o",
            str(hydrated_out),
            "--spec",
            str(spec_path),
            "--json",
        ],
        capture_output=True,
        text=True,
        timeout=60,
        **_hidden_subprocess_kwargs(),
    )
    assert p1.returncode == 0, p1.stderr
    d1 = json.loads(p1.stdout)
    assert d1["success"] is True
    assert d1["total_slides"] == 2
    assert hydrated_out.is_file()

    ops_path = tmp_path / "ops.json"
    ops_path.write_text(
        json.dumps([{"op": "replace_text", "find": "Atlas Bio", "replace": "Atlas Genomics"}]),
        encoding="utf-8",
    )
    edited_out = tmp_path / "cli_edited.pptx"
    p2 = subprocess.run(
        [
            sys.executable,
            "-m",
            "pptx_pro.cli",
            "edit",
            str(hydrated_out),
            "-o",
            str(edited_out),
            "--ops",
            str(ops_path),
            "--json",
        ],
        capture_output=True,
        text=True,
        timeout=60,
        **_hidden_subprocess_kwargs(),
    )
    assert p2.returncode == 0, p2.stderr
    d2 = json.loads(p2.stdout)
    assert d2["success"] is True
    assert d2["operation_results"][0]["replacements"] >= 1
    assert edited_out.is_file()
