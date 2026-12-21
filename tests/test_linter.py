"""Tests for pptx_pro.linter universal PPTX linter, OOXML validator, inspector & auto-fixer."""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Callable

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptx_pro.linter import (
    fix_pptx_file,
    inspect_pptx_file,
    lint_pptx_file,
    relative_luminance,
    wcag_contrast_ratio,
)


def _new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _build_clean_pptx(path: Path) -> Path:
    prs = _new_widescreen_prs()
    prs.core_properties.title = "Clean Executive Deck"
    prs.core_properties.author = "QA Engineer"

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = RGBColor(255, 255, 255)

    # Full-bleed subtle backdrop (>85% slide area) should NOT trigger false-positive collisions
    backdrop = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(13.333), Inches(7.5)
    )
    backdrop.fill.solid()
    backdrop.fill.fore_color.rgb = RGBColor(248, 250, 252)
    backdrop.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.75), Inches(0.5), Inches(11.8), Inches(0.8))
    tf = title_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Quarterly Architecture Summary"
    p.font.name = "Calibri"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(15, 23, 42)

    body_box = slide.shapes.add_textbox(Inches(0.75), Inches(1.6), Inches(5.6), Inches(4.5))
    tf_b = body_box.text_frame
    tf_b.word_wrap = True
    p_b = tf_b.paragraphs[0]
    p_b.text = "System reliability remained above SLA targets across every production region."
    p_b.font.name = "Calibri"
    p_b.font.size = Pt(16)
    p_b.font.color.rgb = RGBColor(15, 23, 42)

    # Native editable chart on right
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("Throughput", (120, 145, 178, 210))
    slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.8),
        Inches(1.6),
        Inches(5.7),
        Inches(4.5),
        chart_data,
    )

    slide.notes_slide.notes_text_frame.text = "Highlight the Q4 throughput milestone."
    prs.save(str(path))
    return path


def _build_broken_pptx(path: Path) -> Path:
    prs = _new_widescreen_prs()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = RGBColor(255, 255, 255)

    # 1. Two heavily overlapping text boxes (SHAPE_COLLISION)
    box_a = slide.shapes.add_textbox(Inches(0.8), Inches(0.8), Inches(4.2), Inches(1.4))
    box_a.name = "OverlapBoxA"
    p_a = box_a.text_frame.paragraphs[0]
    p_a.text = "First colliding panel"
    p_a.font.name = "Arial"
    p_a.font.size = Pt(16)
    p_a.font.color.rgb = RGBColor(15, 23, 42)

    box_b = slide.shapes.add_textbox(Inches(2.2), Inches(1.2), Inches(4.2), Inches(1.4))
    box_b.name = "OverlapBoxB"
    p_b = box_b.text_frame.paragraphs[0]
    p_b.text = "Second colliding panel"
    p_b.font.name = "Georgia"
    p_b.font.size = Pt(16)
    p_b.font.color.rgb = RGBColor(15, 23, 42)

    # 2. Out-of-bounds shape protruding past right & bottom edges (OUT_OF_BOUNDS)
    oob = slide.shapes.add_textbox(Inches(11.4), Inches(6.6), Inches(3.2), Inches(1.5))
    oob.name = "OutOfBoundsBox"
    p_o = oob.text_frame.paragraphs[0]
    p_o.text = "Clipped off slide edge"
    p_o.font.name = "Verdana"
    p_o.font.size = Pt(14)
    p_o.font.color.rgb = RGBColor(15, 23, 42)

    # 3. Overflowing text box (TEXT_OVERFLOW)
    overflow = slide.shapes.add_textbox(Inches(0.8), Inches(3.1), Inches(4.0), Inches(1.1))
    overflow.name = "OverflowBox"
    overflow.text_frame.word_wrap = True
    p_ov = overflow.text_frame.paragraphs[0]
    p_ov.text = " ".join(
        ["Detailed distributed telemetry replication checkpoint benchmark summary"] * 18
    )
    p_ov.font.name = "Calibri"
    p_ov.font.size = Pt(22)
    p_ov.font.color.rgb = RGBColor(15, 23, 42)

    # 4. Low WCAG contrast + tiny font + 5th distinct font family (TOO_MANY_FONTS, TINY_FONT, LOW_CONTRAST)
    low_c = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(5.6), Inches(3.1), Inches(4.8), Inches(1.4)
    )
    low_c.name = "LowContrastCard"
    low_c.fill.solid()
    low_c.fill.fore_color.rgb = RGBColor(238, 240, 244)
    low_c.line.fill.background()
    p_lc = low_c.text_frame.paragraphs[0]
    p_lc.text = "Faint unreadable caption text"
    p_lc.font.name = "Trebuchet MS"
    p_lc.font.size = Pt(7.5)
    p_lc.font.color.rgb = RGBColor(208, 212, 218)

    prs.save(str(path))
    return path


def test_wcag_luminance_and_contrast_math() -> None:
    assert relative_luminance((0, 0, 0)) == pytest.approx(0.0, abs=1e-6)
    assert relative_luminance((255, 255, 255)) == pytest.approx(1.0, abs=1e-6)
    assert wcag_contrast_ratio((0, 0, 0), (255, 255, 255)) == pytest.approx(21.0, abs=1e-3)
    assert wcag_contrast_ratio((255, 255, 255), (0, 0, 0)) == pytest.approx(21.0, abs=1e-3)
    assert wcag_contrast_ratio((37, 99, 235), (37, 99, 235)) == pytest.approx(1.0, abs=1e-6)


def test_lint_valid_pptx_scores_high_with_zero_errors(tmp_path: Path) -> None:
    clean_path = _build_clean_pptx(tmp_path / "clean.pptx")
    report = lint_pptx_file(str(clean_path))

    assert report.is_valid is True
    assert report.error_count == 0
    assert report.score >= 95
    assert report.grade == "A"
    assert report.slide_count == 1
    assert report.slide_width_in == pytest.approx(13.333, abs=0.01)
    assert report.slide_height_in == pytest.approx(7.5, abs=0.01)

    payload = report.to_dict()
    assert payload["summary"]["status"] == "PASS"
    assert payload["ooxml_issues"] == []


def test_lint_broken_pptx_catches_all_geometry_typography_and_contrast_defects(
    tmp_path: Path,
) -> None:
    broken_path = _build_broken_pptx(tmp_path / "broken.pptx")
    report = lint_pptx_file(str(broken_path))

    codes = {issue.code for issue in report.all_issues}
    assert report.is_valid is False
    assert report.error_count >= 3
    assert report.score < 75

    assert "SHAPE_COLLISION" in codes
    assert "OUT_OF_BOUNDS" in codes
    assert "TEXT_OVERFLOW" in codes
    assert "TOO_MANY_FONTS" in codes
    assert "TINY_FONT" in codes
    assert "LOW_CONTRAST" in codes

    # Verify out-of-bounds edges reported accurately
    oob_issues = [i for i in report.slide_issues if i.code == "OUT_OF_BOUNDS"]
    assert len(oob_issues) == 1
    assert set(oob_issues[0].details["edges"]) == {"RIGHT", "BOTTOM"}

    # Verify contrast details reported accurately
    contrast_issues = [i for i in report.style_issues if i.code == "LOW_CONTRAST"]
    assert len(contrast_issues) == 1
    assert contrast_issues[0].details["contrast_ratio"] < 4.5


def test_lint_ooxml_integrity_dangling_rels_malformed_xml_invalid_zip_and_media(
    tmp_path: Path, bloated_pptx_factory: Callable[[Path, int], Path]
) -> None:
    clean_path = _build_clean_pptx(tmp_path / "base.pptx")

    # 1. Dangling relationship target in slide1.xml.rels
    dangling_path = tmp_path / "dangling_rels.pptx"
    with zipfile.ZipFile(clean_path, "r") as z_in:
        with zipfile.ZipFile(dangling_path, "w", compression=zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.infolist():
                data = z_in.read(item.filename)
                if item.filename == "ppt/slides/_rels/slide1.xml.rels":
                    rels_txt = data.decode("utf-8").replace(
                        "</Relationships>",
                        '<Relationship Id="rId777" '
                        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                        'Target="../media/missing_ghost.png"/></Relationships>',
                    )
                    data = rels_txt.encode("utf-8")
                z_out.writestr(item, data)

    dangling_rep = lint_pptx_file(str(dangling_path))
    assert dangling_rep.is_valid is False
    dangling_codes = [i.code for i in dangling_rep.ooxml_issues]
    assert "OOXML_DANGLING_REL" in dangling_codes
    dangling_item = next(i for i in dangling_rep.ooxml_issues if i.code == "OOXML_DANGLING_REL")
    assert "missing_ghost.png" in dangling_item.details["target"]

    # 2. Malformed XML part
    malformed_path = tmp_path / "malformed_xml.pptx"
    with zipfile.ZipFile(clean_path, "r") as z_in:
        with zipfile.ZipFile(malformed_path, "w", compression=zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.infolist():
                data = z_in.read(item.filename)
                if item.filename == "ppt/slides/slide1.xml":
                    data = b"<p:sld><unclosed>"
                z_out.writestr(item, data)

    malformed_rep = lint_pptx_file(str(malformed_path))
    assert malformed_rep.is_valid is False
    assert any(i.code == "OOXML_MALFORMED_XML" for i in malformed_rep.ooxml_issues)

    # 3. Non-ZIP file
    not_zip = tmp_path / "corrupt.pptx"
    not_zip.write_text("definitely not a zip archive", encoding="utf-8")
    corrupt_rep = lint_pptx_file(str(not_zip))
    assert corrupt_rep.is_valid is False
    assert corrupt_rep.score == 0
    assert corrupt_rep.grade == "F"
    assert any(i.code == "OOXML_INVALID_ZIP" for i in corrupt_rep.ooxml_issues)

    # 4. Orphaned media & >5MB embedded video warnings
    bloated_path = bloated_pptx_factory(tmp_path / "bloated_6mb.pptx", 6 * 1024 * 1024)
    bloated_rep = lint_pptx_file(str(bloated_path))
    media_codes = {i.code for i in bloated_rep.ooxml_issues}
    assert "ORPHANED_MEDIA" in media_codes
    assert "LARGE_VIDEO" in media_codes


def test_inspect_pptx_file_extracts_slides_shapes_tables_charts_and_notes(tmp_path: Path) -> None:
    pptx_path = tmp_path / "inspect_rich.pptx"
    prs = _new_widescreen_prs()
    prs.core_properties.title = "Inspection Target"
    prs.core_properties.author = "Verifier"

    slide = prs.slides.add_slide(prs.slide_layouts[6])

    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(10.0), Inches(0.8))
    p = tb.text_frame.paragraphs[0]
    p.text = "System Inventory Overview"
    p.font.name = "Segoe UI"
    p.font.size = Pt(28)

    # Table (3x2)
    tbl_shape = slide.shapes.add_table(3, 2, Inches(0.6), Inches(1.5), Inches(5.2), Inches(2.5))
    tbl = tbl_shape.table
    tbl.cell(0, 0).text = "Service"
    tbl.cell(0, 1).text = "Status"
    tbl.cell(1, 0).text = "API Gateway"
    tbl.cell(1, 1).text = "Healthy"
    tbl.cell(2, 0).text = "Search Index"
    tbl.cell(2, 1).text = "Degraded"

    # Native chart
    cdata = CategoryChartData()
    cdata.categories = ["Jan", "Feb", "Mar"]
    cdata.add_series("Requests", (10, 20, 35))
    slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED,
        Inches(6.4),
        Inches(1.5),
        Inches(6.0),
        Inches(4.0),
        cdata,
    )

    slide.notes_slide.notes_text_frame.text = "Mention Search Index mitigation plan."
    prs.save(str(pptx_path))

    insp = inspect_pptx_file(str(pptx_path))
    assert insp.slide_count == 1
    assert insp.aspect_ratio == "16:9"
    assert insp.core_properties["title"] == "Inspection Target"
    assert len(insp.slide_masters) >= 1
    assert "Segoe UI" in insp.font_families

    s1 = insp.slides[0]
    assert s1.title == "System Inventory Overview"
    assert s1.notes == "Mention Search Index mitigation plan."
    assert s1.shape_count == 3

    table_shapes = [sh for sh in s1.shapes if sh.has_table]
    assert len(table_shapes) == 1
    assert table_shapes[0].table_rows == 3
    assert table_shapes[0].table_cols == 2
    assert table_shapes[0].table_preview[0] == ["Service", "Status"]
    assert table_shapes[0].table_preview[1] == ["API Gateway", "Healthy"]

    chart_shapes = [sh for sh in s1.shapes if sh.has_chart]
    assert len(chart_shapes) == 1
    assert chart_shapes[0].chart_type == "BAR_CLUSTERED"

    # Serialization round-trip check
    dumped = insp.to_dict()
    assert dumped["slide_count"] == 1
    assert len(dumped["slides"][0]["shapes"]) == 3


def test_fix_pptx_file_repairs_bounds_and_overflow_and_improves_score(tmp_path: Path) -> None:
    src_path = tmp_path / "needs_fix.pptx"
    out_path = tmp_path / "fixed.pptx"

    prs = _new_widescreen_prs()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = RGBColor(255, 255, 255)

    # Shape 1: Protrudes off left & top edges
    oob_left = slide.shapes.add_textbox(Inches(-0.8), Inches(-0.4), Inches(4.0), Inches(1.0))
    oob_left.name = "ProtrudingTopLeft"
    p1 = oob_left.text_frame.paragraphs[0]
    p1.text = "Clamped Header"
    p1.font.name = "Calibri"
    p1.font.size = Pt(20)
    p1.font.color.rgb = RGBColor(15, 23, 42)

    # Shape 2: Protrudes off right & bottom edges
    oob_right = slide.shapes.add_textbox(Inches(11.6), Inches(6.8), Inches(3.2), Inches(1.2))
    oob_right.name = "ProtrudingBottomRight"
    p2 = oob_right.text_frame.paragraphs[0]
    p2.text = "Clamped Footer Card"
    p2.font.name = "Calibri"
    p2.font.size = Pt(14)
    p2.font.color.rgb = RGBColor(15, 23, 42)

    # Shape 3: Moderately overflowing text that fits cleanly once scaled down above 10pt
    ov_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(6.0), Inches(1.6))
    ov_box.name = "OverflowingSummary"
    ov_box.text_frame.word_wrap = False
    p3 = ov_box.text_frame.paragraphs[0]
    p3.text = (
        "Platform throughput grew steadily across all clusters after migrating to streaming "
        "ingestion pipelines, reducing tail latency and cutting compute waste across every "
        "production deployment zone in Q4."
    )
    p3.font.name = "Calibri"
    p3.font.size = Pt(28)
    p3.font.color.rgb = RGBColor(15, 23, 42)

    prs.save(str(src_path))

    before = lint_pptx_file(str(src_path))
    before_codes = [i.code for i in before.slide_issues]
    assert before_codes.count("OUT_OF_BOUNDS") == 2
    assert before_codes.count("TEXT_OVERFLOW") == 1

    fix_res = fix_pptx_file(str(src_path), str(out_path), min_font_pt=10.0)
    assert out_path.is_file()
    assert fix_res["fixes_count"] == 3
    assert fix_res["after_score"] > fix_res["before_score"]
    assert fix_res["after_error_count"] < fix_res["before_error_count"]
    assert fix_res["after_issues"] < fix_res["before_issues"]

    after = lint_pptx_file(str(out_path))
    after_codes = [i.code for i in after.slide_issues]
    assert "OUT_OF_BOUNDS" not in after_codes
    assert "TEXT_OVERFLOW" not in after_codes
    assert after.is_valid is True

    # Verify saved PPTX actually has word_wrap enabled and reduced font size
    reloaded = Presentation(str(out_path))
    ov_reloaded = next(
        sh for sh in reloaded.slides[0].shapes if sh.name == "OverflowingSummary"
    )
    assert ov_reloaded.text_frame.word_wrap is True
    assert ov_reloaded.text_frame.paragraphs[0].font.size.pt < 28.0
    assert ov_reloaded.text_frame.paragraphs[0].font.size.pt >= 10.0


def test_linter_missing_file_raises_file_not_found(tmp_path: Path) -> None:
    missing = str(tmp_path / "does_not_exist.pptx")
    with pytest.raises(FileNotFoundError):
        lint_pptx_file(missing)
    with pytest.raises(FileNotFoundError):
        inspect_pptx_file(missing)
    with pytest.raises(FileNotFoundError):
        fix_pptx_file(missing, str(tmp_path / "out.pptx"))
