"""Tests for pptx_pro.compiler end-to-end PPTX compilation."""

from __future__ import annotations

import base64
import io
from pathlib import Path

from PIL import Image
from pptx import Presentation

from pptx_pro.compiler import PresentationCompiler, compile_presentation_dsl
from pptx_pro.dsl import (
    ChartElement,
    ChartSeries,
    ImageElement,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TableElement,
    TemplateTagsElement,
    TextBoxElement,
    TwoColumnSplitElement,
)

REPO_ROOT = Path(__file__).resolve().parent.parent


def _make_tiny_png_base64() -> str:
    buf = io.BytesIO()
    img = Image.new("RGB", (32, 32), color=(37, 99, 235))
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def test_compile_sample_deck_end_to_end(tmp_path: Path) -> None:
    sample_json = REPO_ROOT / "examples" / "sample_deck.json"
    out_pptx = tmp_path / "sample_out.pptx"

    ok, msg = compile_presentation_dsl(
        spec=str(sample_json),
        output_pptx_path=str(out_pptx),
        run_pre_check=True,
        auto_fix=True,
    )
    assert ok is True, msg
    assert out_pptx.is_file()
    assert out_pptx.stat().st_size > 10_000

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 3
    assert prs.core_properties.title == "Q4 Engineering & Product Review"

    # Slide 1: KPI row (4 cards) + milestones table + speaker notes
    s1_texts = [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame]
    assert any("Q4 Engineering & Product Performance" in t for t in s1_texts)
    assert any("99.98%" in t for t in s1_texts)
    assert any(sh.has_table for sh in prs.slides[0].shapes)
    assert "zero P1 incidents" in prs.slides[0].notes_slide.notes_text_frame.text

    # Slide 2: grouped_bar chart (picture) + roadmap table
    s2_texts = [sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame]
    assert any("Quarterly Throughput & Architecture Roadmap" in t for t in s2_texts)
    assert any(sh.has_table for sh in prs.slides[1].shapes)
    assert len(prs.slides[1].shapes) >= 5

    # Slide 3: two-column split (line chart + bullet textbox)
    s3_texts = [sh.text_frame.text for sh in prs.slides[2].shapes if sh.has_text_frame]
    assert any("API Latency Trajectory & Q1 Commitments" in t for t in s3_texts)
    assert any("Key Q1 Engineering Commitments:" in t for t in s3_texts)


def test_compile_multi_element_deck_all_chart_types_and_image(tmp_path: Path) -> None:
    png_b64 = _make_tiny_png_base64()
    deck = PresentationDSL(
        meta=PresentationMeta(
            title="Multi-Element Verification Deck",
            subtitle="All DSL Element Types",
            author="QA Automation",
        ),
        slides=[
            SlideDSL(
                id="s_kpi_charts",
                title="KPIs & Stacked / Horizontal Charts",
                category="Analytics",
                elements=[
                    KPIRowElement(
                        id="row_top",
                        start_left=0.8,
                        start_top=1.5,
                        card_width=3.6,
                        card_height=1.1,
                        gap=0.3,
                        cards=[
                            KPICardElement(id="c1", title="Revenue", value="$14.2M", subtitle="+19%"),
                            KPICardElement(id="c2", title="Retention", value="96.4%", subtitle="+1.2 pts"),
                            KPICardElement(id="c3", title="NPS", value="68", subtitle="Top quartile"),
                        ],
                    ),
                    ChartElement(
                        id="stacked_chart",
                        left=0.8,
                        top=2.9,
                        width=5.5,
                        height=3.8,
                        chart_type="stacked_bar",
                        chart_title="Stacked Load",
                        categories=["Q1", "Q2", "Q3"],
                        series=[
                            ChartSeries(name="Web", values=[12, 15, 19]),
                            ChartSeries(name="API", values=[8, 11, 14]),
                        ],
                    ),
                    ChartElement(
                        id="hbar_chart",
                        left=6.8,
                        top=2.9,
                        width=5.5,
                        height=3.8,
                        chart_type="horizontal_bar",
                        chart_title="Regional Share",
                        categories=["North", "South", "West"],
                        series=[ChartSeries(name="Share", values=[45, 32, 23])],
                    ),
                ],
            ),
            SlideDSL(
                id="s_split_donut_img",
                title="Donut Split, Table & Base64 Image",
                elements=[
                    TwoColumnSplitElement(
                        id="split_2",
                        left=0.8,
                        top=1.5,
                        height=3.6,
                        left_width=5.4,
                        right_width=5.6,
                        split_gap=0.4,
                        left_element=ChartElement(
                            id="donut_chart",
                            chart_type="donut",
                            chart_title="Budget Mix",
                            categories=["R&D", "Infra", "Security"],
                            series=[ChartSeries(name="Mix", values=[50, 30, 20])],
                        ),
                        right_element=TableElement(
                            id="summary_tbl",
                            headers=["Area", "Status"],
                            rows=[["Cloud", "Healthy"], ["Search", "Critical"]],
                            chronic_column=1,
                            chronic_values=["Critical"],
                        ),
                    ),
                    ImageElement(
                        id="badge_img",
                        left=0.8,
                        top=5.4,
                        width=1.2,
                        height=1.2,
                        image_base64=png_b64,
                    ),
                    TextBoxElement(
                        id="tag_box",
                        left=2.4,
                        top=5.4,
                        width=9.6,
                        height=1.2,
                        text="Release: {{RELEASE_TAG}}",
                        font_size=13.0,
                    ),
                    TemplateTagsElement(
                        id="tag_replacer",
                        z_index=10,
                        replacements={"{{RELEASE_TAG}}": "v0.1.0-GA"},
                    ),
                ],
            ),
        ],
    )

    out_pptx = tmp_path / "multi_elem.pptx"
    ok, msg = PresentationCompiler(deck).compile(str(out_pptx), run_pre_check=True, auto_fix=True)
    assert ok is True, msg

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 2
    s2_texts = [sh.text_frame.text for sh in prs.slides[1].shapes if sh.has_text_frame]
    assert any("v0.1.0-GA" in t for t in s2_texts)
    assert any(sh.has_table for sh in prs.slides[1].shapes)


def test_compile_rejects_unfixed_collision_when_auto_fix_disabled(tmp_path: Path) -> None:
    colliding_deck = PresentationDSL(
        slides=[
            SlideDSL(
                id="s_bad",
                elements=[
                    TextBoxElement(id="a", left=1.0, top=1.5, width=4.0, height=2.0, text="A"),
                    TextBoxElement(id="b", left=2.0, top=2.0, width=4.0, height=2.0, text="B"),
                ],
            )
        ]
    )
    out_pptx = tmp_path / "should_fail.pptx"
    ok, msg = PresentationCompiler(colliding_deck).compile(
        str(out_pptx), run_pre_check=True, auto_fix=False
    )
    assert ok is False
    assert "violation" in msg.lower()
    assert not out_pptx.exists()

    # With auto_fix=True it resolves and compiles cleanly
    out_fixed = tmp_path / "should_pass.pptx"
    ok_fixed, msg_fixed = PresentationCompiler(colliding_deck).compile(
        str(out_fixed), run_pre_check=True, auto_fix=True
    )
    assert ok_fixed is True, msg_fixed
    assert out_fixed.is_file()
    prs = Presentation(str(out_fixed))
    assert len(prs.slides) == 1
