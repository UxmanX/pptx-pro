"""Tests for native OOXML charts, speaker notes, rich text, and Markdown-to-PPTX compilation."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from pptx_pro.compiler import PresentationCompiler, parse_rich_text_runs
from pptx_pro.dsl import (
    ChartElement,
    ChartSeries,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TextBoxElement,
)
from pptx_pro.geometry import DeterministicGeometricAuditor
from pptx_pro.linter import inspect_pptx_file, lint_pptx_file
from pptx_pro.markdown_parser import compile_markdown_deck, parse_markdown_to_dsl

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_native_editable_charts_vs_matplotlib_picture_mode(tmp_path: Path) -> None:
    deck = PresentationDSL(
        meta=PresentationMeta(title="Native vs Matplotlib Charts"),
        slides=[
            SlideDSL(
                id="s_native_col_line",
                title="Native Clustered & Line Charts",
                elements=[
                    ChartElement(
                        id="native_bar",
                        left=0.65,
                        top=1.6,
                        width=5.8,
                        height=4.8,
                        chart_type="grouped_bar",
                        render_mode="native",
                        chart_title="Native Bar",
                        categories=["Q1", "Q2", "Q3"],
                        series=[
                            ChartSeries(name="2025", values=[10, 14, 18]),
                            ChartSeries(name="2026", values=[15, 21, 28]),
                        ],
                    ),
                    ChartElement(
                        id="native_line",
                        left=6.85,
                        top=1.6,
                        width=5.8,
                        height=4.8,
                        chart_type="line",
                        render_mode="native",
                        chart_title="Native Line",
                        categories=["Q1", "Q2", "Q3"],
                        series=[ChartSeries(name="Latency", values=[120, 95, 68])],
                    ),
                ],
            ),
            SlideDSL(
                id="s_native_stacked_donut",
                title="Native Stacked & Donut Charts",
                elements=[
                    ChartElement(
                        id="native_stacked",
                        left=0.65,
                        top=1.6,
                        width=5.8,
                        height=4.8,
                        chart_type="stacked_bar",
                        render_mode="native",
                        categories=["North", "South"],
                        series=[
                            ChartSeries(name="A", values=[30, 40]),
                            ChartSeries(name="B", values=[20, 15]),
                        ],
                    ),
                    ChartElement(
                        id="native_donut",
                        left=6.85,
                        top=1.6,
                        width=5.8,
                        height=4.8,
                        chart_type="donut",
                        render_mode="native",
                        categories=["Infra", "R&D", "Security"],
                        series=[ChartSeries(name="Share", values=[45, 35, 20])],
                    ),
                ],
            ),
            SlideDSL(
                id="s_matplotlib",
                title="Matplotlib 300-DPI Raster Chart",
                elements=[
                    ChartElement(
                        id="mpl_bar",
                        left=0.8,
                        top=1.6,
                        width=11.6,
                        height=4.8,
                        chart_type="horizontal_bar",
                        render_mode="matplotlib",
                        chart_title="Matplotlib Picture",
                        categories=["US", "EU", "APAC"],
                        series=[ChartSeries(name="Traffic", values=[52, 31, 17])],
                    ),
                ],
            ),
        ],
    )

    out_pptx = tmp_path / "charts_modes.pptx"
    ok, msg = PresentationCompiler(deck).compile(str(out_pptx), run_pre_check=True, auto_fix=False)
    assert ok is True, msg

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 3

    # Slide 1 & 2: real editable PowerPoint charts (has_chart == True), no picture fallback
    s1_charts = [sh for sh in prs.slides[0].shapes if sh.has_chart]
    s1_pics = [sh for sh in prs.slides[0].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(s1_charts) == 2
    assert len(s1_pics) == 0

    s2_charts = [sh for sh in prs.slides[1].shapes if sh.has_chart]
    assert len(s2_charts) == 2

    # Slide 3: matplotlib mode embeds a Picture, NOT a native chart
    s3_charts = [sh for sh in prs.slides[2].shapes if sh.has_chart]
    s3_pics = [sh for sh in prs.slides[2].shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(s3_charts) == 0
    assert len(s3_pics) == 1


def test_speaker_notes_rich_text_runs_and_dark_slide_background(tmp_path: Path) -> None:
    parsed = parse_rich_text_runs("Run `deploy` with **zero downtime** and *full* ***trace***.")
    assert ("deploy", False, False, True) in parsed
    assert ("zero downtime", True, False, False) in parsed
    assert ("full", False, True, False) in parsed
    assert ("trace", True, True, False) in parsed

    deck = PresentationDSL(
        meta=PresentationMeta(title="Rich Text & Notes", theme_preset="midnight_dark"),
        slides=[
            SlideDSL(
                id="s_rich",
                title="Rich Formatting Verification",
                notes="Presenter cue: highlight the 99.99% uptime guarantee.",
                footer="Confidential · Engineering Review",
                show_slide_number=True,
                elements=[
                    TextBoxElement(
                        id="rich_box",
                        left=0.8,
                        top=1.7,
                        width=11.6,
                        height=4.5,
                        text="Achieved **99.99% uptime** using *active-active* `edge-mesh` routing.",
                        bullet_points=[
                            "**Primary:** Reduced tail latency by *38%*.",
                            "  - Sub-item running `cache-v2` globally.",
                        ],
                        font_size=15.0,
                        rich_text=True,
                    )
                ],
            )
        ],
    )

    out_pptx = tmp_path / "rich_notes.pptx"
    ok, msg = PresentationCompiler(deck).compile(str(out_pptx), run_pre_check=True, auto_fix=False)
    assert ok is True, msg

    prs = Presentation(str(out_pptx))
    slide = prs.slides[0]

    # 1. Speaker notes populated cleanly
    assert slide.has_notes_slide
    assert "99.99% uptime guarantee" in slide.notes_slide.notes_text_frame.text

    # 2. Dark background color applied
    assert str(slide.background.fill.fore_color.rgb) == "0B1120"

    # 3. Inspect runs in rich textbox: bold, italic, code font, and ZERO leaked markdown delimiters
    rich_shape = next(
        sh
        for sh in slide.shapes
        if sh.has_text_frame and "99.99% uptime" in sh.text_frame.text
    )
    full_text = rich_shape.text_frame.text
    assert "**" not in full_text
    assert "`" not in full_text
    assert "*active-active*" not in full_text

    all_runs = [r for p in rich_shape.text_frame.paragraphs for r in p.runs]
    bold_runs = [r.text for r in all_runs if r.font.bold is True]
    italic_runs = [r.text for r in all_runs if r.font.italic is True]
    code_runs = [r.text for r in all_runs if r.font.name == "Consolas"]

    assert any("99.99% uptime" in t for t in bold_runs)
    assert any("Primary:" in t for t in bold_runs)
    assert any("active-active" in t for t in italic_runs)
    assert any("38%" in t for t in italic_runs)
    assert any("edge-mesh" in t for t in code_runs)
    assert any("cache-v2" in t for t in code_runs)


def test_showcase_markdown_compiles_and_passes_linter_cleanly(tmp_path: Path) -> None:
    md_path = REPO_ROOT / "examples" / "showcase_deck.md"
    md_text = md_path.read_text(encoding="utf-8")

    # 1. Parse Markdown -> PresentationDSL and audit deterministically
    dsl = parse_markdown_to_dsl(md_text)
    assert len(dsl.slides) == 6
    assert dsl.meta.theme_preset == "modern_cobalt"
    assert "Nimbus Cloud" in dsl.meta.title

    auditor = DeterministicGeometricAuditor()
    audit_rep = auditor.audit_presentation(dsl)
    assert audit_rep.is_valid is True, audit_rep.to_dict()

    # 2. Compile directly via compile_markdown_deck
    out_pptx = tmp_path / "showcase_compiled.pptx"
    ok, msg, compiled_dsl = compile_markdown_deck(md_text, str(out_pptx), auto_fix=True)
    assert ok is True, msg
    assert out_pptx.is_file()
    assert len(compiled_dsl.slides) == 6

    # 3. Verify compiled PPTX contents via inspect_pptx_file and python-pptx
    insp = inspect_pptx_file(str(out_pptx))
    assert insp.slide_count == 6
    assert insp.aspect_ratio == "16:9"
    # Every slide in showcase_deck.md has speaker notes
    assert all(s.notes for s in insp.slides)
    # Slides 2 and 3 have native editable charts
    assert any(sh.has_chart for sh in insp.slides[1].shapes)
    assert any(sh.has_chart for sh in insp.slides[2].shapes)
    # Slide 5 has a structured table
    assert any(sh.has_table for sh in insp.slides[4].shapes)

    # Zero leaked ** markers anywhere across the compiled deck
    prs = Presentation(str(out_pptx))
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                assert "**" not in shape.text_frame.text

    # 4. Universal PPTX Linter passes cleanly with 0 errors and Grade A
    lint_rep = lint_pptx_file(str(out_pptx))
    assert lint_rep.is_valid is True, lint_rep.to_dict()
    assert lint_rep.error_count == 0
    assert lint_rep.score >= 90
    assert lint_rep.grade == "A"


def test_markdown_theme_override_and_auto_layout_inference(tmp_path: Path) -> None:
    raw_md = """---
title: Auto-Inferred Architecture Deck
author: Systems Team
theme: modern_cobalt
---

# Auto-Inferred Architecture Deck

## Zero-coordinate Markdown slides without explicit layout tags

---

# Service KPIs

> KPI: Availability | 99.99% | Global SLA
> KPI: Throughput | 2.4M RPS | Peak Q4
> KPI: Error Rate | 0.01% | Below Target

- **Multi-region failover** validated under chaos drills.

---

# Component Comparison

### Before

- Single region deployment
- Manual scaling triggers

### After

- Multi-region active-active
- Predictive autoscaling

---

# Roadmap Phases

### Q1 | Core Upgrade

- Ship streaming ingestion

### Q2 | Global Edge

- Expand to 40 PoPs

### Q3 | Security

- Complete SOC2 Type II
"""
    # Override theme to midnight_dark
    out_pptx = tmp_path / "auto_dark.pptx"
    ok, msg, dsl = compile_markdown_deck(raw_md, str(out_pptx), theme="midnight_dark")
    assert ok is True, msg
    assert dsl.meta.theme_preset == "midnight_dark"
    assert len(dsl.slides) == 4
    assert [s.layout for s in dsl.slides] == [
        "title",
        "kpi_dashboard",
        "two_column_comparison",
        "timeline_roadmap",
    ]
    lint_rep = lint_pptx_file(str(out_pptx))
    assert lint_rep.is_valid is True
    assert lint_rep.error_count == 0
