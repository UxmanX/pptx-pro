"""Tests for pptx_pro.patcher surgical patches and closed-loop auto_resolve_violations."""

from __future__ import annotations

import pytest

from pptx_pro.dsl import (
    ChartElement,
    ChartSeries,
    ElementDSL,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    SlideDSL,
    TableElement,
    TextBoxElement,
    TwoColumnSplitElement,
)
from pptx_pro.geometry import DeterministicGeometricAuditor
from pptx_pro.patcher import ParametricPatch, apply_patches, auto_resolve_violations


def _build_patch_target_deck() -> PresentationDSL:
    slide = SlideDSL(
        id="s1",
        elements=[
            TextBoxElement(
                id="tb1",
                left=1.0,
                top=1.5,
                width=4.0,
                height=2.0,
                text="Original text",
                font_size=14.0,
                font_color="#0F172A",
            ),
            KPIRowElement(
                id="row1",
                start_left=1.0,
                start_top=4.0,
                card_width=2.5,
                card_height=1.1,
                gap=0.2,
                cards=[
                    KPICardElement(
                        id="card_a",
                        title="Latency",
                        value="90 ms",
                        subtitle="P95",
                        accent_color="#2563EB",
                    ),
                ],
            ),
            TableElement(
                id="tbl1",
                left=6.0,
                top=1.5,
                width=5.5,
                height=2.5,
                headers=["Item", "Status"],
                rows=[["API", "OK"]],
                header_bg="#0F172A",
            ),
            ChartElement(
                id="chart1",
                left=6.0,
                top=4.3,
                width=5.5,
                height=2.4,
                chart_type="bar",
                categories=["Q1", "Q2"],
                series=[ChartSeries(name="Throughput", values=[10, 20], color="#2563EB")],
            ),
        ],
    )
    return PresentationDSL(slides=[slide])


def test_surgical_patches_all_operations_without_mutating_input() -> None:
    original = _build_patch_target_deck()
    original_snapshot = original.to_dict()

    patches = [
        ParametricPatch(op="shift", slide_id="s1", element_id="tb1", dx=0.5, dy=-0.25),
        ParametricPatch(op="reposition", slide_id="s1", element_id="tbl1", left=6.5, top=1.75),
        ParametricPatch(op="resize", slide_id="s1", element_id="tb1", width=4.8, height=2.2),
        ParametricPatch(op="adjust_font", slide_id="s1", element_id="tb1", font_size=11.5),
        ParametricPatch(op="replace_text", slide_id="s1", element_id="tb1", text="Updated copy"),
        ParametricPatch(op="set_color", slide_id="s1", element_id="tb1", color="#DC2626"),
        ParametricPatch(
            op="replace_text",
            slide_id="s1",
            element_id="card_a",
            extra_params={"title": "P95 Latency", "value": "72 ms", "subtitle": "-20% QoQ"},
        ),
        ParametricPatch(op="set_color", slide_id="s1", element_id="card_a", color="#10B981"),
        ParametricPatch(op="set_color", slide_id="s1", element_id="tbl1", color="#0EA5E9"),
        ParametricPatch(op="set_color", slide_id="s1", element_id="chart1", color="#F59E0B"),
    ]

    patched = apply_patches(original, patches)

    # Original presentation must remain unmodified
    assert original.to_dict() == original_snapshot

    elems = {e.id: e for e in patched.slides[0].elements}
    tb = elems["tb1"]
    assert isinstance(tb, TextBoxElement)
    assert tb.left == pytest.approx(1.5)
    assert tb.top == pytest.approx(1.25)
    assert tb.width == pytest.approx(4.8)
    assert tb.height == pytest.approx(2.2)
    assert tb.font_size == pytest.approx(11.5)
    assert tb.text == "Updated copy"
    assert tb.font_color == "#DC2626"

    row = elems["row1"]
    assert isinstance(row, KPIRowElement)
    card = row.cards[0]
    assert card.title == "P95 Latency"
    assert card.value == "72 ms"
    assert card.subtitle == "-20% QoQ"
    assert card.accent_color == "#10B981"

    tbl = elems["tbl1"]
    assert isinstance(tbl, TableElement)
    assert tbl.left == pytest.approx(6.5)
    assert tbl.top == pytest.approx(1.75)
    assert tbl.header_bg == "#0EA5E9"

    chart = elems["chart1"]
    assert isinstance(chart, ChartElement)
    assert chart.series[0].color == "#F59E0B"


def test_patch_two_column_split_children() -> None:
    deck = PresentationDSL(
        slides=[
            SlideDSL(
                id="s_split",
                elements=[
                    TwoColumnSplitElement(
                        id="split_box",
                        left=0.8,
                        top=1.5,
                        height=4.5,
                        left_width=5.5,
                        right_width=5.5,
                        split_gap=0.4,
                        left_element=TextBoxElement(
                            id="left_tb",
                            text="Left content",
                            font_size=18.0,
                        ),
                        right_element=TextBoxElement(
                            id="right_tb",
                            text="Right content",
                            font_size=14.0,
                        ),
                    )
                ],
            )
        ]
    )

    patched = apply_patches(
        deck,
        [
            {"op": "adjust_font", "slide_id": "s_split", "element_id": "left_tb", "font_size": 12.0},
            {"op": "resize", "slide_id": "s_split", "element_id": "right_tb", "width": 5.0},
        ],
    )
    split_elem = patched.slides[0].elements[0]
    assert isinstance(split_elem, TwoColumnSplitElement)
    assert isinstance(split_elem.left_element, TextBoxElement)
    assert split_elem.left_element.font_size == pytest.approx(12.0)
    assert split_elem.right_width == pytest.approx(5.0)
    assert split_elem.width == pytest.approx(10.9)


def test_auto_resolve_violations_converges_to_zero_violations() -> None:
    dense_text = " ".join(
        [
            "Quarterly reliability review covering zero-downtime regional failovers,",
            "distributed caching improvements, and automated release pipelines.",
        ]
        * 6
    )
    broken_deck = PresentationDSL(
        slides=[
            SlideDSL(
                id="s_broken",
                elements=[
                    # Left + top margin breach
                    ElementDSL(id="e_margin", left=0.1, top=0.2, width=3.5, height=1.5),
                    # Colliding pair
                    ElementDSL(id="e_top", left=1.0, top=2.2, width=4.0, height=1.8),
                    ElementDSL(id="e_overlap", left=2.0, top=3.2, width=4.0, height=1.8),
                    # Right margin breach + overflowing textbox
                    TextBoxElement(
                        id="tb_overflow",
                        left=7.5,
                        top=1.5,
                        width=6.2,
                        height=1.5,
                        text=dense_text,
                        font_size=22.0,
                    ),
                ],
            )
        ]
    )

    auditor = DeterministicGeometricAuditor()
    before_report = auditor.audit_presentation(broken_deck)
    assert not before_report.is_valid
    assert len(before_report.slide_reports["s_broken"].collisions) >= 1
    assert len(before_report.slide_reports["s_broken"].margin_breaches) >= 1
    assert len(before_report.slide_reports["s_broken"].text_overflows) >= 1

    fixed_deck, applied_patches, is_valid = auto_resolve_violations(
        broken_deck, max_iterations=5, auditor=auditor
    )
    assert is_valid is True
    assert len(applied_patches) >= 3

    after_report = auditor.audit_presentation(fixed_deck)
    assert after_report.is_valid is True
    slide_after = after_report.slide_reports["s_broken"]
    assert slide_after.collisions == []
    assert slide_after.margin_breaches == []
    assert slide_after.text_overflows == []
