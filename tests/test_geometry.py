"""Tests for pptx_pro.geometry Stage A deterministic geometric auditing."""

from __future__ import annotations

import pytest

from pptx_pro import geometry
from pptx_pro.dsl import (
    ElementDSL,
    PresentationDSL,
    SlideDSL,
    TemplateTagsElement,
    TextBoxElement,
)
from pptx_pro.geometry import (
    BoundingBox,
    DeterministicGeometricAuditor,
    estimate_text_capacity,
    find_font_path,
)


def test_bounding_box_intersection_and_iou() -> None:
    box_a = BoundingBox(left=1.0, top=1.0, width=2.0, height=2.0)
    box_b = BoundingBox(left=2.0, top=1.0, width=2.0, height=2.0)
    box_disjoint = BoundingBox(left=5.0, top=5.0, width=1.0, height=1.0)
    box_inner = BoundingBox(left=1.2, top=1.2, width=1.0, height=1.0)

    assert box_a.intersects(box_b)
    assert box_a.intersection_area(box_b) == pytest.approx(2.0)
    # Union = 4 + 4 - 2 = 6 -> IoU = 2/6 = 1/3
    assert box_a.iou(box_b) == pytest.approx(1.0 / 3.0)

    assert not box_a.intersects(box_disjoint)
    assert box_a.intersection_box(box_disjoint) is None
    assert box_a.iou(box_disjoint) == 0.0

    assert box_a.contains(box_inner)
    assert not box_inner.contains(box_a)


def test_aabb_collision_detection_and_container_exemption() -> None:
    slide = SlideDSL(
        id="s_collision",
        elements=[
            ElementDSL(id="bg_container", left=0.8, top=1.2, width=10.0, height=5.0, is_container=True),
            ElementDSL(id="box_a", left=1.0, top=1.5, width=4.0, height=2.5),
            ElementDSL(id="box_b", left=3.0, top=2.0, width=4.0, height=2.5),
            TemplateTagsElement(id="tags_only", replacements={"{{K}}": "V"}),
        ],
    )
    auditor = DeterministicGeometricAuditor()
    report = auditor.audit_slide(slide)

    assert not report.is_valid
    assert len(report.collisions) == 1
    collision = report.collisions[0]
    assert {collision.element_a_id, collision.element_b_id} == {"box_a", "box_b"}
    assert collision.overlap_area == pytest.approx(4.0)
    assert collision.iou == pytest.approx(4.0 / 16.0)
    assert collision.suggested_fix is not None
    assert collision.suggested_fix["op"] == "shift"


def test_margin_breaches_all_four_edges() -> None:
    slide = SlideDSL(
        id="s_margins",
        elements=[
            ElementDSL(id="left_breach", left=0.1, top=1.0, width=1.5, height=1.0),
            ElementDSL(id="top_breach", left=2.5, top=0.1, width=1.5, height=1.0),
            ElementDSL(id="right_breach", left=11.5, top=2.0, width=2.0, height=1.0),
            ElementDSL(id="bottom_breach", left=5.0, top=6.5, width=2.0, height=1.2),
        ],
    )
    auditor = DeterministicGeometricAuditor(
        margin_left=0.5, margin_right=0.5, margin_top=0.5, margin_bottom=0.5
    )
    report = auditor.audit_slide(slide, canvas_width=13.333, canvas_height=7.5)

    assert not report.is_valid
    breach_map = {m.element_id: m.breach_type for m in report.margin_breaches}
    assert breach_map == {
        "left_breach": "LEFT",
        "top_breach": "TOP",
        "right_breach": "RIGHT",
        "bottom_breach": "BOTTOM",
    }
    assert len(report.suggested_patches) == 4


def test_text_overflow_pillow_font_metrics_and_heuristic_fallback(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    long_text = " ".join(["Enterprise architecture scalability roadmap milestone"] * 25)
    overflow_slide = SlideDSL(
        id="s_overflow",
        elements=[
            TextBoxElement(
                id="dense_tb",
                left=1.0,
                top=1.5,
                width=4.0,
                height=1.2,
                text=long_text,
                font_size=22.0,
            )
        ],
    )

    # 1. Pillow TrueType glyph-metrics path (Matplotlib bundles DejaVuSans.ttf cross-platform)
    font_path = find_font_path("Segoe UI")
    assert font_path is not None

    auditor_pil = DeterministicGeometricAuditor(use_font_metrics=True)
    report_pil = auditor_pil.audit_slide(overflow_slide)
    assert not report_pil.is_valid
    assert len(report_pil.text_overflows) == 1
    pil_ov = report_pil.text_overflows[0]
    assert pil_ov.used_font_metrics is True
    assert pil_ov.overflow_ratio > 1.05
    assert 7.0 <= pil_ov.suggested_max_font_size < 22.0

    # 2. Explicit heuristic fallback via use_font_metrics=False
    auditor_heur = DeterministicGeometricAuditor(use_font_metrics=False)
    report_heur = auditor_heur.audit_slide(overflow_slide)
    assert not report_heur.is_valid
    assert len(report_heur.text_overflows) == 1
    assert report_heur.text_overflows[0].used_font_metrics is False
    assert report_heur.text_overflows[0].overflow_ratio > 1.05

    # 3. Graceful fallback when no TTF font is found on the system
    geometry._load_truetype_font.cache_clear()
    monkeypatch.setattr(geometry, "find_font_path", lambda font_name=None, bold=False: None)
    try:
        report_no_ttf = auditor_pil.audit_slide(overflow_slide)
        assert not report_no_ttf.is_valid
        assert len(report_no_ttf.text_overflows) == 1
        assert report_no_ttf.text_overflows[0].used_font_metrics is False
    finally:
        geometry._load_truetype_font.cache_clear()


def test_estimate_text_capacity_empty_and_fitting_text() -> None:
    needed, ratio, max_pt = estimate_text_capacity("", 14.0, 5.0, 2.0)
    assert (needed, ratio, max_pt) == (0.0, 0.0, 14.0)

    needed_fit, ratio_fit, max_pt_fit = estimate_text_capacity(
        "Short headline", 14.0, 5.0, 2.0, use_font_metrics=True
    )
    assert needed_fit > 0.0
    assert ratio_fit < 1.0
    assert max_pt_fit == 14.0


def test_whitespace_ratio_statuses_and_visual_balance_scoring() -> None:
    auditor = DeterministicGeometricAuditor()

    # Centered single optimal element (~40% occupied -> ~60% whitespace -> OPTIMAL, balance ~0)
    w, h = 8.0, 5.0
    centered_slide = SlideDSL(
        id="s_optimal",
        elements=[
            ElementDSL(
                id="center_box",
                left=(13.333 - w) / 2.0,
                top=(7.5 - h) / 2.0,
                width=w,
                height=h,
            )
        ],
    )
    rep_opt = auditor.audit_slide(centered_slide)
    assert rep_opt.is_valid
    assert rep_opt.whitespace_status == "OPTIMAL"
    assert abs(rep_opt.visual_balance_x_offset) < 0.01
    assert abs(rep_opt.visual_balance_y_offset) < 0.01

    # Crowded slide (>80% occupied -> whitespace < 0.20 -> CROWDED)
    crowded_slide = SlideDSL(
        id="s_crowded",
        elements=[ElementDSL(id="huge_box", left=0.5, top=0.5, width=12.333, height=6.5)],
    )
    rep_crowd = auditor.audit_slide(crowded_slide)
    assert rep_crowd.whitespace_status == "CROWDED"
    assert rep_crowd.whitespace_ratio < 0.20

    # Sparse slide shifted right-bottom (<18% occupied -> SPARSE, positive X and Y balance offsets)
    sparse_slide = SlideDSL(
        id="s_sparse",
        elements=[ElementDSL(id="tiny_box", left=9.5, top=5.0, width=2.0, height=1.5)],
    )
    rep_sparse = auditor.audit_slide(sparse_slide)
    assert rep_sparse.whitespace_status == "SPARSE"
    assert rep_sparse.whitespace_ratio > 0.82
    assert rep_sparse.visual_balance_x_offset > 0.3
    assert rep_sparse.visual_balance_y_offset > 0.3

    # Full deck report serialization
    deck = PresentationDSL(slides=[centered_slide, crowded_slide, sparse_slide])
    deck_report = auditor.audit_presentation(deck)
    assert deck_report.is_valid
    assert deck_report.total_slides == 3
    assert deck_report.valid_slides_count == 3
    serialized = deck_report.to_dict()
    assert set(serialized["slide_reports"].keys()) == {"s_optimal", "s_crowded", "s_sparse"}
