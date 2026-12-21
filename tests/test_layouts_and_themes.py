"""Tests for pptx_pro.themes presets and pptx_pro.layouts 8 semantic blueprints."""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation

from pptx_pro.compiler import PresentationCompiler
from pptx_pro.dsl import PresentationDSL, PresentationMeta, ThemeConfig
from pptx_pro.geometry import DeterministicGeometricAuditor
from pptx_pro.layouts import (
    BLUEPRINT_CATALOG,
    build_slide_from_blueprint,
    list_blueprints,
)
from pptx_pro.linter import lint_pptx_file
from pptx_pro.themes import (
    THEME_PRESETS,
    contrast_ratio,
    get_theme,
    is_dark_color,
    list_themes,
)

EXPECTED_THEMES = {
    "modern_cobalt",
    "midnight_dark",
    "emerald_exec",
    "warm_editorial",
    "minimal_mono",
}

EXPECTED_BLUEPRINTS = {
    "title_hero",
    "section_divider",
    "kpi_dashboard",
    "chart_with_takeaways",
    "two_column_comparison",
    "data_table_slide",
    "bento_grid",
    "timeline_roadmap",
}


def test_all_five_theme_presets_validate_and_have_accessible_contrast() -> None:
    listed = list_themes()
    assert len(listed) == 5
    listed_names = {t["name"] for t in listed}
    assert listed_names == EXPECTED_THEMES
    assert set(THEME_PRESETS.keys()) == EXPECTED_THEMES

    for entry in listed:
        name = entry["name"]
        cfg = get_theme(name)
        assert isinstance(cfg, ThemeConfig)
        # Round-trip validation via ThemeConfig
        assert ThemeConfig.from_dict(cfg.to_dict()) == cfg
        # Primary text on slide background & card background must satisfy WCAG AA (>= 4.5)
        assert contrast_ratio(cfg.text_primary_color, cfg.background_color) >= 4.5
        assert contrast_ratio(cfg.text_primary_color, cfg.card_bg_color) >= 4.5

        if name == "midnight_dark":
            assert entry["is_dark"] is True
            assert cfg.background_color == "#0B1120"
            assert is_dark_color(cfg.background_color) is True
        else:
            assert entry["is_dark"] is False

    # Case/hyphen normalization and deep-copy isolation
    dark_a = get_theme("Midnight-Dark")
    dark_b = get_theme("midnight_dark")
    assert dark_a == dark_b
    dark_a.primary_color = "#FFFFFF"
    assert get_theme("midnight_dark").primary_color != "#FFFFFF"

    # PresentationMeta auto-resolves theme_preset
    meta = PresentationMeta(title="Dark Mode Deck", theme_preset="midnight_dark")
    assert meta.theme.background_color == "#0B1120"
    assert meta.theme.text_primary_color == "#F8FAFC"

    with pytest.raises(ValueError):
        get_theme("nonexistent_theme")
    with pytest.raises(ValueError):
        get_theme("   ")


def test_list_blueprints_and_all_eight_blueprints_zero_collisions_and_compile(
    tmp_path: Path,
) -> None:
    blueprints = list_blueprints()
    assert len(blueprints) == 8
    assert {bp["name"] for bp in blueprints} == EXPECTED_BLUEPRINTS
    assert set(BLUEPRINT_CATALOG.keys()) == EXPECTED_BLUEPRINTS

    auditor = DeterministicGeometricAuditor()

    # Audit every blueprint across every curated theme preset
    for theme_name in sorted(EXPECTED_THEMES):
        theme_cfg = get_theme(theme_name)
        slides = []
        for idx, bp in enumerate(blueprints):
            bp_name = bp["name"]
            slide_dsl = build_slide_from_blueprint(
                blueprint=bp_name,
                slide_id=f"{theme_name}_{bp_name}_{idx}",
                content=dict(bp["example_content"]),
                theme=theme_cfg,
            )
            slide_report = auditor.audit_slide(slide_dsl)
            assert slide_report.collisions == [], (
                f"Collision in {bp_name} ({theme_name}): {slide_report.collisions}"
            )
            assert slide_report.margin_breaches == [], (
                f"Margin breach in {bp_name} ({theme_name}): {slide_report.margin_breaches}"
            )
            assert slide_report.text_overflows == [], (
                f"Text overflow in {bp_name} ({theme_name}): {slide_report.text_overflows}"
            )
            assert slide_report.is_valid is True
            slides.append(slide_dsl)

        # Compile full 8-slide deck for modern_cobalt and midnight_dark and verify via linter
        if theme_name in ("modern_cobalt", "midnight_dark"):
            deck = PresentationDSL(
                meta=PresentationMeta(
                    title=f"Blueprint Verification ({theme_name})",
                    theme_preset=theme_name,
                ),
                slides=slides,
            )
            out_pptx = tmp_path / f"blueprints_{theme_name}.pptx"
            ok, msg = PresentationCompiler(deck).compile(
                str(out_pptx), run_pre_check=True, auto_fix=False
            )
            assert ok is True, f"Failed compiling {theme_name}: {msg}"
            assert out_pptx.is_file()

            prs = Presentation(str(out_pptx))
            assert len(prs.slides) == 8

            lint_rep = lint_pptx_file(str(out_pptx))
            assert lint_rep.is_valid is True, lint_rep.to_dict()
            assert lint_rep.error_count == 0
            assert lint_rep.score >= 90


def test_blueprint_variants_and_invalid_blueprint_handling() -> None:
    auditor = DeterministicGeometricAuditor()
    theme = get_theme("emerald_exec")

    # 3-card asymmetric bento grid
    bento_3 = build_slide_from_blueprint(
        "bento-grid",
        "bento_3",
        {
            "title": "Three Strategic Pillars",
            "variant": "asymmetric",
            "cards": [
                {"title": "Core Engine", "metric": "10M RPS", "text": "Horizontally sharded core."},
                {"title": "Security", "metric": "Zero Trust", "text": "mTLS everywhere."},
                {"title": "Observability", "metric": "< 1s", "text": "Streaming traces."},
            ],
        },
        theme=theme,
    )
    assert len(bento_3.elements) == 3
    assert auditor.audit_slide(bento_3).is_valid is True

    # chart_with_takeaways with chart on the right
    chart_right = build_slide_from_blueprint(
        "chart_with_takeaways",
        "chart_right",
        {
            "title": "Chart Right Variant",
            "chart_position": "right",
            "chart": {
                "chart_type": "stacked_bar",
                "categories": ["Q1", "Q2", "Q3"],
                "series": [
                    {"name": "Core", "values": [20, 25, 32]},
                    {"name": "Add-on", "values": [8, 12, 16]},
                ],
            },
            "takeaways": ["**Core tier** drives 67% of volume.", "Add-on attach rate doubled."],
        },
        theme=theme,
    )
    assert auditor.audit_slide(chart_right).is_valid is True

    # kpi_dashboard with bottom two-column breakdown
    kpi_split = build_slide_from_blueprint(
        "kpi_dashboard",
        "kpi_split",
        {
            "title": "KPI + Breakdown",
            "kpis": [
                {"title": "Uptime", "value": "99.99%"},
                {"title": "Latency", "value": "45ms"},
                {"title": "NPS", "value": "74"},
            ],
            "left_column": {"title": "Wins", "bullets": ["Zero Sev-1 outages", "Record NPS"]},
            "right_column": {"title": "Focus", "bullets": ["EU sovereign cluster", "SDK v3"]},
        },
        theme=theme,
    )
    assert auditor.audit_slide(kpi_split).is_valid is True

    with pytest.raises(ValueError):
        build_slide_from_blueprint("nonexistent_layout", "s_bad", {})
    with pytest.raises(ValueError):
        build_slide_from_blueprint("", "s_bad", {})
