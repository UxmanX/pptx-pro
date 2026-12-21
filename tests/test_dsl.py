"""Tests for pptx_pro.dsl Pydantic v2 models, round-trips, and JSON Schema export."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from pydantic import ValidationError

try:
    import jsonschema
except ImportError:
    jsonschema = None  # type: ignore[assignment]

from pptx_pro.dsl import (
    ChartElement,
    ChartSeries,
    ElementDSL,
    ImageElement,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    PresentationMeta,
    SlideDSL,
    TableElement,
    TemplateTagsElement,
    TextBoxElement,
    ThemeConfig,
    TwoColumnSplitElement,
    export_json_schema,
    parse_element,
)

REPO_ROOT = Path(__file__).resolve().parent.parent


def test_theme_config_defaults_and_color_normalization() -> None:
    theme = ThemeConfig()
    assert theme.primary_color == "#2563EB"
    assert theme.secondary_color == "#0F172A"
    assert theme.accent_color == "#0EA5E9"

    custom = ThemeConfig.from_dict({"primary_color": " #1d4ed8 "})
    assert custom.primary_color == "#1D4ED8"
    assert ThemeConfig.from_dict(None) == theme


def test_presentation_round_trip_from_dict_and_json() -> None:
    sample_path = REPO_ROOT / "examples" / "sample_deck.json"
    raw_dict = json.loads(sample_path.read_text(encoding="utf-8"))

    deck = PresentationDSL.from_dict(raw_dict)
    assert deck.meta.title == "Q4 Engineering & Product Review"
    assert len(deck.slides) == 3

    dumped = deck.to_dict()
    reloaded = PresentationDSL.from_dict(dumped)
    assert reloaded == deck

    json_payload = deck.to_json()
    from_json = PresentationDSL.from_json(json_payload)
    assert from_json == deck


def test_export_json_schema_is_valid_and_validates_sample_deck() -> None:
    schema = export_json_schema()
    assert schema == PresentationDSL.export_json_schema()
    assert isinstance(schema, dict)
    assert schema.get("title") == "PresentationDSL"
    assert "properties" in schema
    assert "meta" in schema["properties"]
    assert "slides" in schema["properties"]
    assert "$defs" in schema

    # Ensure schema serializes cleanly to JSON and validates when jsonschema is installed
    assert json.loads(json.dumps(schema)) == schema
    sample_path = REPO_ROOT / "examples" / "sample_deck.json"
    sample_data = json.loads(sample_path.read_text(encoding="utf-8"))
    if jsonschema is not None:
        jsonschema.Draft202012Validator.check_schema(schema)
        jsonschema.validate(instance=sample_data, schema=schema)


def test_parse_element_discriminates_subtypes_and_aliases() -> None:
    tb = parse_element(
        {
            "id": "tb_alias",
            "type": "text_box",
            "text": "Hello",
            "align": "center",
        }
    )
    assert isinstance(tb, TextBoxElement)
    assert tb.type == "textbox"
    assert tb.align == "CENTER"

    generic = parse_element({"id": "bare_elem"})
    assert isinstance(generic, ElementDSL)
    assert generic.type == "generic"

    img = parse_element({"id": "img_1", "type": "image", "image_path": "logo.png"})
    assert isinstance(img, ImageElement)

    tags = parse_element(
        {"id": "tags_1", "type": "template_tags", "replacements": {"{{DATE}}": "2026"}}
    )
    assert isinstance(tags, TemplateTagsElement)

    # Passing an existing instance returns it untouched
    assert parse_element(tb) is tb

    with pytest.raises(TypeError):
        parse_element("not_a_dict")  # type: ignore[arg-type]


def test_kpi_row_auto_ids_and_card_expansion() -> None:
    row = KPIRowElement.model_validate(
        {
            "id": "kpis",
            "start_left": 1.0,
            "start_top": 2.0,
            "card_width": 2.5,
            "card_height": 1.2,
            "gap": 0.2,
            "cards": [
                {"title": "Uptime", "value": "99.9%"},
                {"title": "Latency", "value": "42ms"},
            ],
        }
    )
    assert row.columns == 2
    assert row.left == 1.0
    assert row.top == 2.0
    assert row.width == pytest.approx(5.2)
    assert row.height == pytest.approx(1.2)

    cards = row.get_expanded_cards()
    assert len(cards) == 2
    assert cards[0].id == "kpis_card_0"
    assert cards[0].left == pytest.approx(1.0)
    assert cards[1].id == "kpis_card_1"
    assert cards[1].left == pytest.approx(3.7)


def test_two_column_split_computes_total_width_and_handles_empty_child() -> None:
    split = TwoColumnSplitElement.model_validate(
        {
            "id": "split_1",
            "left": 0.8,
            "top": 1.5,
            "height": 4.5,
            "left_width": 5.5,
            "right_width": 5.8,
            "split_gap": 0.4,
            "left_element": {
                "id": "left_chart",
                "type": "chart",
                "chart_type": "LINE",
                "categories": ["Q1", "Q2"],
                "series": [{"name": "Latency", "values": [100, 80]}],
            },
            "right_element": {},
        }
    )
    assert split.width == pytest.approx(11.7)
    assert isinstance(split.left_element, ChartElement)
    assert split.left_element.chart_type == "line"
    assert split.right_element is None


def test_invalid_inputs_are_rejected() -> None:
    with pytest.raises(ValidationError):
        ThemeConfig(primary_color="blue")

    with pytest.raises(ValidationError):
        ThemeConfig(accent_color="#12345")

    with pytest.raises(ValidationError):
        PresentationMeta(slide_width=0)

    with pytest.raises(ValidationError):
        PresentationMeta(slide_height=-5.0)

    with pytest.raises(ValidationError):
        ElementDSL(id="")

    with pytest.raises(ValidationError):
        ElementDSL(id="e1", width=0.0)

    with pytest.raises(ValidationError):
        ElementDSL(id="e1", height=-1.0)

    with pytest.raises(ValidationError):
        ChartElement(id="c1", chart_type="radar")  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        ChartElement(id="c1", dpi=30)

    with pytest.raises(ValidationError):
        ChartElement(id="c1", dpi=1200)

    with pytest.raises(ValidationError):
        ChartSeries(name="Bad", values=[1.0], color="not-hex")

    with pytest.raises(ValidationError):
        TableElement(id="t1", headers=["A", "B"], col_widths=[2.0, 0.0])

    with pytest.raises(ValidationError):
        TextBoxElement(id="tb1", font_size=0)

    with pytest.raises(ValidationError):
        TextBoxElement(id="tb1", font_size=250.0)

    with pytest.raises(ValidationError):
        TextBoxElement(id="tb1", align="TOP")  # type: ignore[arg-type]

    with pytest.raises(ValidationError):
        SlideDSL(id="", elements=[])

    with pytest.raises(ValidationError):
        SlideDSL(id="s1", template_slide_idx=-1)

    with pytest.raises(ValidationError):
        KPICardElement(id="k1", accent_color="#ZZZZZZ")
