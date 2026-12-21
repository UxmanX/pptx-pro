"""
dsl.py - Presentation JSON DSL Specification & Pydantic v2 Data Models.

Decouples visual slide design specifications from low-level PPTX assembly,
enabling deterministic geometric validation, automated patching, and structured
JSON Schema generation for AI agents.
"""

from __future__ import annotations

import re
from typing import Annotated, Any, Dict, List, Literal, Optional, Union

from pydantic import BaseModel, Field, TypeAdapter, field_validator, model_validator

HEX_COLOR_PATTERN = re.compile(r"^#[0-9A-Fa-f]{6}$")


def _validate_hex_color(value: Optional[str]) -> Optional[str]:
    if value is None:
        return None
    if not isinstance(value, str) or not HEX_COLOR_PATTERN.match(value.strip()):
        raise ValueError(f"Expected 6-digit hex color like '#2563EB', got {value!r}")
    return value.strip().upper()


def _normalize_element_dict(raw: Any) -> Any:
    if isinstance(raw, dict):
        data = dict(raw)
        if "type" not in data:
            data["type"] = "generic"
        elif isinstance(data["type"], str) and data["type"].lower() == "text_box":
            data["type"] = "textbox"
        return data
    return raw


class ThemeConfig(BaseModel):
    """Design system theme configuration with a neutral executive default palette."""

    primary_color: str = "#2563EB"        # Cobalt blue
    secondary_color: str = "#0F172A"      # Deep slate navy
    accent_color: str = "#0EA5E9"         # Sky accent
    background_color: str = "#FFFFFF"     # Pure white
    card_bg_color: str = "#F8FAFC"        # Light slate surface
    card_border_color: str = "#E2E8F0"    # Subtle slate border
    text_primary_color: str = "#0F172A"   # Dark slate text
    text_secondary_color: str = "#64748B" # Muted slate text
    highlight_red_color: str = "#DC2626"  # Alert crimson
    highlight_green_color: str = "#10B981" # Healthy emerald
    highlight_amber_color: str = "#F59E0B" # Warning amber
    font_title: str = "Segoe UI"
    font_body: str = "Segoe UI"

    @field_validator(
        "primary_color",
        "secondary_color",
        "accent_color",
        "background_color",
        "card_bg_color",
        "card_border_color",
        "text_primary_color",
        "text_secondary_color",
        "highlight_red_color",
        "highlight_green_color",
        "highlight_amber_color",
    )
    @classmethod
    def _check_color(cls, v: str) -> str:
        validated = _validate_hex_color(v)
        assert validated is not None
        return validated

    def to_dict(self) -> Dict[str, Any]:
        return self.model_dump()

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> ThemeConfig:
        if not data:
            return cls()
        return cls.model_validate(data)


class PresentationMeta(BaseModel):
    """Top-level presentation metadata, canvas dimensions, and theme."""

    title: str = "Executive Presentation"
    subtitle: str = ""
    client: str = ""
    author: str = ""
    date: str = ""
    aspect_ratio: str = "16:9"
    slide_width: float = Field(default=13.333, gt=0)
    slide_height: float = Field(default=7.5, gt=0)
    theme_preset: Optional[str] = None
    theme: ThemeConfig = Field(default_factory=ThemeConfig)
    template_path: Optional[str] = None

    @field_validator("theme_preset")
    @classmethod
    def _validate_theme_preset(cls, v: Optional[str]) -> Optional[str]:
        if v is None:
            return None
        from .themes import get_theme, normalize_theme_name

        # Validate preset exists (raises ValueError if invalid) and normalize name
        get_theme(v)
        return normalize_theme_name(v)

    def model_post_init(self, __context: Any) -> None:
        if self.theme_preset and "theme" not in self.model_fields_set:
            from .themes import get_theme

            self.theme = get_theme(self.theme_preset)

    def to_dict(self) -> Dict[str, Any]:
        return self.model_dump()

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> PresentationMeta:
        if not data:
            return cls()
        return cls.model_validate(data)


class ElementDSL(BaseModel):
    """Base model for positioned elements on a slide (coordinates in inches)."""

    id: str = Field(..., min_length=1)
    type: Literal["generic"] = "generic"
    left: float = 0.8
    top: float = 1.2
    width: float = Field(default=5.7, gt=0)
    height: float = Field(default=3.8, gt=0)
    z_index: int = 0
    is_container: bool = False

    def to_dict(self) -> Dict[str, Any]:
        return self.model_dump()


class KPICardElement(ElementDSL):
    """Executive KPI card with top accent bar, value, title, and subtitle."""

    type: Literal["kpi_card"] = "kpi_card"
    title: str = ""
    value: str = ""
    subtitle: str = ""
    accent_color: Optional[str] = None
    bg_color: Optional[str] = None
    border_color: Optional[str] = None

    @field_validator("accent_color", "bg_color", "border_color")
    @classmethod
    def _check_optional_colors(cls, v: Optional[str]) -> Optional[str]:
        return _validate_hex_color(v)


class KPIRowElement(ElementDSL):
    """Automated multi-column KPI metric row with consistent grid spacing."""

    type: Literal["kpi_row"] = "kpi_row"
    cards: List[KPICardElement] = Field(default_factory=list)
    columns: int = Field(default=4, ge=1)
    gap: float = Field(default=0.24, ge=0)
    card_width: float = Field(default=2.75, gt=0)
    card_height: float = Field(default=1.1, gt=0)
    start_left: Optional[float] = None
    start_top: Optional[float] = None

    @model_validator(mode="before")
    @classmethod
    def _populate_missing_card_ids(cls, data: Any) -> Any:
        if isinstance(data, dict) and isinstance(data.get("cards"), list):
            data = dict(data)
            row_id = data.get("id") or "kpi_row"
            fixed_cards = []
            for idx, card in enumerate(data["cards"]):
                if isinstance(card, dict):
                    c = dict(card)
                    if not c.get("id"):
                        c["id"] = f"{row_id}_card_{idx}"
                    c.setdefault("type", "kpi_card")
                    fixed_cards.append(c)
                else:
                    fixed_cards.append(card)
            data["cards"] = fixed_cards
        return data

    def model_post_init(self, __context: Any) -> None:
        if self.start_left is not None:
            self.left = self.start_left
        if self.start_top is not None:
            self.top = self.start_top

        if "columns" not in self.model_fields_set and self.cards:
            self.columns = len(self.cards)

        self.height = self.card_height
        self.width = round(
            self.columns * self.card_width + max(0, self.columns - 1) * self.gap,
            4,
        )

        # Materialize row-computed coordinates onto cards without explicit overrides
        for i, card in enumerate(self.cards):
            default_left = round(self.left + i * (self.card_width + self.gap), 4)
            if "left" not in card.model_fields_set:
                card.left = default_left
            if "top" not in card.model_fields_set:
                card.top = round(self.top, 4)
            if "width" not in card.model_fields_set:
                card.width = round(self.card_width, 4)
            if "height" not in card.model_fields_set:
                card.height = round(self.card_height, 4)
            if "z_index" not in card.model_fields_set:
                card.z_index = self.z_index

    def get_expanded_cards(self) -> List[KPICardElement]:
        """Returns positioned copies of every card in the KPI row."""
        expanded: List[KPICardElement] = []
        for i, card in enumerate(self.cards):
            c_copy = card.model_copy(
                update={
                    "id": card.id or f"{self.id}_card_{i}",
                    "left": round(card.left, 4),
                    "top": round(card.top, 4),
                    "width": round(card.width, 4),
                    "height": round(card.height, 4),
                    "z_index": card.z_index if card.z_index else self.z_index,
                }
            )
            expanded.append(c_copy)
        return expanded


class ChartSeries(BaseModel):
    """Single data series for a Matplotlib chart element."""

    name: str = ""
    values: List[float] = Field(default_factory=list)
    color: Optional[str] = None

    @field_validator("color")
    @classmethod
    def _check_color(cls, v: Optional[str]) -> Optional[str]:
        return _validate_hex_color(v)


class ChartElement(ElementDSL):
    """Editable native PowerPoint OOXML chart or high-DPI Matplotlib chart element."""

    type: Literal["chart"] = "chart"
    chart_type: Literal[
        "bar",
        "column",
        "grouped_bar",
        "stacked_bar",
        "horizontal_bar",
        "line",
        "pie",
        "donut",
    ] = "bar"
    render_mode: Literal["native", "matplotlib"] = "native"
    chart_title: str = ""
    categories: List[str] = Field(default_factory=list)
    series: List[ChartSeries] = Field(default_factory=list)
    xlabel: str = ""
    ylabel: str = ""
    dpi: int = Field(default=300, ge=72, le=600)
    show_legend: bool = True
    show_values: bool = True
    palette: Optional[List[str]] = None

    @field_validator("chart_type", "render_mode", mode="before")
    @classmethod
    def _normalize_chart_literals(cls, v: Any) -> Any:
        if isinstance(v, str):
            return v.strip().lower()
        return v

    @field_validator("palette")
    @classmethod
    def _check_palette(cls, v: Optional[List[str]]) -> Optional[List[str]]:
        if v is None:
            return None
        return [_validate_hex_color(c) or c for c in v]


class TableElement(ElementDSL):
    """Styled executive data table with optional alert cell highlighting."""

    type: Literal["table"] = "table"
    headers: List[str] = Field(default_factory=list)
    rows: List[List[Any]] = Field(default_factory=list)
    col_widths: Optional[List[float]] = None
    header_bg: Optional[str] = None
    header_fg: Optional[str] = None
    alt_row_bg: Optional[str] = None
    base_row_bg: Optional[str] = None
    highlight_red: Optional[str] = None
    chronic_column: Optional[int] = None
    chronic_values: Optional[List[str]] = None

    @field_validator(
        "header_bg", "header_fg", "alt_row_bg", "base_row_bg", "highlight_red"
    )
    @classmethod
    def _check_optional_colors(cls, v: Optional[str]) -> Optional[str]:
        return _validate_hex_color(v)

    @field_validator("col_widths")
    @classmethod
    def _check_col_widths(cls, v: Optional[List[float]]) -> Optional[List[float]]:
        if v is not None and any(w <= 0 for w in v):
            raise ValueError("All table column widths must be strictly positive")
        return v


class TextBoxElement(ElementDSL):
    """Text box or bulleted paragraph block with optional inline rich-text markdown."""

    type: Literal["textbox"] = "textbox"
    text: str = ""
    font_size: float = Field(default=14.0, gt=0, le=200.0)
    font_bold: bool = False
    font_color: Optional[str] = None
    font_name: Optional[str] = None
    align: Literal["LEFT", "CENTER", "RIGHT", "JUSTIFY"] = "LEFT"
    bg_color: Optional[str] = None
    border_color: Optional[str] = None
    accent_bar_color: Optional[str] = None
    rich_text: bool = True
    bullet_points: Optional[List[str]] = None
    paragraphs: Optional[List[Dict[str, Any]]] = None

    @field_validator("align", mode="before")
    @classmethod
    def _normalize_align(cls, v: Any) -> Any:
        if isinstance(v, str):
            return v.strip().upper()
        return v

    @field_validator("font_color", "bg_color", "border_color", "accent_bar_color")
    @classmethod
    def _check_optional_colors(cls, v: Optional[str]) -> Optional[str]:
        return _validate_hex_color(v)


class ImageElement(ElementDSL):
    """Static image element loaded from file path or base64 payload."""

    type: Literal["image"] = "image"
    image_path: Optional[str] = None
    image_base64: Optional[str] = None


class TemplateTagsElement(ElementDSL):
    """Template placeholder tag replacements (e.g., '{{TITLE}}' -> 'Q4 Review')."""

    type: Literal["template_tags"] = "template_tags"
    replacements: Dict[str, Any] = Field(default_factory=dict)


LeafElement = Annotated[
    Union[
        KPICardElement,
        KPIRowElement,
        ChartElement,
        TableElement,
        TextBoxElement,
        ImageElement,
        TemplateTagsElement,
        ElementDSL,
    ],
    Field(discriminator="type"),
]


class TwoColumnSplitElement(ElementDSL):
    """Two-column split layout container (e.g., chart on left, table on right)."""

    type: Literal["two_column_split"] = "two_column_split"
    left_element: Optional[LeafElement] = None
    right_element: Optional[LeafElement] = None
    split_gap: float = Field(default=0.4, ge=0)
    left_width: float = Field(default=5.7, gt=0)
    right_width: float = Field(default=5.7, gt=0)

    @model_validator(mode="before")
    @classmethod
    def _normalize_children(cls, data: Any) -> Any:
        if isinstance(data, dict):
            data = dict(data)
            for key in ("left_element", "right_element"):
                val = data.get(key)
                if val == {}:
                    data[key] = None
                elif isinstance(val, dict):
                    data[key] = _normalize_element_dict(val)
        return data

    def model_post_init(self, __context: Any) -> None:
        self.width = round(self.left_width + self.split_gap + self.right_width, 4)


SlideElement = Annotated[
    Union[
        KPICardElement,
        KPIRowElement,
        ChartElement,
        TableElement,
        TextBoxElement,
        ImageElement,
        TemplateTagsElement,
        TwoColumnSplitElement,
        ElementDSL,
    ],
    Field(discriminator="type"),
]

_ELEMENT_ADAPTER: TypeAdapter[SlideElement] = TypeAdapter(SlideElement)


class SlideDSL(BaseModel):
    """Single slide specification."""

    id: str = Field(..., min_length=1)
    layout: str = "custom"
    title: Optional[str] = None
    category: Optional[str] = None
    subtitle: Optional[str] = None
    notes: Optional[str] = None
    footer: Optional[str] = None
    show_slide_number: bool = True
    background_color: Optional[str] = None
    template_slide_idx: Optional[int] = Field(default=None, ge=0)
    elements: List[SlideElement] = Field(default_factory=list)

    @field_validator("background_color")
    @classmethod
    def _check_bg_color(cls, v: Optional[str]) -> Optional[str]:
        return _validate_hex_color(v)

    @model_validator(mode="before")
    @classmethod
    def _normalize_elements(cls, data: Any) -> Any:
        if isinstance(data, dict) and isinstance(data.get("elements"), list):
            data = dict(data)
            data["elements"] = [_normalize_element_dict(e) for e in data["elements"]]
        return data

    def to_dict(self) -> Dict[str, Any]:
        return self.model_dump()

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> SlideDSL:
        return cls.model_validate(data)


class PresentationDSL(BaseModel):
    """Full presentation specification."""

    meta: PresentationMeta = Field(default_factory=PresentationMeta)
    slides: List[SlideDSL] = Field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return self.model_dump()

    def to_json(self, indent: int = 2) -> str:
        return self.model_dump_json(indent=indent)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> PresentationDSL:
        return cls.model_validate(data)

    @classmethod
    def from_json(cls, json_str: str) -> PresentationDSL:
        return cls.model_validate_json(json_str)

    @classmethod
    def export_json_schema(cls) -> Dict[str, Any]:
        """Export the JSON Schema (Draft 2020-12) for PresentationDSL."""
        return cls.model_json_schema()


def export_json_schema() -> Dict[str, Any]:
    """Return the complete Pydantic v2 JSON Schema for PresentationDSL."""
    return PresentationDSL.model_json_schema()


def parse_element(e_data: Union[Dict[str, Any], ElementDSL]) -> SlideElement:
    """Validate and instantiate the appropriate ElementDSL subtype from a dict or instance."""
    if isinstance(e_data, ElementDSL):
        return e_data  # type: ignore[return-value]
    if not isinstance(e_data, dict):
        raise TypeError(f"Expected dict or ElementDSL, got {type(e_data).__name__}")
    return _ELEMENT_ADAPTER.validate_python(_normalize_element_dict(e_data))
