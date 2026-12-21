"""
geometry.py - Stage A: Deterministic Geometric Pre-Check Engine.

Detects Axis-Aligned Bounding Box (AABB) collisions, IoU overlap, canvas margin
breaches, Pillow ImageFont-measured text overflow (with heuristic fallback),
whitespace ratio deviations, and visual center-of-mass balance.
"""

from __future__ import annotations

import math
import os
import sys
from dataclasses import asdict, dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .dsl import (
    ElementDSL,
    KPIRowElement,
    PresentationDSL,
    SlideDSL,
    TemplateTagsElement,
    TextBoxElement,
    TwoColumnSplitElement,
    parse_element,
)

try:
    from PIL import ImageFont

    HAS_PIL_FONT = True
except ImportError:
    ImageFont = None  # type: ignore[assignment]
    HAS_PIL_FONT = False


# Mapping of common presentation font families to candidate TTF/OTF filenames.
_FONT_CANDIDATES: Dict[str, Tuple[List[str], List[str]]] = {
    "segoe ui": (
        ["segoeui.ttf", "SegoeUI.ttf"],
        ["segoeuib.ttf", "SegoeUI-Bold.ttf"],
    ),
    "calibri": (
        ["calibri.ttf", "Carlito-Regular.ttf"],
        ["calibrib.ttf", "Carlito-Bold.ttf"],
    ),
    "arial": (
        ["arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf"],
        ["arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf"],
    ),
    "helvetica": (
        ["Helvetica.ttc", "LiberationSans-Regular.ttf", "arial.ttf"],
        ["Helvetica.ttc", "LiberationSans-Bold.ttf", "arialbd.ttf"],
    ),
    "inter": (
        ["Inter-Regular.ttf", "Inter.ttf", "segoeui.ttf", "DejaVuSans.ttf"],
        ["Inter-Bold.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf"],
    ),
    "dejavu sans": (
        ["DejaVuSans.ttf"],
        ["DejaVuSans-Bold.ttf"],
    ),
    "liberation sans": (
        ["LiberationSans-Regular.ttf"],
        ["LiberationSans-Bold.ttf"],
    ),
    "roboto": (
        ["Roboto-Regular.ttf", "DejaVuSans.ttf"],
        ["Roboto-Bold.ttf", "DejaVuSans-Bold.ttf"],
    ),
    "times new roman": (
        ["times.ttf", "Times New Roman.ttf", "LiberationSerif-Regular.ttf"],
        ["timesbd.ttf", "Times New Roman Bold.ttf", "LiberationSerif-Bold.ttf"],
    ),
    "georgia": (
        ["georgia.ttf", "Georgia.ttf"],
        ["georgiab.ttf", "Georgia Bold.ttf"],
    ),
}

_FALLBACK_REGULAR_FONTS = [
    "segoeui.ttf",
    "arial.ttf",
    "calibri.ttf",
    "LiberationSans-Regular.ttf",
    "DejaVuSans.ttf",
    "Helvetica.ttc",
    "FreeSans.ttf",
]

_FALLBACK_BOLD_FONTS = [
    "segoeuib.ttf",
    "arialbd.ttf",
    "calibrib.ttf",
    "LiberationSans-Bold.ttf",
    "DejaVuSans-Bold.ttf",
    "Helvetica.ttc",
    "FreeSansBold.ttf",
]


def _platform_font_dirs() -> List[Path]:
    """Return existing platform font directories plus Matplotlib's bundled TTF dir."""
    candidates: List[Path] = []
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        candidates.append(Path(windir) / "Fonts")
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            candidates.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
    elif sys.platform == "darwin":
        candidates.extend(
            [
                Path("/System/Library/Fonts"),
                Path("/System/Library/Fonts/Supplemental"),
                Path("/Library/Fonts"),
                Path.home() / "Library" / "Fonts",
            ]
        )
    else:
        candidates.extend(
            [
                Path("/usr/share/fonts"),
                Path("/usr/local/share/fonts"),
                Path.home() / ".local" / "share" / "fonts",
                Path.home() / ".fonts",
            ]
        )

    # Matplotlib bundles DejaVuSans.ttf cross-platform — great reliable fallback.
    try:
        import matplotlib

        mpl_ttf = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
        candidates.append(mpl_ttf)
    except Exception:
        pass

    return [p for p in candidates if p.is_dir()]


@lru_cache(maxsize=64)
def find_font_path(font_name: Optional[str] = None, bold: bool = False) -> Optional[str]:
    """Locate a cross-platform TrueType/OpenType font file for glyph measurement."""
    if font_name:
        explicit = Path(font_name)
        if explicit.is_file():
            return str(explicit)

    names_to_try: List[str] = []
    if font_name:
        key = font_name.strip().lower()
        if key in _FONT_CANDIDATES:
            reg, bld = _FONT_CANDIDATES[key]
            names_to_try.extend(bld if bold else reg)
        else:
            cleaned = key.replace(" ", "")
            names_to_try.extend([f"{font_name}.ttf", f"{cleaned}.ttf"])

    names_to_try.extend(_FALLBACK_BOLD_FONTS if bold else _FALLBACK_REGULAR_FONTS)

    font_dirs = _platform_font_dirs()
    lower_targets = [n.lower() for n in names_to_try]

    # Build a flat lowercase-name -> path lookup across search directories.
    available: Dict[str, str] = {}
    for directory in font_dirs:
        try:
            for root, _dirs, files in os.walk(directory):
                for fname in files:
                    low = fname.lower()
                    if low.endswith((".ttf", ".otf", ".ttc")) and low not in available:
                        available[low] = os.path.join(root, fname)
        except OSError:
            continue

    for target in lower_targets:
        if target in available:
            return available[target]

    return None


@lru_cache(maxsize=128)
def _load_truetype_font(
    font_name: Optional[str],
    pixel_size: int,
    bold: bool = False,
) -> Optional[Any]:
    """Load a Pillow FreeTypeFont at the requested pixel size, or return None."""
    if not HAS_PIL_FONT or ImageFont is None:
        return None
    font_path = find_font_path(font_name, bold=bold)
    if not font_path:
        return None
    try:
        return ImageFont.truetype(font_path, size=max(1, pixel_size))
    except Exception:
        return None


def _measure_text_width_pts(text: str, font: Any, scale: float) -> float:
    """Measure exact advance width of a string in typographic points."""
    if not text:
        return 0.0
    if hasattr(font, "getlength"):
        return float(font.getlength(text)) / scale
    bbox = font.getbbox(text)
    return float(bbox[2] - bbox[0]) / scale


@dataclass(frozen=True)
class BoundingBox:
    """Axis-Aligned Bounding Box (AABB) in inches."""

    left: float
    top: float
    width: float
    height: float

    @property
    def right(self) -> float:
        return self.left + self.width

    @property
    def bottom(self) -> float:
        return self.top + self.height

    @property
    def area(self) -> float:
        return max(0.0, self.width) * max(0.0, self.height)

    @property
    def center_x(self) -> float:
        return self.left + self.width / 2.0

    @property
    def center_y(self) -> float:
        return self.top + self.height / 2.0

    def intersects(self, other: BoundingBox, tolerance: float = 0.01) -> bool:
        """Returns True if this box overlaps other box beyond tolerance."""
        if (
            self.right <= other.left + tolerance
            or self.left >= other.right - tolerance
            or self.bottom <= other.top + tolerance
            or self.top >= other.bottom - tolerance
        ):
            return False
        return True

    def intersection_box(self, other: BoundingBox) -> Optional[BoundingBox]:
        """Returns the intersecting sub-box or None if disjoint."""
        i_left = max(self.left, other.left)
        i_top = max(self.top, other.top)
        i_right = min(self.right, other.right)
        i_bottom = min(self.bottom, other.bottom)

        if i_right > i_left and i_bottom > i_top:
            return BoundingBox(i_left, i_top, i_right - i_left, i_bottom - i_top)
        return None

    def intersection_area(self, other: BoundingBox) -> float:
        box = self.intersection_box(other)
        return box.area if box else 0.0

    def iou(self, other: BoundingBox) -> float:
        """Computes Intersection over Union (IoU)."""
        i_area = self.intersection_area(other)
        if i_area <= 0.0:
            return 0.0
        u_area = self.area + other.area - i_area
        return i_area / u_area if u_area > 0.0 else 0.0

    def contains(self, other: BoundingBox, tolerance: float = 0.01) -> bool:
        """Returns True if self completely encloses other."""
        return (
            self.left <= other.left + tolerance
            and self.top <= other.top + tolerance
            and self.right >= other.right - tolerance
            and self.bottom >= other.bottom - tolerance
        )

    def to_dict(self) -> Dict[str, float]:
        return asdict(self)


@dataclass
class CollisionViolation:
    element_a_id: str
    element_b_id: str
    overlap_area: float
    iou: float
    suggested_fix: Optional[Dict[str, Any]] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class MarginBreachViolation:
    element_id: str
    breach_type: str  # "LEFT", "TOP", "RIGHT", "BOTTOM"
    coordinate_value: float
    allowed_boundary: float
    suggested_fix: Optional[Dict[str, Any]] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class TextOverflowViolation:
    element_id: str
    text_length: int
    current_font_size: float
    available_height_in: float
    estimated_needed_height_in: float
    overflow_ratio: float
    suggested_max_font_size: float
    used_font_metrics: bool = False

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class SlideGeometryReport:
    slide_id: str
    is_valid: bool
    collisions: List[CollisionViolation] = field(default_factory=list)
    margin_breaches: List[MarginBreachViolation] = field(default_factory=list)
    text_overflows: List[TextOverflowViolation] = field(default_factory=list)
    whitespace_ratio: float = 0.0
    whitespace_status: str = "OPTIMAL"  # "OPTIMAL", "CROWDED", "SPARSE"
    visual_balance_x_offset: float = 0.0
    visual_balance_y_offset: float = 0.0
    suggested_patches: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "slide_id": self.slide_id,
            "is_valid": self.is_valid,
            "collisions": [c.to_dict() for c in self.collisions],
            "margin_breaches": [m.to_dict() for m in self.margin_breaches],
            "text_overflows": [t.to_dict() for t in self.text_overflows],
            "whitespace_ratio": self.whitespace_ratio,
            "whitespace_status": self.whitespace_status,
            "visual_balance_x_offset": self.visual_balance_x_offset,
            "visual_balance_y_offset": self.visual_balance_y_offset,
            "suggested_patches": list(self.suggested_patches),
        }


@dataclass
class DeckGeometryReport:
    is_valid: bool
    total_slides: int
    valid_slides_count: int
    slide_reports: Dict[str, SlideGeometryReport] = field(default_factory=dict)
    all_suggested_patches: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "is_valid": self.is_valid,
            "total_slides": self.total_slides,
            "valid_slides_count": self.valid_slides_count,
            "slide_reports": {k: v.to_dict() for k, v in self.slide_reports.items()},
            "all_suggested_patches": list(self.all_suggested_patches),
        }


def _calculate_text_lines_heuristic(
    text: str,
    font_size_pt: float,
    box_width_in: float,
    avg_char_w_ratio: float = 0.52,
) -> int:
    """Heuristic fallback for wrapped line counting when no TTF font is available."""
    usable_width_in = max(0.1, box_width_in - min(0.16, box_width_in * 0.1))
    box_width_pts = usable_width_in * 72.0
    avg_char_w = max(1.0, font_size_pt * avg_char_w_ratio)
    chars_per_line = max(1, int(box_width_pts / avg_char_w))

    paragraphs = text.split("\n")
    total_lines = 0
    for p in paragraphs:
        p_stripped = p.strip()
        if not p_stripped:
            total_lines += 1
            continue
        words = p_stripped.split()
        cur_line_len = 0
        p_lines = 1
        for w in words:
            w_len = len(w) if cur_line_len == 0 else len(w) + 1
            if cur_line_len + w_len > chars_per_line:
                if cur_line_len > 0:
                    p_lines += 1
                extra_wraps = max(0, math.ceil(len(w) / chars_per_line) - 1)
                p_lines += extra_wraps
                cur_line_len = len(w) % chars_per_line or min(len(w), chars_per_line)
            else:
                cur_line_len += w_len
        total_lines += p_lines
    return max(1, total_lines)


def _calculate_text_lines_pillow(
    text: str,
    font_size_pt: float,
    box_width_in: float,
    font_name: Optional[str] = None,
    bold: bool = False,
) -> Optional[int]:
    """Measure exact wrapped line count using Pillow ImageFont glyph widths."""
    scale = 2.0  # 2x supersampling for fractional point precision
    pixel_size = max(2, int(round(font_size_pt * scale)))
    font = _load_truetype_font(font_name, pixel_size=pixel_size, bold=bold)
    if font is None:
        return None

    usable_width_in = max(0.1, box_width_in - min(0.16, box_width_in * 0.1))
    max_width_pts = max(1.0, usable_width_in * 72.0)
    space_w = _measure_text_width_pts(" ", font, scale)

    total_lines = 0
    for paragraph in text.split("\n"):
        stripped = paragraph.strip()
        if not stripped:
            total_lines += 1
            continue

        words = stripped.split()
        cur_width = 0.0
        p_lines = 1

        for word in words:
            word_w = _measure_text_width_pts(word, font, scale)
            if cur_width == 0.0:
                if word_w <= max_width_pts:
                    cur_width = word_w
                else:
                    wraps = max(1, math.ceil(word_w / max_width_pts))
                    p_lines += wraps - 1
                    cur_width = word_w - (wraps - 1) * max_width_pts
            elif cur_width + space_w + word_w <= max_width_pts:
                cur_width += space_w + word_w
            else:
                p_lines += 1
                if word_w <= max_width_pts:
                    cur_width = word_w
                else:
                    wraps = max(1, math.ceil(word_w / max_width_pts))
                    p_lines += wraps - 1
                    cur_width = word_w - (wraps - 1) * max_width_pts

        total_lines += p_lines

    return max(1, total_lines)


def _calculate_text_lines(
    text: str,
    font_size_pt: float,
    box_width_in: float,
    avg_char_w_ratio: float = 0.52,
    font_name: Optional[str] = None,
    bold: bool = False,
    use_font_metrics: bool = True,
) -> Tuple[int, bool]:
    """Calculate wrapped line count, returning (line_count, used_pillow_metrics)."""
    if use_font_metrics:
        pillow_lines = _calculate_text_lines_pillow(
            text=text,
            font_size_pt=font_size_pt,
            box_width_in=box_width_in,
            font_name=font_name,
            bold=bold,
        )
        if pillow_lines is not None:
            return pillow_lines, True

    return (
        _calculate_text_lines_heuristic(
            text=text,
            font_size_pt=font_size_pt,
            box_width_in=box_width_in,
            avg_char_w_ratio=avg_char_w_ratio,
        ),
        False,
    )


def _needed_height(
    text: str,
    font_size_pt: float,
    box_width_in: float,
    line_height_factor: float = 1.25,
    avg_char_w_ratio: float = 0.52,
    font_name: Optional[str] = None,
    bold: bool = False,
    use_font_metrics: bool = True,
) -> Tuple[float, bool]:
    lines, used_metrics = _calculate_text_lines(
        text=text,
        font_size_pt=font_size_pt,
        box_width_in=box_width_in,
        avg_char_w_ratio=avg_char_w_ratio,
        font_name=font_name,
        bold=bold,
        use_font_metrics=use_font_metrics,
    )
    return (lines * font_size_pt * line_height_factor) / 72.0, used_metrics


def estimate_text_capacity(
    text: str,
    font_size_pt: float,
    box_width_in: float,
    box_height_in: float,
    line_height_factor: float = 1.25,
    avg_char_w_ratio: float = 0.52,
    font_name: Optional[str] = None,
    bold: bool = False,
    use_font_metrics: bool = True,
) -> Tuple[float, float, float]:
    """
    Estimate text height requirements using Pillow TrueType glyph metrics
    (falling back gracefully to the average-character-width heuristic).

    Returns (needed_height_in, overflow_ratio, suggested_max_font_size).
    """
    if not text.strip() or box_width_in <= 0 or box_height_in <= 0:
        return 0.0, 0.0, font_size_pt

    needed_height_in, _ = _needed_height(
        text=text,
        font_size_pt=font_size_pt,
        box_width_in=box_width_in,
        line_height_factor=line_height_factor,
        avg_char_w_ratio=avg_char_w_ratio,
        font_name=font_name,
        bold=bold,
        use_font_metrics=use_font_metrics,
    )
    overflow_ratio = needed_height_in / box_height_in

    if overflow_ratio > 1.0:
        low = 7.0
        high = font_size_pt
        best_font = 7.0
        for _ in range(14):
            mid = (low + high) / 2.0
            h, _ = _needed_height(
                text=text,
                font_size_pt=mid,
                box_width_in=box_width_in,
                line_height_factor=line_height_factor,
                avg_char_w_ratio=avg_char_w_ratio,
                font_name=font_name,
                bold=bold,
                use_font_metrics=use_font_metrics,
            )
            if h <= box_height_in:
                best_font = mid
                low = mid
            else:
                high = mid
        suggested_font = math.floor(best_font * 2) / 2.0
        suggested_font = max(7.0, min(font_size_pt, suggested_font))
    else:
        suggested_font = font_size_pt

    return round(needed_height_in, 4), round(overflow_ratio, 3), round(suggested_font, 1)


def expand_slide_elements(
    elements: List[Any],
) -> List[Tuple[str, BoundingBox, ElementDSL]]:
    """
    Expand compound elements (KPIRowElement, TwoColumnSplitElement) into concrete
    (element_id, BoundingBox, ElementDSL) tuples for collision and layout checks.
    Non-visual TemplateTagsElement items are excluded.
    """
    expanded: List[Tuple[str, BoundingBox, ElementDSL]] = []

    for elem in elements:
        if isinstance(elem, TemplateTagsElement):
            continue
        if isinstance(elem, KPIRowElement):
            for card in elem.get_expanded_cards():
                box = BoundingBox(card.left, card.top, card.width, card.height)
                expanded.append((card.id, box, card))
        elif isinstance(elem, TwoColumnSplitElement):
            if elem.left_element is not None:
                left_child = parse_element(elem.left_element).model_copy(
                    update={
                        "left": elem.left,
                        "top": elem.top,
                        "width": elem.left_width,
                        "height": elem.height,
                    }
                )
                l_id = left_child.id or f"{elem.id}_left"
                l_box = BoundingBox(
                    left_child.left, left_child.top, left_child.width, left_child.height
                )
                expanded.append((l_id, l_box, left_child))

            if elem.right_element is not None:
                right_child = parse_element(elem.right_element).model_copy(
                    update={
                        "left": elem.left + elem.left_width + elem.split_gap,
                        "top": elem.top,
                        "width": elem.right_width,
                        "height": elem.height,
                    }
                )
                r_id = right_child.id or f"{elem.id}_right"
                r_box = BoundingBox(
                    right_child.left,
                    right_child.top,
                    right_child.width,
                    right_child.height,
                )
                expanded.append((r_id, r_box, right_child))
        else:
            box = BoundingBox(elem.left, elem.top, elem.width, elem.height)
            expanded.append((elem.id, box, elem))

    return expanded


def _extract_textbox_content(elem: TextBoxElement) -> str:
    """Combine text, bullet points, and structured paragraphs into measurable text."""
    parts: List[str] = []
    if elem.text:
        parts.append(elem.text)
    if elem.bullet_points:
        parts.append("\n".join(f"\u2022  {bp}" for bp in elem.bullet_points))
    if elem.paragraphs:
        para_lines = [str(p.get("text", "")) for p in elem.paragraphs if p.get("text")]
        if para_lines:
            parts.append("\n".join(para_lines))
    return "\n".join(parts).strip()


class DeterministicGeometricAuditor:
    """
    Pure-Python Stage A geometric pre-check engine.

    Detects element collisions (AABB + IoU), canvas margin breaches, text capacity
    overflow via Pillow glyph metrics, whitespace ratio deviations, and visual
    center-of-mass balance.
    """

    def __init__(
        self,
        margin_left: float = 0.5,
        margin_right: float = 0.5,
        margin_top: float = 0.5,
        margin_bottom: float = 0.5,
        collision_tolerance: float = 0.01,
        use_font_metrics: bool = True,
    ):
        self.margin_left = margin_left
        self.margin_right = margin_right
        self.margin_top = margin_top
        self.margin_bottom = margin_bottom
        self.collision_tolerance = collision_tolerance
        self.use_font_metrics = use_font_metrics

    def audit_slide(
        self,
        slide: SlideDSL,
        canvas_width: float = 13.333,
        canvas_height: float = 7.5,
        default_font_name: Optional[str] = None,
    ) -> SlideGeometryReport:
        expanded_items = expand_slide_elements(slide.elements)
        collisions: List[CollisionViolation] = []
        margin_breaches: List[MarginBreachViolation] = []
        text_overflows: List[TextOverflowViolation] = []
        suggested_patches: List[Dict[str, Any]] = []

        max_allowed_right = canvas_width - self.margin_right
        max_allowed_bottom = canvas_height - self.margin_bottom
        usable_w = max(0.5, max_allowed_right - self.margin_left)
        usable_h = max(0.5, max_allowed_bottom - self.margin_top)

        # 1. Canvas boundary & margin checks
        for item_id, box, _elem in expanded_items:
            if box.left < self.margin_left - 1e-6:
                fix = {
                    "op": "shift",
                    "slide_id": slide.id,
                    "element_id": item_id,
                    "dx": round(self.margin_left - box.left, 3),
                    "dy": 0.0,
                }
                margin_breaches.append(
                    MarginBreachViolation(
                        item_id, "LEFT", round(box.left, 4), self.margin_left, fix
                    )
                )
                suggested_patches.append(fix)

            if box.top < self.margin_top - 1e-6:
                fix = {
                    "op": "shift",
                    "slide_id": slide.id,
                    "element_id": item_id,
                    "dx": 0.0,
                    "dy": round(self.margin_top - box.top, 3),
                }
                margin_breaches.append(
                    MarginBreachViolation(
                        item_id, "TOP", round(box.top, 4), self.margin_top, fix
                    )
                )
                suggested_patches.append(fix)

            if box.right > max_allowed_right + 1e-6:
                overflow_w = round(box.right - max_allowed_right, 3)
                new_w = round(box.width - overflow_w, 3)
                if new_w >= 0.5:
                    fix = {
                        "op": "resize",
                        "slide_id": slide.id,
                        "element_id": item_id,
                        "width": new_w,
                    }
                else:
                    clamped_w = min(box.width, usable_w)
                    fix = {
                        "op": "reposition",
                        "slide_id": slide.id,
                        "element_id": item_id,
                        "left": round(max(self.margin_left, max_allowed_right - clamped_w), 3),
                    }
                margin_breaches.append(
                    MarginBreachViolation(
                        item_id, "RIGHT", round(box.right, 4), max_allowed_right, fix
                    )
                )
                suggested_patches.append(fix)

            if box.bottom > max_allowed_bottom + 1e-6:
                overflow_h = round(box.bottom - max_allowed_bottom, 3)
                new_h = round(box.height - overflow_h, 3)
                if new_h >= 0.5:
                    fix = {
                        "op": "resize",
                        "slide_id": slide.id,
                        "element_id": item_id,
                        "height": new_h,
                    }
                else:
                    clamped_h = min(box.height, usable_h)
                    fix = {
                        "op": "reposition",
                        "slide_id": slide.id,
                        "element_id": item_id,
                        "top": round(max(self.margin_top, max_allowed_bottom - clamped_h), 3),
                    }
                margin_breaches.append(
                    MarginBreachViolation(
                        item_id, "BOTTOM", round(box.bottom, 4), max_allowed_bottom, fix
                    )
                )
                suggested_patches.append(fix)

        # 2. AABB collision detection
        num_items = len(expanded_items)
        for i in range(num_items):
            id_a, box_a, elem_a = expanded_items[i]
            if elem_a.is_container:
                continue

            for j in range(i + 1, num_items):
                id_b, box_b, elem_b = expanded_items[j]
                if elem_b.is_container:
                    continue

                if box_a.intersects(box_b, tolerance=self.collision_tolerance):
                    overlap_area = box_a.intersection_area(box_b)
                    iou = box_a.iou(box_b)

                    dx_overlap = min(box_a.right, box_b.right) - max(box_a.left, box_b.left)
                    dy_overlap = min(box_a.bottom, box_b.bottom) - max(box_a.top, box_b.top)

                    if dy_overlap <= dx_overlap:
                        if box_b.center_y >= box_a.center_y:
                            dy_fix = round(box_a.bottom + 0.1 - box_b.top, 3)
                        else:
                            dy_fix = round(box_a.top - 0.1 - box_b.bottom, 3)
                        fix = {
                            "op": "shift",
                            "slide_id": slide.id,
                            "element_id": id_b,
                            "dx": 0.0,
                            "dy": dy_fix,
                        }
                    else:
                        if box_b.center_x >= box_a.center_x:
                            dx_fix = round(box_a.right + 0.1 - box_b.left, 3)
                        else:
                            dx_fix = round(box_a.left - 0.1 - box_b.right, 3)
                        fix = {
                            "op": "shift",
                            "slide_id": slide.id,
                            "element_id": id_b,
                            "dx": dx_fix,
                            "dy": 0.0,
                        }

                    collisions.append(
                        CollisionViolation(
                            element_a_id=id_a,
                            element_b_id=id_b,
                            overlap_area=round(overlap_area, 4),
                            iou=round(iou, 4),
                            suggested_fix=fix,
                        )
                    )
                    suggested_patches.append(fix)

        # 3. Text capacity & overflow detection (Pillow glyph metrics + heuristic fallback)
        for item_id, box, elem in expanded_items:
            if isinstance(elem, TextBoxElement):
                full_text = _extract_textbox_content(elem)
                if not full_text:
                    continue
                font_name = elem.font_name or default_font_name
                _, used_metrics = _needed_height(
                    text=full_text,
                    font_size_pt=elem.font_size,
                    box_width_in=box.width,
                    font_name=font_name,
                    bold=elem.font_bold,
                    use_font_metrics=self.use_font_metrics,
                )
                needed_h, ratio, max_font = estimate_text_capacity(
                    text=full_text,
                    font_size_pt=elem.font_size,
                    box_width_in=box.width,
                    box_height_in=box.height,
                    font_name=font_name,
                    bold=elem.font_bold,
                    use_font_metrics=self.use_font_metrics,
                )
                if ratio > 1.05:
                    text_overflows.append(
                        TextOverflowViolation(
                            element_id=item_id,
                            text_length=len(full_text),
                            current_font_size=elem.font_size,
                            available_height_in=box.height,
                            estimated_needed_height_in=needed_h,
                            overflow_ratio=ratio,
                            suggested_max_font_size=max_font,
                            used_font_metrics=used_metrics,
                        )
                    )
                    suggested_patches.append(
                        {
                            "op": "adjust_font",
                            "slide_id": slide.id,
                            "element_id": item_id,
                            "font_size": max_font,
                        }
                    )

        # 4. Whitespace ratio
        non_container_items = [(i, b, e) for i, b, e in expanded_items if not e.is_container]
        total_canvas_area = canvas_width * canvas_height
        total_occupied_area = sum(b.area for _, b, _ in non_container_items)
        whitespace_ratio = max(0.0, min(1.0, 1.0 - (total_occupied_area / total_canvas_area)))

        whitespace_status = "OPTIMAL"
        if whitespace_ratio < 0.20:
            whitespace_status = "CROWDED"
        elif whitespace_ratio > 0.82 and slide.layout not in ("title", "closing"):
            whitespace_status = "SPARSE"

        # 5. Visual center of mass (balance metric)
        center_x_slide = canvas_width / 2.0
        center_y_slide = canvas_height / 2.0
        if total_occupied_area > 0:
            com_x = (
                sum(b.center_x * b.area for _, b, _ in non_container_items)
                / total_occupied_area
            )
            com_y = (
                sum(b.center_y * b.area for _, b, _ in non_container_items)
                / total_occupied_area
            )
            balance_x_offset = round((com_x - center_x_slide) / center_x_slide, 3)
            balance_y_offset = round((com_y - center_y_slide) / center_y_slide, 3)
        else:
            balance_x_offset = 0.0
            balance_y_offset = 0.0

        is_valid = (
            len(collisions) == 0
            and len(margin_breaches) == 0
            and len(text_overflows) == 0
        )

        return SlideGeometryReport(
            slide_id=slide.id,
            is_valid=is_valid,
            collisions=collisions,
            margin_breaches=margin_breaches,
            text_overflows=text_overflows,
            whitespace_ratio=round(whitespace_ratio, 3),
            whitespace_status=whitespace_status,
            visual_balance_x_offset=balance_x_offset,
            visual_balance_y_offset=balance_y_offset,
            suggested_patches=suggested_patches,
        )

    def audit_presentation(
        self,
        presentation: PresentationDSL,
    ) -> DeckGeometryReport:
        slide_reports: Dict[str, SlideGeometryReport] = {}
        all_patches: List[Dict[str, Any]] = []
        valid_count = 0
        w = presentation.meta.slide_width
        h = presentation.meta.slide_height
        default_font = presentation.meta.theme.font_body

        for slide in presentation.slides:
            rep = self.audit_slide(
                slide,
                canvas_width=w,
                canvas_height=h,
                default_font_name=default_font,
            )
            slide_reports[slide.id] = rep
            if rep.is_valid:
                valid_count += 1
            all_patches.extend(rep.suggested_patches)

        total_slides = len(presentation.slides)
        is_deck_valid = valid_count == total_slides

        return DeckGeometryReport(
            is_valid=is_deck_valid,
            total_slides=total_slides,
            valid_slides_count=valid_count,
            slide_reports=slide_reports,
            all_suggested_patches=all_patches,
        )
