"""
patcher.py - Surgical Parametric Patcher & Closed-Loop Layout Solver.

Applies atomic geometric, typographic, and styling patches to PresentationDSL
specifications and runs closed-loop Stage A auto-resolution until all layout
violations are eliminated.
"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from .dsl import (
    ChartElement,
    ElementDSL,
    KPICardElement,
    KPIRowElement,
    PresentationDSL,
    TableElement,
    TextBoxElement,
    TwoColumnSplitElement,
)
from .geometry import DeterministicGeometricAuditor


@dataclass
class ParametricPatch:
    """Parametric patch operation targeting a single element on a slide."""

    op: str  # "shift", "reposition", "resize", "adjust_font", "replace_text", "set_color"
    slide_id: str
    element_id: str
    dx: float = 0.0
    dy: float = 0.0
    left: Optional[float] = None
    top: Optional[float] = None
    width: Optional[float] = None
    height: Optional[float] = None
    font_size: Optional[float] = None
    color: Optional[str] = None
    text: Optional[str] = None
    extra_params: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> ParametricPatch:
        known = {
            "op",
            "slide_id",
            "element_id",
            "dx",
            "dy",
            "left",
            "top",
            "width",
            "height",
            "font_size",
            "color",
            "text",
            "extra_params",
        }
        extra = dict(data.get("extra_params") or {})
        for k, v in data.items():
            if k not in known:
                extra[k] = v

        return cls(
            op=str(data.get("op", "shift")),
            slide_id=str(data.get("slide_id", "")),
            element_id=str(data.get("element_id", "")),
            dx=float(data.get("dx", 0.0) or 0.0),
            dy=float(data.get("dy", 0.0) or 0.0),
            left=float(data["left"]) if data.get("left") is not None else None,
            top=float(data["top"]) if data.get("top") is not None else None,
            width=float(data["width"]) if data.get("width") is not None else None,
            height=float(data["height"]) if data.get("height") is not None else None,
            font_size=float(data["font_size"]) if data.get("font_size") is not None else None,
            color=str(data["color"]) if data.get("color") is not None else None,
            text=str(data["text"]) if data.get("text") is not None else None,
            extra_params=extra,
        )


def _apply_patch_to_element(elem: ElementDSL, patch: ParametricPatch) -> bool:
    """Mutate a single element in place according to a ParametricPatch."""
    op = patch.op

    if op == "shift":
        elem.left = round(elem.left + patch.dx, 3)
        elem.top = round(elem.top + patch.dy, 3)
        if isinstance(elem, KPIRowElement):
            for card in elem.cards:
                card.left = round(card.left + patch.dx, 3)
                card.top = round(card.top + patch.dy, 3)
        return True

    if op == "reposition":
        dx = (patch.left - elem.left) if patch.left is not None else 0.0
        dy = (patch.top - elem.top) if patch.top is not None else 0.0
        if patch.left is not None:
            elem.left = round(patch.left, 3)
        if patch.top is not None:
            elem.top = round(patch.top, 3)
        if isinstance(elem, KPIRowElement):
            for card in elem.cards:
                card.left = round(card.left + dx, 3)
                card.top = round(card.top + dy, 3)
        return True

    if op == "resize":
        if patch.width is not None and patch.width > 0:
            elem.width = round(patch.width, 3)
        if patch.height is not None and patch.height > 0:
            elem.height = round(patch.height, 3)
            if isinstance(elem, KPIRowElement):
                elem.card_height = elem.height
                for card in elem.cards:
                    card.height = elem.height
        return True

    if op == "adjust_font":
        if patch.font_size is not None and patch.font_size > 0:
            if isinstance(elem, TextBoxElement):
                elem.font_size = float(patch.font_size)
                return True
            if hasattr(elem, "font_size"):
                setattr(elem, "font_size", float(patch.font_size))
                return True
        return False

    if op == "replace_text":
        if isinstance(elem, TextBoxElement) and patch.text is not None:
            elem.text = patch.text
            return True
        if isinstance(elem, KPICardElement):
            changed = False
            if "title" in patch.extra_params:
                elem.title = str(patch.extra_params["title"])
                changed = True
            if "value" in patch.extra_params:
                elem.value = str(patch.extra_params["value"])
                changed = True
            elif patch.text is not None:
                elem.value = patch.text
                changed = True
            if "subtitle" in patch.extra_params:
                elem.subtitle = str(patch.extra_params["subtitle"])
                changed = True
            return changed
        return False

    if op == "set_color":
        if patch.color:
            if isinstance(elem, KPICardElement):
                elem.accent_color = patch.color
                return True
            if isinstance(elem, TextBoxElement):
                elem.font_color = patch.color
                return True
            if isinstance(elem, TableElement):
                elem.header_bg = patch.color
                return True
            if isinstance(elem, ChartElement) and elem.series:
                elem.series[0].color = patch.color
                return True
        return False

    return False


def _apply_patch_to_split_child(
    split_elem: TwoColumnSplitElement,
    is_left: bool,
    patch: ParametricPatch,
) -> bool:
    """Apply a patch targeting either child of a TwoColumnSplitElement."""
    child = split_elem.left_element if is_left else split_elem.right_element
    if child is None:
        return False

    if patch.op == "resize":
        changed = False
        if patch.width is not None and patch.width > 0:
            if is_left:
                split_elem.left_width = round(patch.width, 3)
            else:
                split_elem.right_width = round(patch.width, 3)
            split_elem.width = round(
                split_elem.left_width + split_elem.split_gap + split_elem.right_width, 4
            )
            child.width = round(patch.width, 3)
            changed = True
        if patch.height is not None and patch.height > 0:
            split_elem.height = round(patch.height, 3)
            child.height = round(patch.height, 3)
            changed = True
        return changed

    if patch.op == "shift":
        if is_left:
            split_elem.left = round(split_elem.left + patch.dx, 3)
        elif patch.dx != 0:
            split_elem.split_gap = round(max(0.0, split_elem.split_gap + patch.dx), 3)
            split_elem.width = round(
                split_elem.left_width + split_elem.split_gap + split_elem.right_width, 4
            )
        if patch.dy != 0:
            split_elem.top = round(split_elem.top + patch.dy, 3)
        return True

    if patch.op == "reposition":
        if patch.left is not None and is_left:
            split_elem.left = round(patch.left, 3)
        if patch.top is not None:
            split_elem.top = round(patch.top, 3)
        return True

    return _apply_patch_to_element(child, patch)


def apply_patches(
    presentation: PresentationDSL,
    patches: Sequence[Union[ParametricPatch, Dict[str, Any]]],
) -> PresentationDSL:
    """
    Apply a sequence of parametric patches to a PresentationDSL, returning a
    deep-copied modified presentation without mutating the input.
    """
    new_deck = presentation.model_copy(deep=True)
    patch_objs = [
        p if isinstance(p, ParametricPatch) else ParametricPatch.from_dict(p)
        for p in patches
    ]

    for p in patch_objs:
        target_slide = next((s for s in new_deck.slides if s.id == p.slide_id), None)
        if target_slide is None:
            continue

        applied = False
        for elem in target_slide.elements:
            if elem.id == p.element_id:
                applied = _apply_patch_to_element(elem, p)
                break

            if isinstance(elem, KPIRowElement):
                for card in elem.cards:
                    if card.id == p.element_id:
                        applied = _apply_patch_to_element(card, p)
                        break
                if applied:
                    break

            if isinstance(elem, TwoColumnSplitElement):
                left_id = getattr(elem.left_element, "id", None)
                if left_id == p.element_id or f"{elem.id}_left" == p.element_id:
                    applied = _apply_patch_to_split_child(elem, is_left=True, patch=p)
                    break

                right_id = getattr(elem.right_element, "id", None)
                if right_id == p.element_id or f"{elem.id}_right" == p.element_id:
                    applied = _apply_patch_to_split_child(elem, is_left=False, patch=p)
                    break

    return new_deck


def auto_resolve_violations(
    presentation: PresentationDSL,
    max_iterations: int = 5,
    auditor: Optional[DeterministicGeometricAuditor] = None,
) -> Tuple[PresentationDSL, List[Dict[str, Any]], bool]:
    """
    Iterative closed-loop layout repair:
    Runs Stage A geometric audit, applies recommended surgical patches, and repeats
    until all collisions, margin breaches, and text overflows are resolved or
    max_iterations is reached.
    """
    geom_auditor = auditor or DeterministicGeometricAuditor()
    current_deck = presentation.model_copy(deep=True)
    all_applied_patches: List[Dict[str, Any]] = []

    for _ in range(max(1, max_iterations)):
        report = geom_auditor.audit_presentation(current_deck)
        if report.is_valid or not report.all_suggested_patches:
            return current_deck, all_applied_patches, report.is_valid

        current_deck = apply_patches(current_deck, report.all_suggested_patches)
        all_applied_patches.extend(report.all_suggested_patches)

    final_report = geom_auditor.audit_presentation(current_deck)
    return current_deck, all_applied_patches, final_report.is_valid
