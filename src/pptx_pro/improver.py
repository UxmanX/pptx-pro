"""
improver.py - Existing Presentation Modernization & Restyling Engine.

Upgrades existing `.pptx` decks with:
1. Widescreen 16:9 canvas normalization (13.333" x 7.5").
2. Typography harmonization across titles and body text.
3. Neutral executive color palette styling.
4. Table styling upgrade with alternating fills and alert cell highlighting.
5. Bullet-metric pattern extraction into executive KPI cards.
"""

from __future__ import annotations

import os
import re
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.util import Inches, Pt

from .compiler import add_kpi_card, format_table_cells, hex_to_rgbcolor
from .renderer import render_presentation

ALERT_KEYWORDS = {
    "critical",
    "urgent",
    "at risk",
    "blocked",
    "fail",
    "failure",
    "escalated",
    "overdue",
}

METRIC_PATTERN = re.compile(
    r"^(?:[-*\u2022]\s*)?([A-Za-z\s/]{3,30}?):\s*"
    r"([$€£]?\d+(?:[.,]\d+)?[kKmM%]?|\d+)\s*"
    r"(?:\((.*?)\)|[-\u2013]\s*(.*?))?$"
)

THEMES: Dict[str, Dict[str, str]] = {
    "modern_slate": {
        "primary": "#2563EB",
        "secondary": "#0F172A",
        "accent": "#0EA5E9",
        "highlight_red": "#DC2626",
    },
    "emerald_exec": {
        "primary": "#059669",
        "secondary": "#0F172A",
        "accent": "#10B981",
        "highlight_red": "#DC2626",
    },
    "classic_navy": {
        "primary": "#1D4ED8",
        "secondary": "#1E293B",
        "accent": "#38BDF8",
        "highlight_red": "#DC2626",
    },
}


def is_alert_cell(cell_text: str, _row: int, _col: int) -> bool:
    """Return True if a table cell contains critical/at-risk status keywords."""
    lower = cell_text.lower()
    return any(kw in lower for kw in ALERT_KEYWORDS)


class PresentationImprover:
    """Audits and modernizes existing PowerPoint `.pptx` presentations."""

    def __init__(
        self,
        primary_color_hex: str = "#2563EB",
        secondary_color_hex: str = "#0F172A",
        accent_color_hex: str = "#0EA5E9",
        highlight_red_hex: str = "#DC2626",
        font_family: str = "Segoe UI",
    ):
        self.primary_hex = primary_color_hex
        self.secondary_hex = secondary_color_hex
        self.accent_hex = accent_color_hex
        self.highlight_red_hex = highlight_red_hex
        self.font_family = font_family

    def improve_deck(
        self,
        input_pptx_path: str,
        output_pptx_path: Optional[str] = None,
        convert_kpi_metrics: bool = True,
        export_renders: bool = False,
        renderer_backend: str = "auto",
    ) -> Tuple[bool, str, Dict[str, Any]]:
        """
        Read an existing `.pptx`, harmonize typography and colors, upgrade tables,
        optionally convert metric bullets to KPI cards, and write the improved deck.
        """
        input_path = os.path.abspath(input_pptx_path)
        if not os.path.exists(input_path):
            return False, f"File not found: {input_path}", {}

        if not output_pptx_path:
            base, ext = os.path.splitext(input_path)
            output_pptx_path = f"{base}_improved{ext}"
        output_path = os.path.abspath(output_pptx_path)

        try:
            prs = Presentation(input_path)
        except Exception as exc:
            return False, f"Failed to open presentation: {exc}", {}

        orig_width_in = prs.slide_width / 914400.0
        orig_height_in = prs.slide_height / 914400.0
        widescreen_adjusted = False

        if abs(orig_width_in - 13.333) > 0.1 or abs(orig_height_in - 7.5) > 0.1:
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            widescreen_adjusted = True

        stats: Dict[str, Any] = {
            "total_slides": len(prs.slides),
            "widescreen_adjusted": widescreen_adjusted,
            "tables_improved": 0,
            "text_boxes_styled": 0,
            "kpi_cards_created": 0,
            "alert_cells_highlighted": 0,
            "output_path": output_path,
        }

        for slide in prs.slides:
            self._improve_slide(slide, stats, convert_kpi_metrics)

        try:
            os.makedirs(os.path.dirname(output_path), exist_ok=True)
            prs.save(output_path)
        except Exception as exc:
            return False, f"Failed to save improved presentation: {exc}", stats

        render_status = "Skipped"
        if export_renders:
            base_no_ext = os.path.splitext(output_path)[0]
            res = render_presentation(
                output_path,
                out_pdf_path=f"{base_no_ext}.pdf",
                out_png_dir=f"{base_no_ext}_slides",
                backend=renderer_backend,
            )
            render_status = f"OK ({res.backend})" if res.success else f"Failed ({res.message})"

        msg = (
            f"Successfully improved presentation ({len(prs.slides)} slides). "
            f"Widescreen 16:9: {'Upgraded' if widescreen_adjusted else 'Preserved'}; "
            f"Tables: {stats['tables_improved']}; "
            f"Alert highlights: {stats['alert_cells_highlighted']}; "
            f"Text boxes styled: {stats['text_boxes_styled']}; "
            f"KPI cards created: {stats['kpi_cards_created']}; "
            f"Renders: {render_status}."
        )
        return True, msg, stats

    def _improve_slide(
        self,
        slide: Any,
        stats: Dict[str, Any],
        convert_kpi: bool,
    ) -> None:
        shapes_to_clear: List[Any] = []
        new_kpis_to_add: List[Tuple[Any, Any, Any, List[Tuple[str, str, str]]]] = []

        for shape in slide.shapes:
            if shape.has_table:
                self._modernize_table(shape.table, stats)
                continue

            if shape.has_text_frame:
                if self._is_title_shape(shape):
                    self._modernize_title(shape.text_frame)
                else:
                    if convert_kpi:
                        kpis = self._extract_kpi_candidates(shape)
                        if 2 <= len(kpis) <= 4:
                            shapes_to_clear.append(shape)
                            new_kpis_to_add.append((shape.left, shape.top, shape.width, kpis))
                            continue
                    self._modernize_body_text(shape.text_frame)
                stats["text_boxes_styled"] += 1

        for shape in shapes_to_clear:
            shape.text_frame.text = ""

        for left_val, top_val, width_val, kpis in new_kpis_to_add:
            card_count = len(kpis)
            gap = Inches(0.2)
            card_w = int((width_val - gap * (card_count - 1)) / card_count)
            card_h = Inches(1.1)

            palette = [
                self.primary_hex,
                self.secondary_hex,
                self.accent_hex,
                self.highlight_red_hex,
            ]
            for i, (k_title, k_val, k_sub) in enumerate(kpis):
                c_left = left_val + i * (card_w + gap)
                add_kpi_card(
                    slide=slide,
                    left=c_left,
                    top=top_val,
                    width=card_w,
                    height=card_h,
                    title=k_title,
                    value=k_val,
                    subtitle=k_sub,
                    accent_color_hex=palette[i % len(palette)],
                    bg_color_hex="#F8FAFC",
                    font_family=self.font_family,
                )
                stats["kpi_cards_created"] += 1

    def _modernize_table(self, table: Any, stats: Dict[str, Any]) -> None:
        stats["tables_improved"] += 1
        format_table_cells(
            table=table,
            header_bg_hex=self.primary_hex,
            header_fg_hex="#FFFFFF",
            alt_row_bg_hex="#F8FAFC",
            base_row_bg_hex="#FFFFFF",
            text_color_hex="#0F172A",
            highlight_red_hex=self.highlight_red_hex,
            is_chronic_fn=is_alert_cell,
            font_family=self.font_family,
        )
        for r_idx in range(1, len(table.rows)):
            for c_idx in range(len(table.columns)):
                txt = table.cell(r_idx, c_idx).text.strip()
                if is_alert_cell(txt, r_idx, c_idx):
                    stats["alert_cells_highlighted"] += 1

    def _is_title_shape(self, shape: Any) -> bool:
        top_in = shape.top / 914400.0
        height_in = shape.height / 914400.0
        return top_in < 1.8 and height_in < 1.5

    def _modernize_title(self, tf: Any) -> None:
        for p in tf.paragraphs:
            p.font.name = self.font_family
            p.font.bold = True
            p.font.color.rgb = hex_to_rgbcolor(self.secondary_hex)
            if not p.font.size or p.font.size > Pt(28) or p.font.size < Pt(18):
                p.font.size = Pt(22)

    def _modernize_body_text(self, tf: Any) -> None:
        for p in tf.paragraphs:
            p.font.name = self.font_family
            if not p.font.color or not hasattr(p.font.color, "rgb") or p.font.color.rgb is None:
                p.font.color.rgb = hex_to_rgbcolor("#0F172A")
            if not p.font.size or p.font.size > Pt(18):
                p.font.size = Pt(11)
            elif p.font.size < Pt(8):
                p.font.size = Pt(9.5)

    def _extract_kpi_candidates(self, shape: Any) -> List[Tuple[str, str, str]]:
        candidates: List[Tuple[str, str, str]] = []
        for p in shape.text_frame.paragraphs:
            text = p.text.strip()
            if not text:
                continue
            m = METRIC_PATTERN.match(text)
            if m:
                label = m.group(1).strip()
                val = m.group(2).strip()
                sub = (m.group(3) or m.group(4) or "").strip()
                candidates.append((label, val, sub))
        return candidates


def improve_presentation_file(
    input_file: str,
    output_file: Optional[str] = None,
    theme: str = "modern_slate",
    export_renders: bool = False,
) -> Tuple[bool, str]:
    """Restyle an existing `.pptx` file using a named neutral executive theme."""
    palette = THEMES.get(theme, THEMES["modern_slate"])
    improver = PresentationImprover(
        primary_color_hex=palette["primary"],
        secondary_color_hex=palette["secondary"],
        accent_color_hex=palette["accent"],
        highlight_red_hex=palette["highlight_red"],
    )
    ok, msg, _ = improver.improve_deck(
        input_file, output_file, export_renders=export_renders
    )
    return ok, msg
