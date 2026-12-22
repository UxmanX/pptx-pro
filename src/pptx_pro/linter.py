"""
linter.py - Universal PPTX Linter, OOXML Integrity Validator, Deep Inspector & Auto-Fixer.

Works on any `.pptx` archive regardless of authoring tool (python-pptx, PptxGenJS,
PowerPoint, Google Slides, Keynote, Gamma, Copilot, etc.) using only core dependencies
(`python-pptx`, `Pillow` via `geometry.py`, and Python stdlib).

Public API:
    - lint_pptx_file(...) -> PptxLintReport
    - inspect_pptx_file(...) -> PptxInspectionReport
    - fix_pptx_file(...) -> dict
    - relative_luminance(rgb) -> float
    - wcag_contrast_ratio(rgb_a, rgb_b) -> float
"""

from __future__ import annotations

import math
import os
import posixpath
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, Set, Tuple

from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.util import Pt

from .geometry import BoundingBox, estimate_text_capacity
from .hydrator import (
    extract_layout_placeholders,
    is_potx_archive,
    open_presentation,
    scan_template_tags_in_presentation,
)
from .template_optimizer import VIDEO_EXTENSIONS, inventory_template_media

EMU_PER_INCH: float = 914400.0
LARGE_VIDEO_THRESHOLD_BYTES: int = 5 * 1024 * 1024  # 5 MB
FULL_BLEED_AREA_RATIO: float = 0.85
BOUNDS_EPSILON_IN: float = 0.01
OVERFLOW_TOLERANCE_RATIO: float = 1.08

_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

_EXTERNAL_SCHEMES = ("http://", "https://", "mailto:", "ftp://", "file://", "tel:")
_THEME_COLOR_KEYS = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)
_ACCENT_COLOR_KEYS = ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
_TITLE_PLACEHOLDER_TYPES = {
    PP_PLACEHOLDER.TITLE,
    PP_PLACEHOLDER.CENTER_TITLE,
    PP_PLACEHOLDER.VERTICAL_TITLE,
}
_SUBTITLE_PLACEHOLDER_TYPES = {PP_PLACEHOLDER.SUBTITLE}
_EDGE_PLACEHOLDER_TYPES = {
    PP_PLACEHOLDER.FOOTER,
    PP_PLACEHOLDER.SLIDE_NUMBER,
    PP_PLACEHOLDER.DATE,
    PP_PLACEHOLDER.HEADER,
}


# ---------------------------------------------------------------------------
# Dataclasses
# ---------------------------------------------------------------------------


@dataclass
class LintIssue:
    """Single actionable defect or warning identified in a `.pptx` deck."""

    code: str
    severity: str  # "error", "warning", "info"
    category: str  # "ooxml", "media", "geometry", "typography", "accessibility"
    message: str
    slide_index: Optional[int] = None
    shape_id: Optional[int] = None
    shape_name: Optional[str] = None
    details: Dict[str, Any] = field(default_factory=dict)
    hint: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class PptxLintReport:
    """Complete OOXML, geometry, typography, and accessibility lint report."""

    file_path: str
    score: int
    grade: str
    is_valid: bool
    error_count: int
    warning_count: int
    info_count: int = 0
    slide_count: int = 0
    slide_width_in: float = 0.0
    slide_height_in: float = 0.0
    ooxml_issues: List[LintIssue] = field(default_factory=list)
    slide_issues: List[LintIssue] = field(default_factory=list)
    style_issues: List[LintIssue] = field(default_factory=list)
    summary: Dict[str, Any] = field(default_factory=dict)

    @property
    def all_issues(self) -> List[LintIssue]:
        return [*self.ooxml_issues, *self.slide_issues, *self.style_issues]

    def to_dict(self) -> Dict[str, Any]:
        return {
            "file_path": self.file_path,
            "score": self.score,
            "grade": self.grade,
            "is_valid": self.is_valid,
            "error_count": self.error_count,
            "warning_count": self.warning_count,
            "info_count": self.info_count,
            "slide_count": self.slide_count,
            "slide_width_in": self.slide_width_in,
            "slide_height_in": self.slide_height_in,
            "ooxml_issues": [i.to_dict() for i in self.ooxml_issues],
            "slide_issues": [i.to_dict() for i in self.slide_issues],
            "style_issues": [i.to_dict() for i in self.style_issues],
            "summary": dict(self.summary),
        }


@dataclass
class ShapeInfo:
    """Structured metadata for a single shape extracted by `inspect_pptx_file`."""

    id: int
    name: str
    shape_type: str
    left: float
    top: float
    width: float
    height: float
    text: str = ""
    has_table: bool = False
    table_rows: int = 0
    table_cols: int = 0
    table_preview: List[List[str]] = field(default_factory=list)
    has_chart: bool = False
    chart_type: Optional[str] = None
    placeholder_idx: Optional[int] = None
    font_families: List[str] = field(default_factory=list)
    font_sizes_pt: List[float] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class SlideInspection:
    """Structured metadata for a single slide extracted by `inspect_pptx_file`."""

    slide_index: int
    slide_id: int
    layout_name: str
    title: str
    notes: str
    shape_count: int
    shapes: List[ShapeInfo] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "slide_index": self.slide_index,
            "slide_id": self.slide_id,
            "layout_name": self.layout_name,
            "title": self.title,
            "notes": self.notes,
            "shape_count": self.shape_count,
            "shapes": [s.to_dict() for s in self.shapes],
        }


@dataclass
class PptxInspectionReport:
    """Deep structured inventory of any `.pptx` presentation."""

    file_path: str
    file_size_bytes: int
    slide_width_in: float
    slide_height_in: float
    aspect_ratio: str
    slide_count: int
    core_properties: Dict[str, Optional[str]] = field(default_factory=dict)
    slide_masters: List[Dict[str, Any]] = field(default_factory=list)
    slides: List[SlideInspection] = field(default_factory=list)
    font_families: List[str] = field(default_factory=list)
    theme_colors: Dict[str, str] = field(default_factory=dict)
    theme_fonts: Dict[str, str] = field(default_factory=dict)
    accent_colors: List[str] = field(default_factory=list)
    media_summary: Dict[str, Any] = field(default_factory=dict)
    is_potx: bool = False
    template_tags: List[str] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "file_path": self.file_path,
            "file_size_bytes": self.file_size_bytes,
            "slide_width_in": self.slide_width_in,
            "slide_height_in": self.slide_height_in,
            "aspect_ratio": self.aspect_ratio,
            "slide_count": self.slide_count,
            "is_potx": self.is_potx,
            "core_properties": dict(self.core_properties),
            "slide_masters": list(self.slide_masters),
            "slides": [s.to_dict() for s in self.slides],
            "font_families": list(self.font_families),
            "theme_colors": dict(self.theme_colors),
            "theme_fonts": dict(self.theme_fonts),
            "accent_colors": list(self.accent_colors),
            "template_tags": list(self.template_tags),
            "media_summary": dict(self.media_summary),
        }


# ---------------------------------------------------------------------------
# Color & WCAG 2.1 Contrast Utilities
# ---------------------------------------------------------------------------


def _linearize_srgb_channel(channel_8bit: int) -> float:
    srgb = max(0, min(255, int(channel_8bit))) / 255.0
    if srgb <= 0.03928:
        return srgb / 12.92
    return ((srgb + 0.055) / 1.055) ** 2.4


def relative_luminance(rgb: Tuple[int, int, int]) -> float:
    """Compute WCAG 2.1 relative luminance in [0.0, 1.0] for an (R, G, B) triple."""
    r, g, b = rgb
    return (
        0.2126 * _linearize_srgb_channel(r)
        + 0.7152 * _linearize_srgb_channel(g)
        + 0.0722 * _linearize_srgb_channel(b)
    )


def wcag_contrast_ratio(rgb_a: Tuple[int, int, int], rgb_b: Tuple[int, int, int]) -> float:
    """Compute WCAG 2.1 contrast ratio in [1.0, 21.0] between two (R, G, B) colors."""
    la = relative_luminance(rgb_a)
    lb = relative_luminance(rgb_b)
    lighter = max(la, lb)
    darker = min(la, lb)
    return (lighter + 0.05) / (darker + 0.05)


def _hex_to_rgb_tuple(hex_str: str) -> Optional[Tuple[int, int, int]]:
    cleaned = hex_str.strip().lstrip("#")
    if len(cleaned) != 6:
        return None
    try:
        return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))
    except ValueError:
        return None


def _rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _rgbcolor_to_tuple(rgb_obj: Any) -> Optional[Tuple[int, int, int]]:
    if rgb_obj is None:
        return None
    try:
        return (int(rgb_obj[0]), int(rgb_obj[1]), int(rgb_obj[2]))
    except Exception:
        return _hex_to_rgb_tuple(str(rgb_obj))


# ---------------------------------------------------------------------------
# OOXML Package & Theme Helpers
# ---------------------------------------------------------------------------


def _resolve_rels_target(rels_path: str, target: str) -> str:
    """Resolve an internal OPC `.rels` target path relative to its owning part."""
    cleaned = target.split("#", 1)[0].replace("\\", "/").strip()
    if cleaned.startswith("/"):
        return posixpath.normpath(cleaned.lstrip("/"))

    rels_norm = rels_path.replace("\\", "/")
    if rels_norm == "_rels/.rels":
        base_dir = ""
    else:
        rels_dir = posixpath.dirname(rels_norm)
        if posixpath.basename(rels_dir) == "_rels":
            base_dir = posixpath.dirname(rels_dir)
        else:
            base_dir = rels_dir

    joined = posixpath.join(base_dir, cleaned) if base_dir else cleaned
    return posixpath.normpath(joined)


def _is_external_target(target: str, target_mode: Optional[str]) -> bool:
    if target_mode and target_mode.strip().lower() == "external":
        return True
    stripped = target.strip()
    if not stripped or stripped.startswith("#") or stripped.upper() == "NULL":
        return True
    low = stripped.lower()
    return low.startswith(_EXTERNAL_SCHEMES)


def _extract_theme_info_from_zip(
    zip_obj: zipfile.ZipFile,
) -> Tuple[Dict[str, str], Dict[str, str]]:
    """
    Extract theme color palette (`dk1`, `lt1`, `accent1`..`accent6`, etc.) and
    theme fonts (`major`, `minor`) from `ppt/theme/theme*.xml`.
    """
    theme_colors: Dict[str, str] = {}
    theme_fonts: Dict[str, str] = {}

    theme_files = sorted(
        f
        for f in zip_obj.namelist()
        if f.lower().startswith("ppt/theme/theme") and f.lower().endswith(".xml")
    )
    if not theme_files:
        return theme_colors, theme_fonts

    try:
        root = ET.fromstring(zip_obj.read(theme_files[0]))
    except Exception:
        return theme_colors, theme_fonts

    clr_scheme = root.find(f".//{{{_A_NS}}}clrScheme")
    if clr_scheme is not None:
        for key in _THEME_COLOR_KEYS:
            elem = clr_scheme.find(f"{{{_A_NS}}}{key}")
            if elem is None:
                continue
            srgb = elem.find(f"{{{_A_NS}}}srgbClr")
            if srgb is not None and srgb.get("val"):
                val = srgb.get("val", "").strip().upper()
                if len(val) == 6:
                    theme_colors[key] = f"#{val}"
                    continue
            sys_clr = elem.find(f"{{{_A_NS}}}sysClr")
            if sys_clr is not None and sys_clr.get("lastClr"):
                val = sys_clr.get("lastClr", "").strip().upper()
                if len(val) == 6:
                    theme_colors[key] = f"#{val}"

    font_scheme = root.find(f".//{{{_A_NS}}}fontScheme")
    if font_scheme is not None:
        major = font_scheme.find(f"{{{_A_NS}}}majorFont/{{{_A_NS}}}latin")
        if major is not None and major.get("typeface"):
            theme_fonts["major"] = major.get("typeface", "").strip()
        minor = font_scheme.find(f"{{{_A_NS}}}minorFont/{{{_A_NS}}}latin")
        if minor is not None and minor.get("typeface"):
            theme_fonts["minor"] = minor.get("typeface", "").strip()

    return theme_colors, theme_fonts


def _audit_ooxml_package(
    abs_path: str,
) -> Tuple[List[LintIssue], bool, Dict[str, str], Dict[str, str], Dict[str, Any]]:
    """
    Validate ZIP integrity, required OPC parts, XML well-formedness, internal `.rels`
    target resolution, orphaned media, and large embedded videos.

    Returns (issues, can_open_pptx, theme_colors, theme_fonts, media_summary).
    """
    issues: List[LintIssue] = []
    theme_colors: Dict[str, str] = {}
    theme_fonts: Dict[str, str] = {}
    media_summary: Dict[str, Any] = {}

    if not zipfile.is_zipfile(abs_path):
        issues.append(
            LintIssue(
                code="OOXML_INVALID_ZIP",
                severity="error",
                category="ooxml",
                message="File is not a valid ZIP/OOXML archive.",
                hint="Verify the file is a valid `.pptx` package and not corrupted or truncated.",
            )
        )
        return issues, False, theme_colors, theme_fonts, media_summary

    try:
        with zipfile.ZipFile(abs_path, "r") as z:
            bad_entry = z.testzip()
            if bad_entry is not None:
                issues.append(
                    LintIssue(
                        code="OOXML_CORRUPT_ZIP_ENTRY",
                        severity="error",
                        category="ooxml",
                        message=f"Corrupt ZIP entry detected (CRC mismatch): '{bad_entry}'.",
                        details={"entry": bad_entry},
                        hint="Re-export or repair the presentation archive.",
                    )
                )

            all_members = [m for m in z.namelist() if not m.endswith("/")]
            member_set: Set[str] = set(all_members)
            lower_to_member: Dict[str, str] = {m.lower(): m for m in all_members}

            # Required OPC root parts
            for required in ("[Content_Types].xml", "_rels/.rels"):
                if required not in member_set and required.lower() not in lower_to_member:
                    issues.append(
                        LintIssue(
                            code="OOXML_MISSING_REQUIRED_PART",
                            severity="error",
                            category="ooxml",
                            message=f"Missing required OOXML package part: '{required}'.",
                            details={"part": required},
                            hint="Re-save the deck with a compliant OOXML writer.",
                        )
                    )

            referenced_parts_lower: Set[str] = set()
            parsed_rels_roots: List[Tuple[str, ET.Element]] = []

            # Parse every .xml and .rels member
            for member in all_members:
                low = member.lower()
                if not (low.endswith(".xml") or low.endswith(".rels")):
                    continue
                try:
                    raw = z.read(member)
                    root = ET.fromstring(raw)
                except ET.ParseError as exc:
                    issues.append(
                        LintIssue(
                            code="OOXML_MALFORMED_XML",
                            severity="error",
                            category="ooxml",
                            message=f"Malformed XML in '{member}': {exc}",
                            details={"part": member, "error": str(exc)},
                            hint="Fix the XML syntax error or regenerate the affected part.",
                        )
                    )
                    continue
                except Exception as exc:
                    issues.append(
                        LintIssue(
                            code="OOXML_UNREADABLE_PART",
                            severity="error",
                            category="ooxml",
                            message=f"Could not read XML part '{member}': {exc}",
                            details={"part": member, "error": str(exc)},
                        )
                    )
                    continue

                if low.endswith(".rels"):
                    parsed_rels_roots.append((member, root))

            # Verify all internal relationship targets resolve to actual archive members
            for rels_part, root in parsed_rels_roots:
                for elem in root:
                    tag_local = elem.tag.rsplit("}", 1)[-1]
                    if tag_local != "Relationship":
                        continue
                    target = elem.get("Target", "")
                    target_mode = elem.get("TargetMode")
                    rel_id = elem.get("Id", "")
                    rel_type = elem.get("Type", "")

                    if _is_external_target(target, target_mode):
                        continue

                    resolved = _resolve_rels_target(rels_part, target)
                    resolved_unquoted = urllib.parse.unquote(resolved)

                    matched_member: Optional[str] = None
                    if not resolved.startswith(".."):
                        if resolved in member_set:
                            matched_member = resolved
                        elif resolved_unquoted in member_set:
                            matched_member = resolved_unquoted
                        elif resolved.lower() in lower_to_member:
                            matched_member = lower_to_member[resolved.lower()]
                        elif resolved_unquoted.lower() in lower_to_member:
                            matched_member = lower_to_member[resolved_unquoted.lower()]

                    if matched_member is not None:
                        referenced_parts_lower.add(matched_member.lower())
                    else:
                        issues.append(
                            LintIssue(
                                code="OOXML_DANGLING_REL",
                                severity="error",
                                category="ooxml",
                                message=(
                                    f"Dangling relationship in '{rels_part}' (Id={rel_id}): "
                                    f"target '{target}' resolves to missing part '{resolved}'."
                                ),
                                details={
                                    "rels_part": rels_part,
                                    "rel_id": rel_id,
                                    "rel_type": rel_type,
                                    "target": target,
                                    "resolved_target": resolved,
                                },
                                hint=(
                                    "Remove the orphaned Relationship entry or restore the missing "
                                    "part to prevent PowerPoint's repair dialog."
                                ),
                            )
                        )

            # Extract theme palette and fonts
            theme_colors, theme_fonts = _extract_theme_info_from_zip(z)

            # Media audit (unreferenced media + large embedded videos > 5 MB)
            media_files = [m for m in all_members if m.lower().startswith("ppt/media/")]
            for m_file in media_files:
                info = z.getinfo(m_file)
                ext = os.path.splitext(m_file)[1].lower()
                is_video = ext in VIDEO_EXTENSIONS

                if m_file.lower() not in referenced_parts_lower:
                    size_kb = round(info.file_size / 1024.0, 1)
                    issues.append(
                        LintIssue(
                            code="ORPHANED_MEDIA",
                            severity="warning",
                            category="media",
                            message=(
                                f"Unreferenced media file '{m_file}' ({size_kb} KB) is not "
                                f"linked by any `.rels` part."
                            ),
                            details={
                                "filename": m_file,
                                "size_bytes": info.file_size,
                                "size_kb": size_kb,
                            },
                            hint=(
                                "Run `pptx-pro optimize <input.pptx> -o <output.pptx>` to "
                                "remove orphaned media safely."
                            ),
                        )
                    )

                if is_video and info.file_size > LARGE_VIDEO_THRESHOLD_BYTES:
                    size_mb = round(info.file_size / (1024.0 * 1024.0), 2)
                    issues.append(
                        LintIssue(
                            code="LARGE_VIDEO",
                            severity="warning",
                            category="media",
                            message=(
                                f"Large embedded video '{m_file}' ({size_mb:.2f} MB) exceeds "
                                f"5 MB threshold."
                            ),
                            details={
                                "filename": m_file,
                                "size_bytes": info.file_size,
                                "size_mb": size_mb,
                            },
                            hint=(
                                "Run `pptx-pro optimize <input.pptx> -o <output.pptx>` to "
                                "replace heavy embedded videos with a 36-byte ISO MP4 stub."
                            ),
                        )
                    )
    except zipfile.BadZipFile as exc:
        issues.append(
            LintIssue(
                code="OOXML_INVALID_ZIP",
                severity="error",
                category="ooxml",
                message=f"Failed to read ZIP archive: {exc}",
                hint="Verify the file is a valid `.pptx` package.",
            )
        )
        return issues, False, theme_colors, theme_fonts, media_summary

    try:
        media_summary = inventory_template_media(abs_path).to_dict()
    except Exception:
        media_summary = {}

    fatal_codes = {
        "OOXML_INVALID_ZIP",
        "OOXML_CORRUPT_ZIP_ENTRY",
        "OOXML_MISSING_REQUIRED_PART",
    }
    can_open = not any(i.code in fatal_codes for i in issues)
    return issues, can_open, theme_colors, theme_fonts, media_summary


# ---------------------------------------------------------------------------
# Shape, Typography & Color Introspection Helpers
# ---------------------------------------------------------------------------


def _normalize_font_name(
    raw_name: Optional[str], theme_fonts: Dict[str, str]
) -> Optional[str]:
    if not raw_name:
        return None
    cleaned = raw_name.strip()
    if not cleaned:
        return None
    low = cleaned.lower()
    if low.startswith("+mj"):
        return theme_fonts.get("major") or None
    if low.startswith("+mn"):
        return theme_fonts.get("minor") or None
    return cleaned


def _get_shape_bbox(shape: Any) -> Optional[BoundingBox]:
    """Convert shape EMUs to a `BoundingBox` in inches, or None if unpositioned."""
    try:
        left = shape.left
        top = shape.top
        width = shape.width
        height = shape.height
    except Exception:
        return None
    if left is None or top is None or width is None or height is None:
        return None
    return BoundingBox(
        left=float(left) / EMU_PER_INCH,
        top=float(top) / EMU_PER_INCH,
        width=float(width) / EMU_PER_INCH,
        height=float(height) / EMU_PER_INCH,
    )


def _get_placeholder_type(shape: Any) -> Optional[Any]:
    try:
        if shape.is_placeholder:
            return shape.placeholder_format.type
    except Exception:
        pass
    return None


def _shape_has_text(shape: Any) -> bool:
    try:
        return bool(shape.has_text_frame and shape.text_frame.text.strip())
    except Exception:
        return False


def _shape_is_table(shape: Any) -> bool:
    try:
        return bool(shape.has_table)
    except Exception:
        return False


def _shape_is_chart(shape: Any) -> bool:
    try:
        return bool(shape.has_chart)
    except Exception:
        return False


def _shape_has_visible_fill(shape: Any) -> bool:
    try:
        fill_type = shape.fill.type
        return fill_type is not None and fill_type != MSO_FILL.BACKGROUND
    except Exception:
        return False


def _shape_has_visible_line(shape: Any) -> bool:
    try:
        line_fill_type = shape.line.fill.type
        return line_fill_type is not None and line_fill_type != MSO_FILL.BACKGROUND
    except Exception:
        return False


def _extract_solid_fill_rgb(
    fill_obj: Any, theme_colors: Optional[Dict[str, str]] = None
) -> Optional[Tuple[int, int, int]]:
    """Return explicit solid fill (R, G, B) tuple, or None if transparent/non-solid."""
    try:
        if fill_obj.type != MSO_FILL.SOLID:
            return None
        color = fill_obj.fore_color
        if color.type == MSO_COLOR_TYPE.RGB:
            return _rgbcolor_to_tuple(color.rgb)
    except Exception:
        pass
    return None


def _extract_xml_solid_fill_rgb(
    elem: Any, theme_colors: Dict[str, str]
) -> Optional[Tuple[int, int, int]]:
    """Inspect DrawingML XML for an explicit `<a:solidFill>` srgb/scheme color."""
    if elem is None:
        return None
    try:
        solid = elem.find(f".//{{{_A_NS}}}solidFill")
        if solid is None:
            return None
        srgb = solid.find(f"{{{_A_NS}}}srgbClr")
        if srgb is not None and srgb.get("val"):
            return _hex_to_rgb_tuple(srgb.get("val", ""))
        scheme = solid.find(f"{{{_A_NS}}}schemeClr")
        if scheme is not None and scheme.get("val"):
            val = scheme.get("val", "")
            mapped = {"bg1": "lt1", "bg2": "lt2", "tx1": "dk1", "tx2": "dk2"}.get(val, val)
            if mapped in theme_colors:
                return _hex_to_rgb_tuple(theme_colors[mapped])
    except Exception:
        pass
    return None


def _resolve_slide_background_rgb(
    slide: Any, theme_colors: Dict[str, str]
) -> Optional[Tuple[int, int, int]]:
    """
    Resolve explicit solid slide background color, checking slide -> layout -> master.
    Returns None when the background is a picture, gradient, or pattern.
    """
    for owner in (slide, getattr(slide, "slide_layout", None)):
        if owner is None:
            continue
        try:
            bg = owner.background
            fill_type = bg.fill.type
            if fill_type == MSO_FILL.SOLID:
                rgb = _extract_solid_fill_rgb(bg.fill, theme_colors)
                if rgb is not None:
                    return rgb
            elif fill_type in (MSO_FILL.PICTURE, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED):
                return None
        except Exception:
            pass

    # Check slide master explicit background or theme bg1/lt1 fallback
    try:
        master = slide.slide_layout.slide_master
        bg_fill_type = master.background.fill.type
        if bg_fill_type == MSO_FILL.SOLID:
            rgb = _extract_solid_fill_rgb(master.background.fill, theme_colors)
            if rgb is not None:
                return rgb
        elif bg_fill_type in (MSO_FILL.PICTURE, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED):
            return None

        # Check XML bgPr or bgRef on slide master
        bg_el = master._element.find(f"{{{_P_NS}}}cSld/{{{_P_NS}}}bg")
        if bg_el is not None:
            bg_pr = bg_el.find(f"{{{_P_NS}}}bgPr")
            if bg_pr is not None:
                rgb = _extract_xml_solid_fill_rgb(bg_pr, theme_colors)
                if rgb is not None:
                    return rgb
                # Skip contrast guessing on non-solid picture/gradient/pattern backgrounds
                for non_solid_tag in ("blipFill", "gradFill", "pattFill"):
                    if bg_pr.find(f"{{{_A_NS}}}{non_solid_tag}") is not None:
                        return None
            bg_ref = bg_el.find(f"{{{_P_NS}}}bgRef")
            if bg_ref is not None:
                scheme = bg_ref.find(f"{{{_A_NS}}}schemeClr")
                if scheme is not None and scheme.get("val"):
                    val = scheme.get("val", "")
                    mapped = {"bg1": "lt1", "bg2": "lt2", "tx1": "dk1", "tx2": "dk2"}.get(val, val)
                    if mapped in theme_colors:
                        return _hex_to_rgb_tuple(theme_colors[mapped])

        # Default PowerPoint master with <a:noFill/> renders using theme lt1 (typically #FFFFFF)
        if "lt1" in theme_colors:
            return _hex_to_rgb_tuple(theme_colors["lt1"])
    except Exception:
        pass

    return None


def _extract_font_color_rgb(font_obj: Any) -> Optional[Tuple[int, int, int]]:
    try:
        color = font_obj.color
        if color is not None and color.type == MSO_COLOR_TYPE.RGB:
            return _rgbcolor_to_tuple(color.rgb)
    except Exception:
        pass
    return None


def _is_full_bleed(box: BoundingBox, slide_area: float) -> bool:
    return (box.area / max(1e-6, slide_area)) > FULL_BLEED_AREA_RATIO


def _is_content_shape_for_collision(shape: Any, box: BoundingBox, slide_area: float) -> bool:
    """
    Determine whether a shape should participate in AABB collision detection.

    Skips full-bleed background shapes (> 85% slide area), zero-area shapes,
    1D lines/connectors, empty placeholders, and textless decorative auto-shapes
    (card frames, accent stripes, panels) so real-world false positives stay near zero.
    """
    if box.width <= 0.005 or box.height <= 0.005:
        return False
    if _is_full_bleed(box, slide_area):
        return False

    try:
        stype = shape.shape_type
    except Exception:
        stype = None

    if stype == MSO_SHAPE_TYPE.LINE:
        return False

    # Non-text visual content is always collision-checked
    if _shape_is_table(shape) or _shape_is_chart(shape):
        return True
    if stype in (
        MSO_SHAPE_TYPE.PICTURE,
        MSO_SHAPE_TYPE.GROUP,
        MSO_SHAPE_TYPE.MEDIA,
        MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT,
        MSO_SHAPE_TYPE.LINKED_OLE_OBJECT,
    ):
        return True

    # For text boxes, placeholders, and auto-shapes: require non-empty text
    return _shape_has_text(shape)


def _default_font_size_for_shape(shape: Any) -> float:
    ph_type = _get_placeholder_type(shape)
    if ph_type in _TITLE_PLACEHOLDER_TYPES:
        return 32.0
    if ph_type in _SUBTITLE_PLACEHOLDER_TYPES:
        return 20.0
    if ph_type in _EDGE_PLACEHOLDER_TYPES:
        return 11.0
    return 18.0


def _paragraph_effective_style(
    paragraph: Any,
    shape: Any,
    theme_fonts: Dict[str, str],
) -> Tuple[float, Optional[str], bool]:
    """
    Resolve effective (font_size_pt, font_name, is_bold) for a paragraph,
    inspecting runs -> paragraph -> XML defRPr -> placeholder/body default.
    """
    run_sizes: List[float] = []
    run_fonts: List[str] = []
    bold_chars = 0
    total_chars = 0

    for run in paragraph.runs:
        r_text = run.text or ""
        if not r_text.strip():
            continue
        char_len = len(r_text.strip())
        total_chars += char_len
        if run.font.size is not None:
            run_sizes.append(float(run.font.size.pt))
        r_font = _normalize_font_name(run.font.name, theme_fonts)
        if r_font:
            run_fonts.append(r_font)
        if run.font.bold is True:
            bold_chars += char_len

    # Font size resolution
    if run_sizes:
        eff_size = max(run_sizes)
    elif paragraph.font.size is not None:
        eff_size = float(paragraph.font.size.pt)
    else:
        xml_sz = _extract_xml_default_font_size_pt(paragraph)
        eff_size = xml_sz if xml_sz is not None else _default_font_size_for_shape(shape)

    # Font family resolution
    if run_fonts:
        eff_font: Optional[str] = run_fonts[0]
    else:
        p_font = _normalize_font_name(paragraph.font.name, theme_fonts)
        eff_font = p_font or theme_fonts.get("minor")

    # Bold resolution
    if total_chars > 0 and bold_chars > 0:
        eff_bold = (bold_chars / total_chars) >= 0.5
    else:
        eff_bold = bool(paragraph.font.bold is True)

    return eff_size, eff_font, eff_bold


def _extract_xml_default_font_size_pt(paragraph: Any) -> Optional[float]:
    try:
        p_el = paragraph._p
        def_rpr = p_el.find(f"{{{_A_NS}}}pPr/{{{_A_NS}}}defRPr")
        if def_rpr is not None and def_rpr.get("sz"):
            return float(def_rpr.get("sz")) / 100.0
    except Exception:
        pass
    return None


def _text_frame_inner_dimensions(
    shape: Any, box: BoundingBox
) -> Tuple[float, float]:
    """Return effective (usable_width_in, usable_height_in) for text measurement."""
    tf = shape.text_frame
    m_left = float(tf.margin_left) / EMU_PER_INCH if tf.margin_left is not None else 0.1
    m_right = float(tf.margin_right) / EMU_PER_INCH if tf.margin_right is not None else 0.1
    m_top = float(tf.margin_top) / EMU_PER_INCH if tf.margin_top is not None else 0.05
    m_bottom = float(tf.margin_bottom) / EMU_PER_INCH if tf.margin_bottom is not None else 0.05

    # estimate_text_capacity already deducts up to 0.16" horizontal breathing room,
    # so only deduct excess horizontal margins beyond 0.16".
    extra_horiz = max(0.0, (m_left + m_right) - 0.16)
    usable_w = max(0.2, box.width - extra_horiz)
    usable_h = max(0.1, box.height - m_top - m_bottom)
    return usable_w, usable_h


def _estimate_text_frame_height(
    shape: Any,
    box: BoundingBox,
    theme_fonts: Dict[str, str],
    *,
    scale_factor: float = 1.0,
    min_font_pt: float = 7.0,
    use_font_metrics: bool = True,
) -> Tuple[float, float, float]:
    """
    Measure total required height (inches) for all paragraphs in `shape.text_frame`
    using `estimate_text_capacity` (Pillow font metrics with heuristic fallback).

    Returns (needed_height_in, available_height_in, max_effective_font_pt).
    """
    usable_w, usable_h = _text_frame_inner_dimensions(shape, box)
    tf = shape.text_frame
    paragraphs = list(tf.paragraphs)
    if not paragraphs:
        return 0.0, usable_h, _default_font_size_for_shape(shape)

    total_h = 0.0
    max_font = 0.0
    non_empty_indices = [i for i, p in enumerate(paragraphs) if p.text.strip()]
    if not non_empty_indices:
        return 0.0, usable_h, _default_font_size_for_shape(shape)

    first_non_empty = non_empty_indices[0]
    last_non_empty = non_empty_indices[-1]

    for idx, p in enumerate(paragraphs):
        p_text = p.text
        eff_size, eff_font, eff_bold = _paragraph_effective_style(p, shape, theme_fonts)
        scaled_size = max(min_font_pt, eff_size * scale_factor)
        max_font = max(max_font, eff_size)

        if not p_text.strip():
            # Preserve intentional blank spacer lines between content paragraphs
            if first_non_empty < idx < last_non_empty:
                total_h += (scaled_size * 1.15) / 72.0
            continue

        lhf = 1.25
        if isinstance(p.line_spacing, (int, float)) and p.line_spacing > 0:
            lhf = max(1.05, float(p.line_spacing) * 1.15)

        p_h, _, _ = estimate_text_capacity(
            text=p_text,
            font_size_pt=scaled_size,
            box_width_in=usable_w,
            box_height_in=usable_h,
            line_height_factor=lhf,
            font_name=eff_font,
            bold=eff_bold,
            use_font_metrics=use_font_metrics,
        )
        total_h += p_h

        if idx > first_non_empty and p.space_before is not None:
            total_h += (float(p.space_before) / EMU_PER_INCH) * scale_factor
        if idx < last_non_empty and p.space_after is not None:
            total_h += (float(p.space_after) / EMU_PER_INCH) * scale_factor

    return round(total_h, 4), round(usable_h, 4), round(max_font, 1)


def _find_best_font_scale(
    shape: Any,
    box: BoundingBox,
    theme_fonts: Dict[str, str],
    *,
    min_font_pt: float = 9.0,
    use_font_metrics: bool = True,
) -> Tuple[float, float]:
    """
    Binary-search the largest font scale factor in (0, 1] such that the text frame
    fits within its available height (targeting 98% fill for rounding headroom).

    Returns (best_scale, resulting_overflow_ratio).
    """
    _, avail_h, max_font = _estimate_text_frame_height(
        shape,
        box,
        theme_fonts,
        scale_factor=1.0,
        min_font_pt=min_font_pt,
        use_font_metrics=use_font_metrics,
    )
    target_h = avail_h * 0.98
    low = min_font_pt / max(min_font_pt, max_font) if max_font > 0 else 0.3
    high = 1.0
    best_scale = low

    for _ in range(14):
        mid = (low + high) / 2.0
        needed_h, _, _ = _estimate_text_frame_height(
            shape,
            box,
            theme_fonts,
            scale_factor=mid,
            min_font_pt=min_font_pt,
            use_font_metrics=use_font_metrics,
        )
        if needed_h <= target_h:
            best_scale = mid
            low = mid
        else:
            high = mid

    final_h, _, _ = _estimate_text_frame_height(
        shape,
        box,
        theme_fonts,
        scale_factor=best_scale,
        min_font_pt=min_font_pt,
        use_font_metrics=use_font_metrics,
    )
    ratio = final_h / max(1e-6, avail_h)
    return round(best_scale, 4), round(ratio, 3)


def _resolve_shape_background_rgb(
    shape_idx: int,
    shape: Any,
    box: BoundingBox,
    slide_shapes_with_boxes: List[Tuple[int, Any, BoundingBox]],
    slide_bg_rgb: Optional[Tuple[int, int, int]],
    theme_colors: Dict[str, str],
) -> Optional[Tuple[int, int, int]]:
    """
    Resolve the explicit solid background behind a shape:
    1. Shape's own solid fill (if solid; returns None if gradient/picture/pattern).
    2. Nearest enclosing shape behind it in z-order with a solid fill (e.g. card backdrop).
    3. Slide explicit background color.
    """
    try:
        own_fill_type = shape.fill.type
        if own_fill_type == MSO_FILL.SOLID:
            return _extract_solid_fill_rgb(shape.fill, theme_colors)
        if own_fill_type in (MSO_FILL.PICTURE, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED):
            return None
    except Exception:
        pass

    # Look backwards in z-order for a container/backdrop shape enclosing this shape
    for other_idx, other_shape, other_box in reversed(slide_shapes_with_boxes):
        if other_idx >= shape_idx:
            continue
        if not other_box.contains(box, tolerance=0.05):
            continue
        if getattr(other_shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
            return None
        try:
            other_fill_type = other_shape.fill.type
            if other_fill_type == MSO_FILL.SOLID:
                rgb = _extract_solid_fill_rgb(other_shape.fill, theme_colors)
                if rgb is not None:
                    return rgb
            elif other_fill_type in (MSO_FILL.PICTURE, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED):
                return None
        except Exception:
            continue

    return slide_bg_rgb


def _is_transparent_padding_graze(
    shape_a: Any,
    box_a: BoundingBox,
    shape_b: Any,
    box_b: BoundingBox,
    dx_overlap: float,
    dy_overlap: float,
    theme_fonts: Dict[str, str],
    use_font_metrics: bool,
) -> bool:
    """
    Detect benign vertical grazing (<= 0.08") where two transparent borderless text
    boxes slightly overlap only in the empty padding below the upper box's text.
    """
    if min(dx_overlap, dy_overlap) > 0.08:
        return False
    if dy_overlap > 0.08:
        return False

    for s in (shape_a, shape_b):
        if _shape_is_table(s) or _shape_is_chart(s):
            return False
        if getattr(s, "shape_type", None) in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP):
            return False
        if _shape_has_visible_fill(s) or _shape_has_visible_line(s):
            return False
        if not getattr(s, "has_text_frame", False):
            return False

    # Identify upper vs lower box
    if box_a.top <= box_b.top:
        upper_shape, upper_box, lower_box = shape_a, box_a, box_b
    else:
        upper_shape, upper_box, lower_box = shape_b, box_b, box_a

    m_top = (
        float(upper_shape.text_frame.margin_top) / EMU_PER_INCH
        if upper_shape.text_frame.margin_top is not None
        else 0.05
    )
    needed_h, _, _ = _estimate_text_frame_height(
        upper_shape, upper_box, theme_fonts, use_font_metrics=use_font_metrics
    )
    ink_bottom = upper_box.top + m_top + needed_h
    return ink_bottom <= lower_box.top - 0.01


def _compute_score_and_grade(
    ooxml_issues: List[LintIssue],
    slide_issues: List[LintIssue],
    style_issues: List[LintIssue],
) -> Tuple[int, str]:
    """Compute overall 0-100 health score and A-F letter grade."""
    all_issues = [*ooxml_issues, *slide_issues, *style_issues]

    # Fatal archive corruption (not a valid ZIP or missing mandatory OPC root parts)
    fatal_archive_codes = {
        "OOXML_INVALID_ZIP",
        "OOXML_CORRUPT_ZIP_ENTRY",
        "OOXML_MISSING_REQUIRED_PART",
    }
    if any(i.code in fatal_archive_codes for i in ooxml_issues):
        return 0, "F"

    score = 100

    # Category-capped minor warning penalties so polish warnings never obliterate a healthy deck
    margin_penalty = 0
    tiny_font_penalty = 0
    contrast_penalty = 0
    orphan_media_penalty = 0
    large_video_penalty = 0

    for issue in all_issues:
        code = issue.code
        if code in (
            "OOXML_INVALID_ZIP",
            "OOXML_CORRUPT_ZIP_ENTRY",
            "OOXML_MISSING_REQUIRED_PART",
            "OOXML_MALFORMED_XML",
            "OOXML_UNREADABLE_PART",
            "OOXML_LOAD_ERROR",
        ):
            score -= 30
        elif code == "OOXML_DANGLING_REL":
            score -= 15
        elif code == "SHAPE_COLLISION":
            score -= 10 if issue.severity == "error" else 2
        elif code == "OUT_OF_BOUNDS":
            score -= 10
        elif code == "TEXT_OVERFLOW":
            score -= 8
        elif code == "SAFE_MARGIN_BREACH":
            if margin_penalty < 10:
                score -= 2
                margin_penalty += 2
        elif code == "TOO_MANY_FONTS":
            score -= 6
        elif code == "TINY_FONT":
            if tiny_font_penalty < 12:
                score -= 3
                tiny_font_penalty += 3
        elif code == "LOW_CONTRAST":
            if contrast_penalty < 15:
                score -= 5
                contrast_penalty += 5
        elif code == "ORPHANED_MEDIA":
            if orphan_media_penalty < 10:
                score -= 3
                orphan_media_penalty += 3
        elif code == "LARGE_VIDEO":
            if large_video_penalty < 15:
                score -= 5
                large_video_penalty += 5
        elif issue.severity == "error":
            score -= 8
        elif issue.severity == "warning":
            score -= 3

    score = max(0, min(100, int(score)))
    if score >= 90:
        grade = "A"
    elif score >= 80:
        grade = "B"
    elif score >= 70:
        grade = "C"
    elif score >= 60:
        grade = "D"
    else:
        grade = "F"
    return score, grade


# ---------------------------------------------------------------------------
# Public API 1: lint_pptx_file
# ---------------------------------------------------------------------------


def lint_pptx_file(
    pptx_path: str,
    *,
    margin_in: float = 0.35,
    collision_tolerance_in: float = 0.02,
    min_font_pt: float = 10.0,
    max_font_families: int = 3,
    min_contrast_ratio: float = 4.5,
    use_font_metrics: bool = True,
) -> PptxLintReport:
    """
    Run universal OOXML integrity, slide geometry, text overflow, typography, and
    WCAG 2.1 accessibility checks on any `.pptx` presentation file.
    """
    abs_path = os.path.abspath(pptx_path)
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"PPTX file not found: {abs_path}")

    ooxml_issues, can_open, theme_colors, theme_fonts, media_summary = _audit_ooxml_package(
        abs_path
    )
    slide_issues: List[LintIssue] = []
    style_issues: List[LintIssue] = []

    slide_count = 0
    slide_w_in = 0.0
    slide_h_in = 0.0
    font_families_map: Dict[str, str] = {}

    if can_open:
        try:
            prs = open_presentation(abs_path)
        except Exception as exc:
            ooxml_issues.append(
                LintIssue(
                    code="OOXML_LOAD_ERROR",
                    severity="error",
                    category="ooxml",
                    message=f"Presentation could not be loaded by python-pptx: {exc}",
                    details={"error": str(exc)},
                    hint="Inspect the OOXML integrity errors above and repair the package.",
                )
            )
            prs = None

        if prs is not None:
            slide_count = len(prs.slides)
            slide_w_in = round(float(prs.slide_width) / EMU_PER_INCH, 4)
            slide_h_in = round(float(prs.slide_height) / EMU_PER_INCH, 4)
            slide_area = max(1e-6, slide_w_in * slide_h_in)

            for s_idx, slide in enumerate(prs.slides, start=1):
                slide_bg_rgb = _resolve_slide_background_rgb(slide, theme_colors)
                shapes_with_boxes: List[Tuple[int, Any, BoundingBox]] = []

                for sh_pos, shape in enumerate(slide.shapes):
                    box = _get_shape_bbox(shape)
                    if box is not None:
                        shapes_with_boxes.append((sh_pos, shape, box))

                # 1. Collision-eligible top-level shapes
                collision_candidates = [
                    (shape, box)
                    for _pos, shape, box in shapes_with_boxes
                    if _is_content_shape_for_collision(shape, box, slide_area)
                ]

                num_cand = len(collision_candidates)
                for i in range(num_cand):
                    shape_a, box_a = collision_candidates[i]
                    for j in range(i + 1, num_cand):
                        shape_b, box_b = collision_candidates[j]
                        if not box_a.intersects(box_b, tolerance=collision_tolerance_in):
                            continue
                        inter = box_a.intersection_box(box_b)
                        if inter is None:
                            continue
                        overlap_area = round(inter.area, 4)
                        iou = round(box_a.iou(box_b), 4)
                        is_graze = _is_transparent_padding_graze(
                            shape_a,
                            box_a,
                            shape_b,
                            box_b,
                            inter.width,
                            inter.height,
                            theme_fonts,
                            use_font_metrics,
                        )
                        severity = "warning" if is_graze else "error"
                        slide_issues.append(
                            LintIssue(
                                code="SHAPE_COLLISION",
                                severity=severity,
                                category="geometry",
                                slide_index=s_idx,
                                shape_id=int(shape_a.shape_id),
                                shape_name=str(shape_a.name),
                                message=(
                                    f"Slide {s_idx}: '{shape_a.name}' (id={shape_a.shape_id}) "
                                    f"overlaps '{shape_b.name}' (id={shape_b.shape_id}) "
                                    f"(overlap={overlap_area:.3f} sq in, IoU={iou:.3f})."
                                ),
                                details={
                                    "shape_a_id": int(shape_a.shape_id),
                                    "shape_a_name": str(shape_a.name),
                                    "shape_a_box": box_a.to_dict(),
                                    "shape_b_id": int(shape_b.shape_id),
                                    "shape_b_name": str(shape_b.name),
                                    "shape_b_box": box_b.to_dict(),
                                    "overlap_area_sq_in": overlap_area,
                                    "iou": iou,
                                    "overlap_width_in": round(inter.width, 4),
                                    "overlap_height_in": round(inter.height, 4),
                                },
                                hint="Reposition or resize one of the colliding shapes.",
                            )
                        )

                # 2. Out-of-bounds, safe margins, text overflow, typography & WCAG contrast
                for sh_pos, shape, box in shapes_with_boxes:
                    is_content = _is_content_shape_for_collision(shape, box, slide_area)
                    full_bleed = _is_full_bleed(box, slide_area)
                    ph_type = _get_placeholder_type(shape)

                    # Skip empty unstyled placeholders from bounds/margin noise
                    has_visual = (
                        is_content
                        or _shape_has_visible_fill(shape)
                        or _shape_has_visible_line(shape)
                    )
                    if has_visual:
                        oob_edges: List[str] = []
                        if box.left < -BOUNDS_EPSILON_IN:
                            oob_edges.append("LEFT")
                        if box.top < -BOUNDS_EPSILON_IN:
                            oob_edges.append("TOP")
                        if box.right > slide_w_in + BOUNDS_EPSILON_IN:
                            oob_edges.append("RIGHT")
                        if box.bottom > slide_h_in + BOUNDS_EPSILON_IN:
                            oob_edges.append("BOTTOM")

                        if oob_edges:
                            slide_issues.append(
                                LintIssue(
                                    code="OUT_OF_BOUNDS",
                                    severity="error",
                                    category="geometry",
                                    slide_index=s_idx,
                                    shape_id=int(shape.shape_id),
                                    shape_name=str(shape.name),
                                    message=(
                                        f"Slide {s_idx}: '{shape.name}' (id={shape.shape_id}) "
                                        f"protrudes outside slide boundary ({', '.join(oob_edges)})."
                                    ),
                                    details={
                                        "edges": oob_edges,
                                        "box": box.to_dict(),
                                        "slide_width_in": slide_w_in,
                                        "slide_height_in": slide_h_in,
                                    },
                                    hint=(
                                        "Run `fix_pptx_file(..., fix_bounds=True)` or clamp "
                                        "coordinates inside slide dimensions."
                                    ),
                                )
                            )
                        elif (
                            is_content
                            and not full_bleed
                            and margin_in > 0
                            and ph_type not in _EDGE_PLACEHOLDER_TYPES
                        ):
                            margin_edges: List[str] = []
                            if box.left < margin_in - BOUNDS_EPSILON_IN:
                                margin_edges.append("LEFT")
                            if box.top < margin_in - BOUNDS_EPSILON_IN:
                                margin_edges.append("TOP")
                            if box.right > (slide_w_in - margin_in) + BOUNDS_EPSILON_IN:
                                margin_edges.append("RIGHT")
                            if box.bottom > (slide_h_in - margin_in) + BOUNDS_EPSILON_IN:
                                margin_edges.append("BOTTOM")

                            if margin_edges:
                                slide_issues.append(
                                    LintIssue(
                                        code="SAFE_MARGIN_BREACH",
                                        severity="warning",
                                        category="geometry",
                                        slide_index=s_idx,
                                        shape_id=int(shape.shape_id),
                                        shape_name=str(shape.name),
                                        message=(
                                            f"Slide {s_idx}: '{shape.name}' encroaches on the "
                                            f"{margin_in:.2f}\" safe margin "
                                            f"({', '.join(margin_edges)})."
                                        ),
                                        details={
                                            "edges": margin_edges,
                                            "margin_in": margin_in,
                                            "box": box.to_dict(),
                                        },
                                        hint=(
                                            f"Keep content shapes at least {margin_in:.2f}\" "
                                            "inside slide edges."
                                        ),
                                    )
                                )

                    # 3. Text overflow, typography & WCAG contrast for text frames
                    if getattr(shape, "has_text_frame", False) and not _shape_is_table(shape):
                        full_text = shape.text_frame.text.strip()
                        if full_text:
                            needed_h, avail_h, max_font = _estimate_text_frame_height(
                                shape,
                                box,
                                theme_fonts,
                                use_font_metrics=use_font_metrics,
                            )
                            overflow_ratio = needed_h / max(1e-6, avail_h)
                            if overflow_ratio > OVERFLOW_TOLERANCE_RATIO:
                                best_scale, _ = _find_best_font_scale(
                                    shape,
                                    box,
                                    theme_fonts,
                                    min_font_pt=min(min_font_pt, 9.0),
                                    use_font_metrics=use_font_metrics,
                                )
                                suggested_max_pt = round(
                                    max(7.0, math.floor(max_font * best_scale * 2.0) / 2.0),
                                    1,
                                )
                                slide_issues.append(
                                    LintIssue(
                                        code="TEXT_OVERFLOW",
                                        severity="error",
                                        category="geometry",
                                        slide_index=s_idx,
                                        shape_id=int(shape.shape_id),
                                        shape_name=str(shape.name),
                                        message=(
                                            f"Slide {s_idx}: '{shape.name}' text overflows box "
                                            f"(needed {needed_h:.2f}\" > available {avail_h:.2f}\", "
                                            f"ratio={overflow_ratio:.2f}x)."
                                        ),
                                        details={
                                            "text_length": len(full_text),
                                            "effective_font_size_pt": max_font,
                                            "available_height_in": avail_h,
                                            "estimated_needed_height_in": needed_h,
                                            "overflow_ratio": round(overflow_ratio, 3),
                                            "suggested_scale": best_scale,
                                            "suggested_max_font_pt": suggested_max_pt,
                                            "used_font_metrics": use_font_metrics,
                                        },
                                        hint=(
                                            "Run `fix_pptx_file(..., fix_overflow=True)` or "
                                            f"reduce font size to ~{suggested_max_pt:.1f}pt."
                                        ),
                                    )
                                )

                            bg_rgb = _resolve_shape_background_rgb(
                                sh_pos,
                                shape,
                                box,
                                shapes_with_boxes,
                                slide_bg_rgb,
                                theme_colors,
                            )
                            _inspect_text_frame_styles(
                                text_frame=shape.text_frame,
                                slide_idx=s_idx,
                                shape_id=int(shape.shape_id),
                                shape_name=str(shape.name),
                                bg_rgb=bg_rgb,
                                theme_fonts=theme_fonts,
                                font_families_map=font_families_map,
                                min_font_pt=min_font_pt,
                                min_contrast_ratio=min_contrast_ratio,
                                style_issues=style_issues,
                            )

                    # 4. Table typography & cell contrast
                    if _shape_is_table(shape):
                        _inspect_table_styles(
                            table=shape.table,
                            slide_idx=s_idx,
                            shape_id=int(shape.shape_id),
                            shape_name=str(shape.name),
                            slide_bg_rgb=slide_bg_rgb,
                            theme_colors=theme_colors,
                            theme_fonts=theme_fonts,
                            font_families_map=font_families_map,
                            min_font_pt=min_font_pt,
                            min_contrast_ratio=min_contrast_ratio,
                            style_issues=style_issues,
                        )

            # 5. Deck-wide font family count check
            distinct_fonts = sorted(font_families_map.values())
            if len(distinct_fonts) > max_font_families:
                style_issues.append(
                    LintIssue(
                        code="TOO_MANY_FONTS",
                        severity="warning",
                        category="typography",
                        message=(
                            f"Presentation uses {len(distinct_fonts)} distinct font families "
                            f"({', '.join(distinct_fonts)}), exceeding limit of "
                            f"{max_font_families}."
                        ),
                        details={
                            "font_families": distinct_fonts,
                            "count": len(distinct_fonts),
                            "max_font_families": max_font_families,
                        },
                        hint=(
                            f"Standardize typography to at most {max_font_families} cohesive "
                            "font families (e.g., 1 heading font + 1 body font)."
                        ),
                    )
                )

    all_issues = [*ooxml_issues, *slide_issues, *style_issues]
    error_count = sum(1 for i in all_issues if i.severity == "error")
    warning_count = sum(1 for i in all_issues if i.severity == "warning")
    info_count = sum(1 for i in all_issues if i.severity == "info")
    score, grade = _compute_score_and_grade(ooxml_issues, slide_issues, style_issues)
    is_valid = error_count == 0

    issue_counts_by_code: Dict[str, int] = {}
    for issue in all_issues:
        issue_counts_by_code[issue.code] = issue_counts_by_code.get(issue.code, 0) + 1

    summary: Dict[str, Any] = {
        "status": "PASS" if is_valid else "FAIL",
        "total_issues": len(all_issues),
        "error_count": error_count,
        "warning_count": warning_count,
        "info_count": info_count,
        "score": score,
        "grade": grade,
        "font_families": sorted(font_families_map.values()),
        "issue_counts_by_code": issue_counts_by_code,
        "media_summary": media_summary,
    }

    return PptxLintReport(
        file_path=abs_path,
        score=score,
        grade=grade,
        is_valid=is_valid,
        error_count=error_count,
        warning_count=warning_count,
        info_count=info_count,
        slide_count=slide_count,
        slide_width_in=slide_w_in,
        slide_height_in=slide_h_in,
        ooxml_issues=ooxml_issues,
        slide_issues=slide_issues,
        style_issues=style_issues,
        summary=summary,
    )


def _inspect_text_frame_styles(
    *,
    text_frame: Any,
    slide_idx: int,
    shape_id: int,
    shape_name: str,
    bg_rgb: Optional[Tuple[int, int, int]],
    theme_fonts: Dict[str, str],
    font_families_map: Dict[str, str],
    min_font_pt: float,
    min_contrast_ratio: float,
    style_issues: List[LintIssue],
) -> None:
    """Audit font families, minimum font sizes, and WCAG contrast for a text frame."""
    smallest_pt: Optional[float] = None
    smallest_sample = ""

    worst_contrast: Optional[Tuple[float, Tuple[int, int, int], str]] = None

    for p in text_frame.paragraphs:
        if not p.text.strip():
            continue

        p_font_name = _normalize_font_name(p.font.name, theme_fonts)
        if p_font_name:
            font_families_map.setdefault(p_font_name.lower(), p_font_name)

        p_size = float(p.font.size.pt) if p.font.size is not None else None
        p_color = _extract_font_color_rgb(p.font)

        runs = [r for r in p.runs if (r.text or "").strip()]
        if runs:
            for r in runs:
                r_text = r.text.strip()
                r_font = _normalize_font_name(r.font.name, theme_fonts)
                if r_font:
                    font_families_map.setdefault(r_font.lower(), r_font)

                r_size = float(r.font.size.pt) if r.font.size is not None else p_size
                if r_size is not None and r_size < min_font_pt:
                    if smallest_pt is None or r_size < smallest_pt:
                        smallest_pt = r_size
                        smallest_sample = r_text[:60]

                fg_rgb = _extract_font_color_rgb(r.font) or p_color
                if fg_rgb is not None and bg_rgb is not None:
                    ratio = wcag_contrast_ratio(fg_rgb, bg_rgb)
                    if ratio < min_contrast_ratio:
                        if worst_contrast is None or ratio < worst_contrast[0]:
                            worst_contrast = (ratio, fg_rgb, r_text[:60])
        else:
            p_text = p.text.strip()
            if p_size is not None and p_size < min_font_pt:
                if smallest_pt is None or p_size < smallest_pt:
                    smallest_pt = p_size
                    smallest_sample = p_text[:60]

            if p_color is not None and bg_rgb is not None:
                ratio = wcag_contrast_ratio(p_color, bg_rgb)
                if ratio < min_contrast_ratio:
                    if worst_contrast is None or ratio < worst_contrast[0]:
                        worst_contrast = (ratio, p_color, p_text[:60])

    if smallest_pt is not None:
        style_issues.append(
            LintIssue(
                code="TINY_FONT",
                severity="warning",
                category="typography",
                slide_index=slide_idx,
                shape_id=shape_id,
                shape_name=shape_name,
                message=(
                    f"Slide {slide_idx}: '{shape_name}' has small text "
                    f"({smallest_pt:.1f}pt < {min_font_pt:.1f}pt minimum)."
                ),
                details={
                    "min_font_pt": round(smallest_pt, 1),
                    "threshold_pt": min_font_pt,
                    "sample_text": smallest_sample,
                },
                hint=f"Increase body font size to at least {min_font_pt:.0f}pt.",
            )
        )

    if worst_contrast is not None and bg_rgb is not None:
        ratio, fg_rgb, sample = worst_contrast
        fg_hex = _rgb_to_hex(fg_rgb)
        bg_hex = _rgb_to_hex(bg_rgb)
        style_issues.append(
            LintIssue(
                code="LOW_CONTRAST",
                severity="warning",
                category="accessibility",
                slide_index=slide_idx,
                shape_id=shape_id,
                shape_name=shape_name,
                message=(
                    f"Slide {slide_idx}: '{shape_name}' has low WCAG 2.1 contrast "
                    f"{ratio:.2f}:1 (< {min_contrast_ratio:.1f}:1) for {fg_hex} on {bg_hex}."
                ),
                details={
                    "contrast_ratio": round(ratio, 2),
                    "min_contrast_ratio": min_contrast_ratio,
                    "text_color": fg_hex,
                    "background_color": bg_hex,
                    "sample_text": sample,
                },
                hint=(
                    f"Adjust text ({fg_hex}) or background ({bg_hex}) color to achieve at "
                    f"least {min_contrast_ratio:.1f}:1 WCAG contrast."
                ),
            )
        )


def _inspect_table_styles(
    *,
    table: Any,
    slide_idx: int,
    shape_id: int,
    shape_name: str,
    slide_bg_rgb: Optional[Tuple[int, int, int]],
    theme_colors: Dict[str, str],
    theme_fonts: Dict[str, str],
    font_families_map: Dict[str, str],
    min_font_pt: float,
    min_contrast_ratio: float,
    style_issues: List[LintIssue],
) -> None:
    """Audit table cell font families, tiny fonts, and WCAG contrast (deduplicated per table)."""
    smallest_pt: Optional[float] = None
    smallest_sample = ""
    worst_contrast: Optional[Tuple[float, Tuple[int, int, int], Tuple[int, int, int], str]] = None

    for row in table.rows:
        for cell in row.cells:
            cell_text = cell.text.strip()
            if not cell_text:
                continue
            cell_bg = _extract_solid_fill_rgb(cell.fill, theme_colors) or slide_bg_rgb

            for p in cell.text_frame.paragraphs:
                if not p.text.strip():
                    continue
                p_font = _normalize_font_name(p.font.name, theme_fonts)
                if p_font:
                    font_families_map.setdefault(p_font.lower(), p_font)
                p_size = float(p.font.size.pt) if p.font.size is not None else None
                p_color = _extract_font_color_rgb(p.font)

                runs = [r for r in p.runs if (r.text or "").strip()]
                if runs:
                    for r in runs:
                        r_font = _normalize_font_name(r.font.name, theme_fonts)
                        if r_font:
                            font_families_map.setdefault(r_font.lower(), r_font)
                        r_size = float(r.font.size.pt) if r.font.size is not None else p_size
                        if r_size is not None and r_size < min_font_pt:
                            if smallest_pt is None or r_size < smallest_pt:
                                smallest_pt = r_size
                                smallest_sample = r.text.strip()[:60]
                        fg_rgb = _extract_font_color_rgb(r.font) or p_color
                        if fg_rgb is not None and cell_bg is not None:
                            ratio = wcag_contrast_ratio(fg_rgb, cell_bg)
                            if ratio < min_contrast_ratio:
                                if worst_contrast is None or ratio < worst_contrast[0]:
                                    worst_contrast = (ratio, fg_rgb, cell_bg, r.text.strip()[:60])
                else:
                    if p_size is not None and p_size < min_font_pt:
                        if smallest_pt is None or p_size < smallest_pt:
                            smallest_pt = p_size
                            smallest_sample = p.text.strip()[:60]
                    if p_color is not None and cell_bg is not None:
                        ratio = wcag_contrast_ratio(p_color, cell_bg)
                        if ratio < min_contrast_ratio:
                            if worst_contrast is None or ratio < worst_contrast[0]:
                                worst_contrast = (ratio, p_color, cell_bg, p.text.strip()[:60])

    if smallest_pt is not None:
        style_issues.append(
            LintIssue(
                code="TINY_FONT",
                severity="warning",
                category="typography",
                slide_index=slide_idx,
                shape_id=shape_id,
                shape_name=shape_name,
                message=(
                    f"Slide {slide_idx}: table '{shape_name}' has small text "
                    f"({smallest_pt:.1f}pt < {min_font_pt:.1f}pt minimum)."
                ),
                details={
                    "min_font_pt": round(smallest_pt, 1),
                    "threshold_pt": min_font_pt,
                    "sample_text": smallest_sample,
                },
                hint=f"Increase table text size to at least {min_font_pt:.0f}pt.",
            )
        )

    if worst_contrast is not None:
        ratio, fg_rgb, bg_rgb, sample = worst_contrast
        fg_hex = _rgb_to_hex(fg_rgb)
        bg_hex = _rgb_to_hex(bg_rgb)
        style_issues.append(
            LintIssue(
                code="LOW_CONTRAST",
                severity="warning",
                category="accessibility",
                slide_index=slide_idx,
                shape_id=shape_id,
                shape_name=shape_name,
                message=(
                    f"Slide {slide_idx}: table '{shape_name}' has low WCAG 2.1 contrast "
                    f"{ratio:.2f}:1 (< {min_contrast_ratio:.1f}:1) for {fg_hex} on {bg_hex}."
                ),
                details={
                    "contrast_ratio": round(ratio, 2),
                    "min_contrast_ratio": min_contrast_ratio,
                    "text_color": fg_hex,
                    "background_color": bg_hex,
                    "sample_text": sample,
                },
                hint="Improve table cell foreground/background contrast.",
            )
        )


# ---------------------------------------------------------------------------
# Public API 2: inspect_pptx_file
# ---------------------------------------------------------------------------


def _format_aspect_ratio(width_in: float, height_in: float) -> str:
    if height_in <= 0:
        return "unknown"
    ratio = width_in / height_in
    if abs(ratio - (16.0 / 9.0)) < 0.03:
        return "16:9"
    if abs(ratio - (4.0 / 3.0)) < 0.03:
        return "4:3"
    if abs(ratio - (16.0 / 10.0)) < 0.03:
        return "16:10"
    return f"{ratio:.2f}:1"


def _extract_shape_fonts_and_sizes(
    shape: Any, theme_fonts: Dict[str, str]
) -> Tuple[List[str], List[float]]:
    fonts: Dict[str, str] = {}
    sizes: Set[float] = set()

    def _collect_tf(tf: Any) -> None:
        for p in tf.paragraphs:
            pf = _normalize_font_name(p.font.name, theme_fonts)
            if pf:
                fonts.setdefault(pf.lower(), pf)
            if p.font.size is not None:
                sizes.add(round(float(p.font.size.pt), 1))
            for r in p.runs:
                rf = _normalize_font_name(r.font.name, theme_fonts)
                if rf:
                    fonts.setdefault(rf.lower(), rf)
                if r.font.size is not None:
                    sizes.add(round(float(r.font.size.pt), 1))

    if getattr(shape, "has_text_frame", False) and not _shape_is_table(shape):
        _collect_tf(shape.text_frame)
    elif _shape_is_table(shape):
        for row in shape.table.rows:
            for cell in row.cells:
                _collect_tf(cell.text_frame)

    return sorted(fonts.values()), sorted(sizes)


def _extract_slide_title(slide: Any, shapes_info: List[ShapeInfo], slide_h_in: float) -> str:
    try:
        title_shape = slide.shapes.title
        if title_shape is not None and title_shape.has_text_frame:
            t = title_shape.text_frame.text.strip()
            if t:
                return t
    except Exception:
        pass

    # Fallback for blank-layout decks: largest font text shape in upper 35% of slide
    upper_candidates = [
        s
        for s in shapes_info
        if s.text
        and not s.has_table
        and not s.has_chart
        and s.top <= slide_h_in * 0.35
    ]
    if upper_candidates:
        upper_candidates.sort(
            key=lambda s: (max(s.font_sizes_pt) if s.font_sizes_pt else 0.0, -s.top),
            reverse=True,
        )
        first_line = upper_candidates[0].text.splitlines()[0].strip()
        if first_line:
            return first_line
    return ""


def inspect_pptx_file(pptx_path: str) -> PptxInspectionReport:
    """
    Perform deep structured JSON-ready extraction of any `.pptx` presentation:
    dimensions, layouts/masters, slides, shape trees, tables, charts, speaker notes,
    detected fonts, theme/accent colors, and media inventory.
    """
    abs_path = os.path.abspath(pptx_path)
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"PPTX file not found: {abs_path}")

    file_size = os.path.getsize(abs_path)
    theme_colors: Dict[str, str] = {}
    theme_fonts: Dict[str, str] = {}
    with zipfile.ZipFile(abs_path, "r") as z:
        theme_colors, theme_fonts = _extract_theme_info_from_zip(z)

    try:
        media_summary = inventory_template_media(abs_path).to_dict()
    except Exception:
        media_summary = {}

    potx_flag = is_potx_archive(abs_path)
    prs = open_presentation(abs_path)
    slide_w_in = round(float(prs.slide_width) / EMU_PER_INCH, 4)
    slide_h_in = round(float(prs.slide_height) / EMU_PER_INCH, 4)
    aspect_ratio = _format_aspect_ratio(slide_w_in, slide_h_in)

    cp = prs.core_properties
    core_properties: Dict[str, Optional[str]] = {
        "title": cp.title or None,
        "author": cp.author or None,
        "subject": cp.subject or None,
        "created": cp.created.isoformat() if cp.created else None,
        "modified": cp.modified.isoformat() if cp.modified else None,
    }

    slide_masters: List[Dict[str, Any]] = []
    for m_idx, master in enumerate(prs.slide_masters):
        layouts_list = []
        for l_idx, layout in enumerate(master.slide_layouts):
            phs = extract_layout_placeholders(layout)
            layouts_list.append(
                {
                    "index": l_idx,
                    "name": getattr(layout, "name", None) or f"Layout {l_idx + 1}",
                    "placeholder_count": len(phs),
                    "placeholders": phs,
                }
            )
        slide_masters.append(
            {
                "index": m_idx,
                "name": getattr(master, "name", None) or f"Master {m_idx + 1}",
                "layout_count": len(layouts_list),
                "layouts": layouts_list,
            }
        )

    deck_fonts_map: Dict[str, str] = {}
    slides_inspections: List[SlideInspection] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        shapes_info: List[ShapeInfo] = []
        for shape in slide.shapes:
            box = _get_shape_bbox(shape)
            left_in = round(box.left, 3) if box else 0.0
            top_in = round(box.top, 3) if box else 0.0
            width_in = round(box.width, 3) if box else 0.0
            height_in = round(box.height, 3) if box else 0.0

            try:
                stype = shape.shape_type
                stype_name = stype.name if hasattr(stype, "name") else str(stype)
            except Exception:
                stype_name = "UNKNOWN"

            text_val = ""
            if getattr(shape, "has_text_frame", False) and not _shape_is_table(shape):
                text_val = shape.text_frame.text.strip()

            has_table = _shape_is_table(shape)
            table_rows = 0
            table_cols = 0
            table_preview: List[List[str]] = []
            if has_table:
                tbl = shape.table
                table_rows = len(tbl.rows)
                table_cols = len(tbl.columns)
                for r_idx in range(min(table_rows, 5)):
                    row_cells: List[str] = []
                    for c_idx in range(min(table_cols, 10)):
                        row_cells.append(tbl.cell(r_idx, c_idx).text.strip()[:80])
                    table_preview.append(row_cells)

            has_chart = _shape_is_chart(shape)
            chart_type: Optional[str] = None
            if has_chart:
                try:
                    ct = shape.chart.chart_type
                    chart_type = ct.name if hasattr(ct, "name") else str(ct)
                except Exception:
                    chart_type = "UNKNOWN"

            placeholder_idx: Optional[int] = None
            try:
                if shape.is_placeholder:
                    placeholder_idx = int(shape.placeholder_format.idx)
            except Exception:
                placeholder_idx = None

            sh_fonts, sh_sizes = _extract_shape_fonts_and_sizes(shape, theme_fonts)
            for fn in sh_fonts:
                deck_fonts_map.setdefault(fn.lower(), fn)

            shapes_info.append(
                ShapeInfo(
                    id=int(shape.shape_id),
                    name=str(shape.name),
                    shape_type=stype_name,
                    left=left_in,
                    top=top_in,
                    width=width_in,
                    height=height_in,
                    text=text_val,
                    has_table=has_table,
                    table_rows=table_rows,
                    table_cols=table_cols,
                    table_preview=table_preview,
                    has_chart=has_chart,
                    chart_type=chart_type,
                    placeholder_idx=placeholder_idx,
                    font_families=sh_fonts,
                    font_sizes_pt=sh_sizes,
                )
            )

        notes_text = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
                notes_text = slide.notes_slide.notes_text_frame.text.strip()
        except Exception:
            notes_text = ""

        layout_name = getattr(getattr(slide, "slide_layout", None), "name", None) or ""
        slide_title = _extract_slide_title(slide, shapes_info, slide_h_in)

        slides_inspections.append(
            SlideInspection(
                slide_index=s_idx,
                slide_id=int(getattr(slide, "slide_id", s_idx)),
                layout_name=layout_name,
                title=slide_title,
                notes=notes_text,
                shape_count=len(shapes_info),
                shapes=shapes_info,
            )
        )

    accent_colors = [theme_colors[k] for k in _ACCENT_COLOR_KEYS if k in theme_colors]
    template_tags = scan_template_tags_in_presentation(prs)

    return PptxInspectionReport(
        file_path=abs_path,
        file_size_bytes=file_size,
        slide_width_in=slide_w_in,
        slide_height_in=slide_h_in,
        aspect_ratio=aspect_ratio,
        slide_count=len(slides_inspections),
        core_properties=core_properties,
        slide_masters=slide_masters,
        slides=slides_inspections,
        font_families=sorted(deck_fonts_map.values()),
        theme_colors=theme_colors,
        theme_fonts=theme_fonts,
        accent_colors=accent_colors,
        media_summary=media_summary,
        is_potx=potx_flag,
        template_tags=template_tags,
    )


# ---------------------------------------------------------------------------
# Public API 3: fix_pptx_file
# ---------------------------------------------------------------------------


def _clamp_box_inside_slide(
    box: BoundingBox,
    slide_w: float,
    slide_h: float,
    pad: float = 0.35,
) -> BoundingBox:
    """
    Clamp an out-of-bounds bounding box cleanly back inside [0, slide_w] x [0, slide_h],
    using safe-margin padding when room permits.
    """
    new_left = box.left
    new_top = box.top
    new_w = box.width
    new_h = box.height

    eff_pad_x = pad if slide_w > 2 * pad + 1.0 else 0.0
    eff_pad_y = pad if slide_h > 2 * pad + 1.0 else 0.0

    # Horizontal clamping
    if new_w > slide_w:
        new_w = max(0.5, slide_w - 2 * eff_pad_x)
        new_left = eff_pad_x
    else:
        if new_left < 0.0:
            new_left = eff_pad_x if (eff_pad_x + new_w <= slide_w) else 0.0
        if new_left + new_w > slide_w:
            # Prefer shifting back if box fits cleanly; otherwise shrink width
            shifted_left = slide_w - eff_pad_x - new_w
            if shifted_left >= eff_pad_x:
                new_left = shifted_left
            else:
                new_left = max(0.0, min(new_left, slide_w - 0.5))
                new_w = max(0.5, slide_w - new_left)

    # Vertical clamping
    if new_h > slide_h:
        new_h = max(0.3, slide_h - 2 * eff_pad_y)
        new_top = eff_pad_y
    else:
        if new_top < 0.0:
            new_top = eff_pad_y if (eff_pad_y + new_h <= slide_h) else 0.0
        if new_top + new_h > slide_h:
            shifted_top = slide_h - eff_pad_y - new_h
            if shifted_top >= eff_pad_y:
                new_top = shifted_top
            else:
                new_top = max(0.0, min(new_top, slide_h - 0.3))
                new_h = max(0.3, slide_h - new_top)

    return BoundingBox(
        left=round(new_left, 4),
        top=round(new_top, 4),
        width=round(new_w, 4),
        height=round(new_h, 4),
    )


def fix_pptx_file(
    source_pptx: str,
    output_pptx: str,
    *,
    fix_overflow: bool = True,
    fix_bounds: bool = True,
    min_font_pt: float = 9.0,
) -> Dict[str, Any]:
    """
    Directly repair common geometry and text-overflow defects on an existing `.pptx`
    file and write the repaired deck to `output_pptx`.

    Repairs performed:
      - `fix_bounds`: Clamps shapes protruding outside slide boundaries safely back
        inside the slide canvas.
      - `fix_overflow`: Enables `word_wrap = True` and scales down overflowing text
        frame font sizes using Pillow font metrics (clamped to `>= min_font_pt`).
    """
    abs_source = os.path.abspath(source_pptx)
    if not os.path.exists(abs_source):
        raise FileNotFoundError(f"PPTX file not found: {abs_source}")

    abs_output = os.path.abspath(output_pptx)
    out_dir = os.path.dirname(abs_output)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    before_report = lint_pptx_file(abs_source)

    theme_fonts: Dict[str, str] = {}
    with zipfile.ZipFile(abs_source, "r") as z:
        _colors, theme_fonts = _extract_theme_info_from_zip(z)

    prs = open_presentation(abs_source)
    slide_w_in = float(prs.slide_width) / EMU_PER_INCH
    slide_h_in = float(prs.slide_height) / EMU_PER_INCH

    fixes_applied: List[Dict[str, Any]] = []

    for s_idx, slide in enumerate(prs.slides, start=1):
        # Pass 1: Clamp out-of-bounds shapes
        if fix_bounds:
            for shape in slide.shapes:
                box = _get_shape_bbox(shape)
                if box is None:
                    continue
                is_oob = (
                    box.left < -BOUNDS_EPSILON_IN
                    or box.top < -BOUNDS_EPSILON_IN
                    or box.right > slide_w_in + BOUNDS_EPSILON_IN
                    or box.bottom > slide_h_in + BOUNDS_EPSILON_IN
                )
                if not is_oob:
                    continue

                full_bleed_bg = (
                    _is_full_bleed(box, max(1e-6, slide_w_in * slide_h_in))
                    and not _shape_has_text(shape)
                )
                clamped = _clamp_box_inside_slide(
                    box,
                    slide_w_in,
                    slide_h_in,
                    pad=0.0 if full_bleed_bg else 0.35,
                )
                try:
                    shape.left = int(round(clamped.left * EMU_PER_INCH))
                    shape.top = int(round(clamped.top * EMU_PER_INCH))
                    shape.width = int(round(clamped.width * EMU_PER_INCH))
                    shape.height = int(round(clamped.height * EMU_PER_INCH))
                except Exception:
                    continue

                fixes_applied.append(
                    {
                        "type": "clamp_bounds",
                        "slide_index": s_idx,
                        "shape_id": int(shape.shape_id),
                        "shape_name": str(shape.name),
                        "before": box.to_dict(),
                        "after": clamped.to_dict(),
                    }
                )

        # Pass 2: Scale down overflowing text frames & enforce word_wrap
        if fix_overflow:
            for shape in slide.shapes:
                if not getattr(shape, "has_text_frame", False) or _shape_is_table(shape):
                    continue
                if not shape.text_frame.text.strip():
                    continue
                box = _get_shape_bbox(shape)
                if box is None:
                    continue

                needed_h, avail_h, _max_font = _estimate_text_frame_height(
                    shape, box, theme_fonts, use_font_metrics=True
                )
                before_ratio = needed_h / max(1e-6, avail_h)
                if before_ratio <= OVERFLOW_TOLERANCE_RATIO:
                    continue

                best_scale, _ = _find_best_font_scale(
                    shape,
                    box,
                    theme_fonts,
                    min_font_pt=min_font_pt,
                    use_font_metrics=True,
                )

                tf = shape.text_frame
                tf.word_wrap = True
                min_applied_pt: Optional[float] = None

                for p in tf.paragraphs:
                    eff_p_pt, _, _ = _paragraph_effective_style(p, shape, theme_fonts)
                    new_p_pt = max(
                        min_font_pt,
                        math.floor(eff_p_pt * best_scale * 2.0) / 2.0,
                    )
                    p.font.size = Pt(new_p_pt)
                    min_applied_pt = (
                        new_p_pt if min_applied_pt is None else min(min_applied_pt, new_p_pt)
                    )

                    for run in p.runs:
                        if not (run.text or ""):
                            continue
                        run_pt = float(run.font.size.pt) if run.font.size is not None else eff_p_pt
                        new_run_pt = max(
                            min_font_pt,
                            math.floor(run_pt * best_scale * 2.0) / 2.0,
                        )
                        run.font.size = Pt(new_run_pt)
                        min_applied_pt = min(min_applied_pt, new_run_pt)

                    if p.space_before is not None:
                        p.space_before = int(round(float(p.space_before) * best_scale))
                    if p.space_after is not None:
                        p.space_after = int(round(float(p.space_after) * best_scale))

                after_h, after_avail_h, _ = _estimate_text_frame_height(
                    shape, box, theme_fonts, use_font_metrics=True
                )
                after_ratio = after_h / max(1e-6, after_avail_h)

                fixes_applied.append(
                    {
                        "type": "scale_overflow_text",
                        "slide_index": s_idx,
                        "shape_id": int(shape.shape_id),
                        "shape_name": str(shape.name),
                        "scale_factor": round(best_scale, 3),
                        "before_overflow_ratio": round(before_ratio, 3),
                        "after_overflow_ratio": round(after_ratio, 3),
                        "min_applied_font_pt": round(min_applied_pt or min_font_pt, 1),
                    }
                )

    prs.save(abs_output)
    after_report = lint_pptx_file(abs_output)

    return {
        "source_path": abs_source,
        "output_path": abs_output,
        "fixes_applied": fixes_applied,
        "fixes_count": len(fixes_applied),
        "before_score": before_report.score,
        "after_score": after_report.score,
        "before_grade": before_report.grade,
        "after_grade": after_report.grade,
        "before_issues": len(before_report.all_issues),
        "after_issues": len(after_report.all_issues),
        "before_error_count": before_report.error_count,
        "after_error_count": after_report.error_count,
        "before_warning_count": before_report.warning_count,
        "after_warning_count": after_report.warning_count,
    }


__all__ = [
    "EMU_PER_INCH",
    "LARGE_VIDEO_THRESHOLD_BYTES",
    "LintIssue",
    "PptxLintReport",
    "ShapeInfo",
    "SlideInspection",
    "PptxInspectionReport",
    "relative_luminance",
    "wcag_contrast_ratio",
    "lint_pptx_file",
    "inspect_pptx_file",
    "fix_pptx_file",
]
