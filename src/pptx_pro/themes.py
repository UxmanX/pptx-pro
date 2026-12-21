"""
themes.py - Curated Executive Design Themes & WCAG Contrast Helpers.

Provides five balanced, high-contrast presentation design presets (including
native dark mode) alongside WCAG 2.1 relative-luminance contrast utilities so
compiled slides and blueprints remain legible across every palette.
"""

from __future__ import annotations

from typing import Any, Dict, List, Tuple

from .dsl import ThemeConfig


def _hex_to_rgb_tuple(hex_color: str) -> Tuple[int, int, int]:
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Expected 6-digit hex color, got {hex_color!r}")
    return (int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def relative_luminance(hex_color: str) -> float:
    """Compute WCAG 2.1 relative luminance in [0.0, 1.0] for a 6-digit hex color."""
    r, g, b = _hex_to_rgb_tuple(hex_color)
    channels = []
    for c in (r, g, b):
        s = c / 255.0
        channels.append(s / 12.92 if s <= 0.04045 else ((s + 0.055) / 1.055) ** 2.4)
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    """Compute WCAG 2.1 contrast ratio between two hex colors (1.0 to 21.0)."""
    l1 = relative_luminance(fg_hex)
    l2 = relative_luminance(bg_hex)
    lighter, darker = (l1, l2) if l1 >= l2 else (l2, l1)
    return (lighter + 0.05) / (darker + 0.05)


def is_dark_color(hex_color: str) -> bool:
    """Return True if the hex color is perceptually dark (luminance < 0.22)."""
    return relative_luminance(hex_color) < 0.22


def pick_accessible_text_color(
    bg_hex: str,
    preferred_light: str = "#FFFFFF",
    preferred_dark: str = "#0F172A",
    min_ratio: float = 4.5,
) -> str:
    """Choose the higher-contrast foreground color (light or dark) against `bg_hex`."""
    light_ratio = contrast_ratio(preferred_light, bg_hex)
    dark_ratio = contrast_ratio(preferred_dark, bg_hex)
    if light_ratio >= dark_ratio:
        if light_ratio >= min_ratio:
            return preferred_light
        return "#FFFFFF"
    if dark_ratio >= min_ratio:
        return preferred_dark
    return "#0F172A"


def ensure_accessible_fg(
    candidate_fg: str,
    bg_hex: str,
    min_ratio: float = 4.5,
) -> str:
    """Return `candidate_fg` if it meets `min_ratio` on `bg_hex`, else pick high-contrast fg."""
    if contrast_ratio(candidate_fg, bg_hex) >= min_ratio:
        return candidate_fg
    return pick_accessible_text_color(bg_hex, min_ratio=min_ratio)


THEME_PRESETS: Dict[str, ThemeConfig] = {
    "modern_cobalt": ThemeConfig(
        primary_color="#2563EB",
        secondary_color="#0F172A",
        accent_color="#0EA5E9",
        background_color="#FFFFFF",
        card_bg_color="#F8FAFC",
        card_border_color="#E2E8F0",
        text_primary_color="#0F172A",
        text_secondary_color="#64748B",
        highlight_red_color="#DC2626",
        highlight_green_color="#10B981",
        highlight_amber_color="#F59E0B",
        font_title="Segoe UI",
        font_body="Segoe UI",
    ),
    "midnight_dark": ThemeConfig(
        primary_color="#38BDF8",
        secondary_color="#818CF8",
        accent_color="#22D3EE",
        background_color="#0B1120",
        card_bg_color="#162033",
        card_border_color="#2B3B55",
        text_primary_color="#F8FAFC",
        text_secondary_color="#94A3B8",
        highlight_red_color="#F87171",
        highlight_green_color="#34D399",
        highlight_amber_color="#FBBF24",
        font_title="Segoe UI",
        font_body="Segoe UI",
    ),
    "emerald_exec": ThemeConfig(
        primary_color="#047857",
        secondary_color="#0F172A",
        accent_color="#0D9488",
        background_color="#FFFFFF",
        card_bg_color="#F0FDF4",
        card_border_color="#BBF7D0",
        text_primary_color="#0F172A",
        text_secondary_color="#475569",
        highlight_red_color="#DC2626",
        highlight_green_color="#059669",
        highlight_amber_color="#D97706",
        font_title="Segoe UI",
        font_body="Segoe UI",
    ),
    "warm_editorial": ThemeConfig(
        primary_color="#B45309",
        secondary_color="#1C1917",
        accent_color="#9A3412",
        background_color="#FFFDF9",
        card_bg_color="#F7F3EB",
        card_border_color="#E7DEC8",
        text_primary_color="#1C1917",
        text_secondary_color="#57534E",
        highlight_red_color="#B91C1C",
        highlight_green_color="#15803D",
        highlight_amber_color="#B45309",
        font_title="Georgia",
        font_body="Segoe UI",
    ),
    "minimal_mono": ThemeConfig(
        primary_color="#18181B",
        secondary_color="#3F3F46",
        accent_color="#52525B",
        background_color="#FFFFFF",
        card_bg_color="#F4F4F5",
        card_border_color="#D4D4D8",
        text_primary_color="#09090B",
        text_secondary_color="#52525B",
        highlight_red_color="#B91C1C",
        highlight_green_color="#15803D",
        highlight_amber_color="#B45309",
        font_title="Arial",
        font_body="Arial",
    ),
}

_THEME_DESCRIPTIONS: Dict[str, Tuple[str, str]] = {
    "modern_cobalt": (
        "Modern Cobalt",
        "Crisp executive white canvas with cobalt blue primary, deep slate typography, and sky accents.",
    ),
    "midnight_dark": (
        "Midnight Dark",
        "Deep obsidian slate (#0B1120) dark-mode canvas with crisp light typography and neon cyan/indigo accents.",
    ),
    "emerald_exec": (
        "Emerald Executive",
        "Clean boardroom canvas with deep forest emerald primary, subtle mint surfaces, and high-contrast slate copy.",
    ),
    "warm_editorial": (
        "Warm Editorial",
        "Alabaster ivory canvas pairing Georgia serif headlines with burnished terracotta and warm charcoal tones.",
    ),
    "minimal_mono": (
        "Minimal Mono",
        "Swiss architectural monochrome palette with pure white background, hairline zinc cards, and crisp typography.",
    ),
}


def normalize_theme_name(name: str) -> str:
    """Normalize a theme preset name (lowercase, hyphens/spaces -> underscores)."""
    return name.strip().lower().replace("-", "_").replace(" ", "_")


def get_theme(name: str) -> ThemeConfig:
    """Return a fresh copy of the named ThemeConfig preset, raising ValueError if unknown."""
    if not isinstance(name, str) or not name.strip():
        available = ", ".join(THEME_PRESETS.keys())
        raise ValueError(f"Theme name must be a non-empty string. Available themes: {available}")

    key = normalize_theme_name(name)
    if key not in THEME_PRESETS:
        available = ", ".join(THEME_PRESETS.keys())
        raise ValueError(f"Unknown theme preset {name!r}. Available themes: {available}")
    return THEME_PRESETS[key].model_copy(deep=True)


def list_themes() -> List[Dict[str, Any]]:
    """Return structured metadata for every curated theme preset."""
    items: List[Dict[str, Any]] = []
    for key, cfg in THEME_PRESETS.items():
        label, description = _THEME_DESCRIPTIONS.get(key, (key.replace("_", " ").title(), ""))
        items.append(
            {
                "name": key,
                "label": label,
                "description": description,
                "is_dark": is_dark_color(cfg.background_color),
                "primary_color": cfg.primary_color,
                "secondary_color": cfg.secondary_color,
                "accent_color": cfg.accent_color,
                "background_color": cfg.background_color,
                "card_bg_color": cfg.card_bg_color,
                "text_primary_color": cfg.text_primary_color,
                "font_title": cfg.font_title,
                "font_body": cfg.font_body,
                "theme": cfg.to_dict(),
            }
        )
    return items
