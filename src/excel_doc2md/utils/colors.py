"""Excel color resolution (RGB/Theme+Tint/Indexed) and semantic style classification."""

from __future__ import annotations

import colorsys
from typing import Any

# Standard Office default theme palette (approximate sRGB hex for theme indices 0..11)
_OFFICE_THEME_PALETTE: dict[int, str] = {
    0: "FFFFFF",  # lt1 (Background 1 / White)
    1: "000000",  # dk1 (Text 1 / Black)
    2: "E7E6E6",  # lt2 (Background 2 / Light Gray)
    3: "44546A",  # dk2 (Text 2 / Dark Blue-Gray)
    4: "4472C4",  # accent1 (Blue)
    5: "ED7D31",  # accent2 (Orange)
    6: "A5A5A5",  # accent3 (Gray)
    7: "FFC000",  # accent4 (Gold/Yellow)
    8: "5B9BD5",  # accent5 (Light Blue)
    9: "70AD47",  # accent6 (Green)
    10: "0563C1",  # hlink (Hyperlink Blue)
    11: "954F72",  # folHlink (Followed Hyperlink Purple)
}

# Common legacy Excel indexed color table subset (indices 0..63)
_LEGACY_INDEXED_COLORS: dict[int, str] = {
    0: "000000",
    1: "FFFFFF",
    2: "FF0000",
    3: "00FF00",
    4: "0000FF",
    5: "FFFF00",
    6: "FF00FF",
    7: "00FFFF",
    8: "000000",
    9: "FFFFFF",
    10: "FF0000",
    11: "00FF00",
    12: "0000FF",
    13: "FFFF00",
    14: "FF00FF",
    15: "00FFFF",
    16: "800000",
    17: "008000",
    18: "000080",
    19: "808000",
    20: "800080",
    21: "008080",
    22: "C0C0C0",
    23: "808080",
    40: "FFCC99",
    41: "3366FF",
    42: "33CCCC",
    43: "99CC00",
    44: "FFCC00",
    45: "FF9900",
    46: "FF6600",
    47: "666699",
    48: "969696",
    49: "003366",
    50: "339966",
    51: "003300",
    52: "333300",
    53: "993300",
    54: "993366",
    55: "333399",
    56: "333333",
}


def _apply_tint(rgb_hex: str, tint: float) -> str:
    """Apply OOXML tint (-1.0..1.0) in HLS color space to a 6-char RGB hex string."""
    r = int(rgb_hex[0:2], 16) / 255.0
    g = int(rgb_hex[2:4], 16) / 255.0
    b = int(rgb_hex[4:6], 16) / 255.0
    h, lum, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        lum = lum * (1.0 + tint)
    elif tint > 0:
        lum = lum * (1.0 - tint) + tint
    lum = max(0.0, min(1.0, lum))
    nr, ng, nb = colorsys.hls_to_rgb(h, lum, s)
    return f"{round(nr * 255):02X}{round(ng * 255):02X}{round(nb * 255):02X}"


def normalize_hex(hex_str: str) -> str | None:
    """Normalize a 6- or 8-char (ARGB) hex string to uppercase 6-char RGB.

    Note: In OOXML SpreadsheetML, openpyxl left-pads 6-char RGB strings with '00'
    (e.g. '00CC0000'), and Excel ignores the alpha byte for cell font/fill colors.
    """
    cleaned = hex_str.strip().lstrip("#").upper()
    if len(cleaned) == 8:
        cleaned = cleaned[2:]
    if len(cleaned) != 6:
        return None
    try:
        int(cleaned, 16)
    except ValueError:
        return None
    return cleaned


def resolve_openpyxl_color(color: Any) -> str | None:
    """Resolve an openpyxl Color object to a normalized 6-char uppercase RGB hex string.

    Returns None when the color is automatic or unset.
    """
    if color is None:
        return None

    color_type = getattr(color, "type", None)
    if color_type == "rgb":
        rgb_val = getattr(color, "rgb", None)
        if isinstance(rgb_val, str):
            return normalize_hex(rgb_val)
        return None

    if color_type == "theme":
        theme_idx = getattr(color, "theme", None)
        if isinstance(theme_idx, int) and theme_idx in _OFFICE_THEME_PALETTE:
            base = _OFFICE_THEME_PALETTE[theme_idx]
            tint = getattr(color, "tint", 0.0) or 0.0
            if isinstance(tint, (int, float)) and abs(tint) > 1e-6:
                return _apply_tint(base, float(tint))
            return base
        return None

    if color_type == "indexed":
        indexed_val = getattr(color, "indexed", None)
        # 64 = System Foreground (Automatic), 65 = System Background (Automatic)
        if isinstance(indexed_val, int) and indexed_val in _LEGACY_INDEXED_COLORS:
            return _LEGACY_INDEXED_COLORS[indexed_val]
        return None

    return None


def resolve_cell_fill_color(fill: Any) -> str | None:
    """Resolve an openpyxl Fill object's visible foreground color, or None if unfilled."""
    if fill is None:
        return None
    fill_type = getattr(fill, "fill_type", None)
    if not fill_type or fill_type == "none":
        return None
    fg_color = getattr(fill, "fgColor", None)
    if fg_color is None:
        fg_color = getattr(fill, "start_color", None)
    # Unset default PatternFill can carry rgb="00000000"
    if getattr(fg_color, "type", None) == "rgb" and getattr(fg_color, "rgb", None) == "00000000":
        return None
    return resolve_openpyxl_color(fg_color)


def _rgb_to_hsv(rgb_hex: str) -> tuple[float, float, float]:
    r = int(rgb_hex[0:2], 16) / 255.0
    g = int(rgb_hex[2:4], 16) / 255.0
    b = int(rgb_hex[4:6], 16) / 255.0
    return colorsys.rgb_to_hsv(r, g, b)


def _lookup_custom(rgb_hex: str, custom_labels: dict[str, str] | None) -> str | None:
    if not custom_labels:
        return None
    for raw_key, label in custom_labels.items():
        norm_key = normalize_hex(raw_key)
        if norm_key == rgb_hex:
            return label
    return None


def classify_font_color(
    rgb_hex: str | None,
    custom_labels: dict[str, str] | None = None,
) -> str | None:
    """Map a resolved font RGB hex into a lightweight semantic emphasis label.

    Default black / near-black colors return None to avoid AI noise.
    """
    if not rgb_hex:
        return None
    norm = normalize_hex(rgb_hex)
    if not norm:
        return None

    custom = _lookup_custom(norm, custom_labels)
    if custom is not None:
        return custom or None

    h, s, v = _rgb_to_hsv(norm)
    h_deg = h * 360.0

    # Black / very dark neutral text -> default, ignore
    if v < 0.25 and s < 0.35:
        return None

    # Low saturation mid/light gray -> muted text (disabled / placeholder / legacy)
    if s < 0.15:
        if 0.30 <= v <= 0.85:
            return "muted"
        return None

    # Saturated emphasis hues
    if h_deg <= 20.0 or h_deg >= 340.0:
        return "red"
    if 20.0 < h_deg <= 50.0:
        return "orange"
    if 85.0 <= h_deg <= 165.0:
        return "green"
    if 190.0 <= h_deg <= 260.0:
        return "blue"
    if 260.0 < h_deg < 340.0:
        return "purple"

    return None


def classify_fill_color(
    rgb_hex: str | None,
    custom_labels: dict[str, str] | None = None,
) -> str | None:
    """Map a resolved cell fill RGB hex into a lightweight semantic background label.

    White / near-white / no-fill returns None to avoid AI noise.
    """
    if not rgb_hex:
        return None
    norm = normalize_hex(rgb_hex)
    if not norm:
        return None

    custom = _lookup_custom(norm, custom_labels)
    if custom is not None:
        return custom or None

    h, s, v = _rgb_to_hsv(norm)
    h_deg = h * 360.0

    # Pure white or near-white background -> ignore
    if v > 0.97 and s < 0.04:
        return None

    # Neutral grays -> muted (grayed-out / disabled / shaded)
    if s < 0.06:
        if v <= 0.95:
            return "muted"
        return None

    # Yellow / warm orange / pink / light-red -> highlight (TBD / attention / diff)
    if (35.0 <= h_deg <= 70.0) or (h_deg <= 20.0) or (h_deg >= 325.0):
        return "highlight"

    # Blue / cyan / teal tints (including pastel Office header fills like #D9E1F2)
    if 175.0 <= h_deg <= 255.0:
        return "header"
    if 80.0 <= h_deg <= 175.0:
        return "accent"

    return "accent"
