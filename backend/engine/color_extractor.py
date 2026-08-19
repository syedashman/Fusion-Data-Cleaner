python
"""
Fusion Data Cleaner
Color extraction engine.

Extracts the most likely color information from ITEMNAME.
If no color is detected, returns an empty string.
"""

from __future__ import annotations

import re
from typing import Optional


# ------------------------------------------------------------
# COLOR DICTIONARY
# ------------------------------------------------------------

COLOR_PATTERNS: list[str] = [
    # Multi-word / compound colors first
    "GOLDEN BRASS",
    "ANTIQUE BRASS",
    "ANTIQUE COPPER",
    "BRIGHT COPPER",
    "COPPER OXIDE",
    "ROSE GOLD",
    "LIGHT BLUE",
    "DARK BLUE",
    "ROYAL BLUE",
    "NAVY BLUE",
    "BABY BLUE",
    "SKY BLUE",
    "POWDER BLUE",
    "LIGHT GREEN",
    "DARK GREEN",
    "FOREST GREEN",
    "OLIVE GREEN",
    "MINT GREEN",
    "LIGHT GREY",
    "DARK GREY",
    "LIGHT GRAY",
    "DARK GRAY",
    "CHARCOAL GREY",
    "CHARCOAL GRAY",
    "LIGHT PINK",
    "DARK PINK",
    "HOT PINK",
    "DUSTY PINK",
    "LIGHT BROWN",
    "DARK BROWN",
    "CHOCOLATE BROWN",
    "DARK RED",
    "LIGHT RED",
    "BRIGHT RED",
    "BURGUNDY RED",
    "BRIGHT SILVER",
    "MATTE BLACK",
    "JET BLACK",
    "OFF WHITE",
    "OFF-WHITE",
    "IVORY WHITE",
    "OPTICAL WHITE",

    # Single colors
    "BLACK",
    "WHITE",
    "RED",
    "BLUE",
    "GREEN",
    "YELLOW",
    "ORANGE",
    "PURPLE",
    "VIOLET",
    "PINK",
    "BROWN",
    "GREY",
    "GRAY",
    "SILVER",
    "GOLD",
    "BRASS",
    "COPPER",
    "BRONZE",
    "NAVY",
    "TEAL",
    "TURQUOISE",
    "BEIGE",
    "CREAM",
    "KHAKI",
    "MAROON",
    "BURGUNDY",
    "MAGENTA",
    "CYAN",
    "LAVENDER",
    "CORAL",
    "TAN",
    "OLIVE",
    "CHARCOAL",
    "DENIM",
    "NATURAL",
]


# Longest first so "GOLDEN BRASS" wins over "BRASS".
_SORTED_PATTERNS = sorted(
    set(COLOR_PATTERNS),
    key=len,
    reverse=True,
)


def _normalize_text(value: object) -> str:
    """
    Convert an arbitrary cell value into clean uppercase text.
    """
    if value is None:
        return ""

    text = str(value).strip()

    if not text:
        return ""

    if text.lower() in {"nan", "none", "null"}:
        return ""

    # Normalize repeated whitespace.
    text = re.sub(r"\s+", " ", text)

    return text.upper()


def extract_color(value: object) -> str:
    """
    Extract color information from ITEMNAME.

    Examples:

        ZIPPER Y-369 GOLDEN BRASS 6.3 INCH [GAP ON WOMEN]
        -> GOLDEN BRASS

        SHANK BUTTON 30L ANTIQUE COPPER (GY33)
        -> ANTIQUE COPPER

        BUTTON JI-JB-004 COL 28 WITH SILVER NAIL
        -> SILVER

        PRODUCT WITHOUT A COLOR
        -> ""

    The function deliberately returns an empty string instead of NaN
    when no color is detected.
    """

    text = _normalize_text(value)

    if not text:
        return ""

    # Remove bracketed brand / department sections only when useful.
    # This prevents a color-like word inside metadata from becoming
    # the extracted product color.
    cleaned = re.sub(r"\[[^\]]*\]", " ", text)
    cleaned = re.sub(r"\([^)]*\)", " ", cleaned)

    # Normalize separators to spaces while keeping letters/numbers.
    searchable = re.sub(r"[/,_;|]+", " ", cleaned)
    searchable = re.sub(r"\s+", " ", searchable).strip()

    matches: list[tuple[int, int, str]] = []

    for color in _SORTED_PATTERNS:
        pattern = rf"(?<![A-Z]){re.escape(color)}(?![A-Z])"

        match = re.search(pattern, searchable)

        if match:
            matches.append(
                (
                    match.start(),
                    match.end(),
                    color,
                )
            )

    if not matches:
        return ""

    # Pick the first meaningful color appearing in ITEMNAME.
    matches.sort(key=lambda item: (item[0], -(item[1] - item[0])))

    return matches[0][2]


def extract_color_safe(value: object) -> str:
    """
    Safe wrapper for dataframe processing.
    Never raises because of an invalid cell value.
    """
    try:
        return extract_color(value)
    except Exception:
        return ""

