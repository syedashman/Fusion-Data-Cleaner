"""
Fusion Data Cleaner
Universal Color Extraction Engine

Rules:
- Compound colors remain together:
    GOLDEN BRASS
    ANTIQUE SILVER
    GUN METAL
    LIGHT BLUE
    AUTHENTIC WHITE
    SHINNY SILVER

- Slash colors remain one complete Fusion Color:
    WHITE/BLUE
        -> WHITE / BLUE

    WHITE / BLACK
        -> WHITE / BLACK

    ANTIQUE SILVER/BLACK
        -> ANTIQUE SILVER / BLACK

- Reference spellings are preserved where required.

- If no valid color is detected:
    return ""

The processor converts the empty result to exact "NIL".
"""

from __future__ import annotations

import re
from typing import Any


# ============================================================
# REFERENCE / KNOWN COMPOUND COLORS
# ============================================================

# IMPORTANT:
# Long / specific phrases belong here.
#
# This list is NOT intended to mean that these are the only possible
# colors forever. It provides the known Fusion/reference vocabulary
# plus common apparel / trims / hardware color and finish phrases.
#
# Longest phrases are matched before shorter colors.
COLOR_PATTERNS: list[str] = [

    # --------------------------------------------------------
    # Supplied filled-reference values
    # --------------------------------------------------------

    "AUTHENTIC WHITE",

    "GOLDEN BRASS",
    "ANTIQUE BRASS",
    "ANTIQUE SILVER",

    "SHINNY SILVER",
    "SHINY SILVER",

    "GUN METAL",
    "GUNMETAL",

    "BRIGHT RED",
    "LIGHT BLUE",

    # These appear in the supplied reference as complete values.
    "WHITE BLACK",
    "BLACK WHITE",

    # --------------------------------------------------------
    # Metal / hardware / finish colors
    # --------------------------------------------------------

    "ANTIQUE COPPER",
    "ANTIQUE GOLD",
    "ANTIQUE NICKEL",
    "ANTIQUE BRONZE",

    "BRIGHT COPPER",
    "BRIGHT SILVER",
    "BRIGHT GOLD",
    "BRIGHT NICKEL",

    "DULL NICKEL",
    "DULL SILVER",
    "DULL GOLD",

    "MATT SILVER",
    "MATTE SILVER",
    "MATT GOLD",
    "MATTE GOLD",
    "MATT BLACK",
    "MATTE BLACK",
    "MATT NICKEL",
    "MATTE NICKEL",

    "POLISHED SILVER",
    "POLISHED GOLD",
    "POLISHED NICKEL",

    "BURNISHED TIN",
    "BURNISHED BRASS",
    "BURNISHED COPPER",

    "COPPER OXIDE",
    "OXIDE COPPER",

    "TIN BRASS",
    "COPPER TIN",

    "NICKEL SILVER",
    "SILVER WORN",
    "WORN SILVER",

    "ROSE GOLD",
    "ROSE COPPER",

    "ORANGE GOLD",
    "LIGHT GOLD",

    "JAPAN BRONZE",

    # --------------------------------------------------------
    # Blue family
    # --------------------------------------------------------

    "LIGHT BLUE",
    "DARK BLUE",
    "ROYAL BLUE",
    "NAVY BLUE",
    "BABY BLUE",
    "SKY BLUE",
    "POWDER BLUE",
    "STEEL BLUE",
    "OCEAN BLUE",
    "MEDIUM BLUE",

    # --------------------------------------------------------
    # Green family
    # --------------------------------------------------------

    "LIGHT GREEN",
    "DARK GREEN",
    "FOREST GREEN",
    "OLIVE GREEN",
    "MINT GREEN",
    "BOTTLE GREEN",
    "ARMY GREEN",
    "MEDIUM GREEN",

    # --------------------------------------------------------
    # Grey / Gray
    # --------------------------------------------------------

    "LIGHT GREY",
    "DARK GREY",
    "MEDIUM GREY",
    "CHARCOAL GREY",

    "LIGHT GRAY",
    "DARK GRAY",
    "MEDIUM GRAY",
    "CHARCOAL GRAY",

    # --------------------------------------------------------
    # Pink
    # --------------------------------------------------------

    "LIGHT PINK",
    "DARK PINK",
    "HOT PINK",
    "DUSTY PINK",
    "BABY PINK",
    "MEDIUM PINK",

    # --------------------------------------------------------
    # Brown
    # --------------------------------------------------------

    "LIGHT BROWN",
    "DARK BROWN",
    "MEDIUM BROWN",
    "CHOCOLATE BROWN",

    # --------------------------------------------------------
    # Red
    # --------------------------------------------------------

    "LIGHT RED",
    "DARK RED",
    "MEDIUM RED",
    "BRIGHT RED",
    "BURGUNDY RED",

    # --------------------------------------------------------
    # White / Black
    # --------------------------------------------------------

    "OFF WHITE",
    "OFF-WHITE",
    "IVORY WHITE",
    "OPTICAL WHITE",
    "AUTHENTIC WHITE",

    "JET BLACK",
    "MATT BLACK",
    "MATTE BLACK",

    # --------------------------------------------------------
    # Other useful compound shades
    # --------------------------------------------------------

    "DARK NAVY",
    "LIGHT NAVY",

    "DARK MAROON",
    "LIGHT MAROON",

    "DARK BEIGE",
    "LIGHT BEIGE",

    "DARK KHAKI",
    "LIGHT KHAKI",

    "DARK OLIVE",
    "LIGHT OLIVE",

    "DARK PURPLE",
    "LIGHT PURPLE",

    "DARK YELLOW",
    "LIGHT YELLOW",

    "DARK ORANGE",
    "LIGHT ORANGE",

    # --------------------------------------------------------
    # Single colors
    # --------------------------------------------------------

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
    "NICKEL",
    "TIN",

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

    "ECRU",
]


# ============================================================
# COLOR OUTPUT NORMALIZATION
# ============================================================

COLOR_NORMALIZATION: dict[str, str] = {

    # Alternate compact spelling
    "GUNMETAL": "GUN METAL",

    # Keep one canonical OFF WHITE format
    "OFF-WHITE": "OFF WHITE",

    # Gray -> Grey
    "GRAY": "GREY",
    "LIGHT GRAY": "LIGHT GREY",
    "DARK GRAY": "DARK GREY",
    "MEDIUM GRAY": "MEDIUM GREY",
    "CHARCOAL GRAY": "CHARCOAL GREY",
}


# ============================================================
# INVALID / MISSING OUTPUT VALUES
# ============================================================

INVALID_COLOR_VALUES = {
    "",
    "N",
    "NA",
    "N/A",
    "N.A",
    "N.A.",
    "NI",
    "NIL",
    "NIN",
    "NAL",
    "NULL",
    "NONE",
    "NAN",
}


# ============================================================
# SORT VOCABULARY
# ============================================================

_SORTED_PATTERNS = sorted(
    set(
        str(color).strip().upper()
        for color in COLOR_PATTERNS
        if str(color).strip()
    ),
    key=len,
    reverse=True,
)


# ============================================================
# BASIC HELPERS
# ============================================================

def _normalize_text(value: Any) -> str:
    """
    Convert arbitrary Excel / dataframe values into clean uppercase text.
    """

    if value is None:
        return ""

    try:
        text = str(value).strip()
    except Exception:
        return ""

    if not text:
        return ""

    if text.upper() in {
        "NAN",
        "NONE",
        "NULL",
    }:
        return ""

    # Normalize unicode dashes.
    text = text.replace("–", "-")
    text = text.replace("—", "-")
    text = text.replace("−", "-")

    # Normalize repeated spaces.
    text = re.sub(
        r"\s+",
        " ",
        text,
    )

    return text.upper().strip()


def _normalize_color_name(
    color: str,
) -> str:
    """
    Normalize a recognized Fusion Color while preserving intended
    reference wording.
    """

    value = _normalize_text(color)

    if not value:
        return ""

    value = COLOR_NORMALIZATION.get(
        value,
        value,
    )

    return value


def is_invalid_color(
    value: Any,
) -> bool:
    """
    Check whether a value is an invalid/missing color representation.

    Examples treated as missing:
        ""
        N
        NI
        NIL
        NIN
        NAL
        NA
        N/A
        NONE
        NULL
        NAN
    """

    normalized = _normalize_text(value)

    return normalized in INVALID_COLOR_VALUES


# ============================================================
# COLOR REGEX
# ============================================================

def _phrase_regex(
    phrase: str,
) -> str:
    """
    Create a flexible regex for one color phrase.

    Examples:

        OFF WHITE
        matches:
            OFF WHITE
            OFF   WHITE
            OFF-WHITE

        GUN METAL
        matches:
            GUN METAL
            GUN   METAL
    """

    normalized = _normalize_text(phrase)

    words = re.split(
        r"[\s-]+",
        normalized,
    )

    escaped = [
        re.escape(word)
        for word in words
        if word
    ]

    # Allow spaces / hyphens between words.
    return r"[-\s]+".join(
        escaped
    )



_COMPILED_COLOR_PATTERNS: list[tuple[str, re.Pattern[str]]] | None = None


def _get_compiled_color_patterns() -> list[tuple[str, re.Pattern[str]]]:
    """
    Compile the full color vocabulary only once.

    Previously every ITEMNAME rebuilt every regex for every known color.
    On hundreds/thousands of rows that becomes the dominant runtime cost.
    """
    global _COMPILED_COLOR_PATTERNS

    if _COMPILED_COLOR_PATTERNS is None:
        _COMPILED_COLOR_PATTERNS = [
            (
                color,
                re.compile(
                    rf"(?<![A-Z0-9]){_phrase_regex(color)}(?![A-Z0-9])",
                    flags=re.IGNORECASE,
                ),
            )
            for color in _SORTED_PATTERNS
        ]

    return _COMPILED_COLOR_PATTERNS


# ============================================================
# FIND COLOR MATCHES
# ============================================================

def _find_color_matches(
    text: str,
) -> list[tuple[int, int, str]]:
    """
    Return recognized, non-overlapping color matches.

    The longest phrase wins when phrases overlap.

    Example:
        DARK BLUE

    gives:
        DARK BLUE

    not:
        BLUE
    """

    candidates: list[
        tuple[int, int, str]
    ] = []

    for color, pattern in _get_compiled_color_patterns():

        for match in pattern.finditer(text):

            candidates.append(
                (
                    match.start(),
                    match.end(),
                    color,
                )
            )

    # First by position.
    # If same start, longest match first.
    candidates.sort(
        key=lambda item: (
            item[0],
            -(item[1] - item[0]),
        )
    )

    selected: list[
        tuple[int, int, str]
    ] = []

    for candidate in candidates:

        start, end, _ = candidate

        overlaps = any(
            not (
                end <= selected_start
                or start >= selected_end
            )
            for (
                selected_start,
                selected_end,
                _,
            ) in selected
        )

        if overlaps:
            continue

        selected.append(
            candidate
        )

    selected.sort(
        key=lambda item: item[0]
    )

    return selected


# ============================================================
# COLOR SHORTFORMS USED IN ITEM DESCRIPTIONS
# ============================================================

# Preserve these exactly as written in Fusion Color.
# Examples: WHT/BLK -> WHT/BLK, BLU/BLK -> BLU/BLK
COLOR_SHORTFORMS = {
    "WHT", "BLK", "BLU", "GRN", "GRY", "GRY", "BRN",
    "NVY", "YEL", "ORG", "PNK", "PUR", "MAR", "BEG",
    "CRM", "SLV", "GLD", "COP",
}


_COMPILED_SHORTFORM_PATTERNS = [
    (
        token,
        re.compile(
            rf"(?<![A-Z0-9]){re.escape(token)}(?![A-Z0-9])",
            flags=re.IGNORECASE,
        ),
    )
    for token in COLOR_SHORTFORMS
]



def _find_shortform_matches(text: str) -> list[tuple[int, int, str]]:
    matches: list[tuple[int, int, str]] = []

    for token, pattern in _COMPILED_SHORTFORM_PATTERNS:
        for match in pattern.finditer(text):
            matches.append((match.start(), match.end(), token.upper()))

    matches.sort(key=lambda item: item[0])
    return matches


def _dedupe_matches(matches: list[tuple[int, int, str]]) -> list[tuple[int, int, str]]:
    result: list[tuple[int, int, str]] = []
    for candidate in sorted(matches, key=lambda x: (x[0], -(x[1]-x[0]))):
        start, end, _ = candidate
        if any(not (end <= s or start >= e) for s, e, _ in result):
            continue
        result.append(candidate)
    result.sort(key=lambda x: x[0])
    return result


def _extract_separator_group(
    text: str,
    matches: list[tuple[int, int, str]],
    separator: str,
    reverse_output: bool = False,
) -> str:
    """Extract directly separator-linked colors, preserving slash shortforms.

    For slash, source order is preserved.
    For plus, latest Fusion convention uses reverse order:
    WHITE+BLACK -> BLACK+WHITE.
    """
    if len(matches) < 2:
        return ""

    best: list[tuple[int, int, str]] = []
    sep_pattern = r"\s*" + re.escape(separator) + r"\s*"

    for i, first in enumerate(matches):
        group = [first]
        prev_end = first[1]
        for nxt in matches[i+1:]:
            between = text[prev_end:nxt[0]]
            if re.fullmatch(sep_pattern, between):
                group.append(nxt)
                prev_end = nxt[1]
            else:
                break
        if len(group) > len(best):
            best = group

    if len(best) < 2:
        return ""

    values: list[str] = []
    for _, _, raw in best:
        value = raw if raw in COLOR_SHORTFORMS else _normalize_color_name(raw)
        if value and value not in values:
            values.append(value)

    if reverse_output:
        values = list(reversed(values))

    return separator.join(values) if len(values) >= 2 else ""


def _extract_loose_plus_pair(
    text: str,
    matches: list[tuple[int, int, str]],
) -> str:
    """Handle prose such as WHITE COLOR + LOGO PRINTED IN BLACK COLOR.

    The closest color before '+' and first color after '+' form the pair.
    Latest Fusion convention outputs right+left, e.g. BLACK+WHITE.
    """
    plus_positions = [m.start() for m in re.finditer(r"\+", text)]
    for pos in plus_positions:
        left = [m for m in matches if m[1] <= pos]
        right = [m for m in matches if m[0] >= pos + 1]
        if not left or not right:
            continue
        l = left[-1]
        r = right[0]
        # Limit to a reasonable local phrase so unrelated distant colors are not joined.
        if pos - l[1] > 25 or r[0] - pos > 45:
            continue
        lv = l[2] if l[2] in COLOR_SHORTFORMS else _normalize_color_name(l[2])
        rv = r[2] if r[2] in COLOR_SHORTFORMS else _normalize_color_name(r[2])
        if lv and rv and lv != rv:
            return f"{rv}+{lv}"
    return ""


# ============================================================
# SLASH COLOR EXTRACTION
# ============================================================

def _extract_slash_color_group(
    text: str,
    matches: list[tuple[int, int, str]],
) -> str:
    """
    Preserve slash-separated colors as one Fusion Color.

    Examples:

        WHITE/BLUE
            -> WHITE / BLUE

        WHITE / BLACK
            -> WHITE / BLACK

        DARK BLUE/WHITE
            -> DARK BLUE / WHITE

        ANTIQUE SILVER/BLACK
            -> ANTIQUE SILVER / BLACK

        WHITE/BLUE/BLACK
            -> WHITE / BLUE / BLACK
    """

    if len(matches) < 2:
        return ""

    best_group: list[
        tuple[int, int, str]
    ] = []

    for index in range(
        len(matches)
    ):

        group = [
            matches[index]
        ]

        previous_end = matches[index][1]

        for next_match in matches[
            index + 1:
        ]:

            separator = text[
                previous_end:
                next_match[0]
            ]

            # Color chain continues ONLY when source has slash.
            if re.fullmatch(
                r"\s*/\s*",
                separator,
            ):

                group.append(
                    next_match
                )

                previous_end = next_match[1]

            else:
                break

        if len(group) > len(
            best_group
        ):
            best_group = group

    if len(best_group) < 2:
        return ""

    result: list[str] = []

    for item in best_group:

        color = _normalize_color_name(
            item[2]
        )

        if (
            color
            and color not in result
        ):
            result.append(
                color
            )

    if len(result) < 2:
        return ""

    return "/".join(
        result
    )


# ============================================================
# MAIN EXTRACTOR
# ============================================================

def extract_color(
    value: Any,
) -> str:
    """
    Extract the most likely complete Fusion Color from ITEMNAME.

    Examples:

        WHITE
            -> WHITE

        GOLDEN BRASS
            -> GOLDEN BRASS

        GUN METAL
            -> GUN METAL

        AUTHENTIC WHITE
            -> AUTHENTIC WHITE

        SHINNY SILVER
            -> SHINNY SILVER

        WHITE/BLUE
            -> WHITE / BLUE

        WHITE / BLUE
            -> WHITE / BLUE

        ANTIQUE SILVER/BLACK
            -> ANTIQUE SILVER / BLACK

        DARK BLUE/WHITE/BLACK
            -> DARK BLUE / WHITE / BLACK

    If no valid color is detected:
        -> ""
    """

    text = _normalize_text(
        value
    )

    if not text:
        return ""

    # --------------------------------------------------------
    # Do not detect colors inside brand/customer metadata.
    #
    # Example:
    #     ZIPPER ... [BLUE OCEAN COMPANY]
    #
    # should not automatically become BLUE merely because the
    # business/customer metadata contains that word.
    # --------------------------------------------------------

    cleaned = re.sub(
        r"\[[^\]]*\]",
        " ",
        text,
    )

    cleaned = re.sub(
        r"\([^)]*\)",
        " ",
        cleaned,
    )

    cleaned = re.sub(
        r"\s+",
        " ",
        cleaned,
    ).strip()

    if not cleaned:
        return ""

    # --------------------------------------------------------
    # Find known colors.
    # --------------------------------------------------------

    matches = _find_color_matches(cleaned)
    matches.extend(_find_shortform_matches(cleaned))
    matches = _dedupe_matches(matches)

    if not matches:
        return ""

    # Highest priority: explicit slash chains, including shortforms.
    slash_value = _extract_separator_group(
        cleaned, matches, "/", reverse_output=False
    )
    if slash_value:
        return slash_value

    # Plus-linked colors use the latest Fusion convention.
    # WHITE+BLACK -> BLACK+WHITE
    plus_value = _extract_separator_group(
        cleaned, matches, "+", reverse_output=True
    )
    if plus_value:
        return plus_value

    # Prose plus form, e.g. WHITE COLOR + LOGO PRINTED IN BLACK COLOR.
    plus_value = _extract_loose_plus_pair(cleaned, matches)
    if plus_value:
        return plus_value

    # --------------------------------------------------------
    # Otherwise first meaningful recognized compound/single color.
    # --------------------------------------------------------

    result = _normalize_color_name(
        matches[0][2]
    )

    if is_invalid_color(
        result
    ):
        return ""

    return result


# ============================================================
# SAFE WRAPPER
# ============================================================

def extract_color_safe(
    value: Any,
) -> str:
    """
    Safe dataframe / processor wrapper.

    IMPORTANT:
    This file intentionally returns "" for missing color.

    processor.py converts missing values to exact:
        NIL
    """

    try:

        result = extract_color(
            value
        )

        if is_invalid_color(
            result
        ):
            return ""

        return result

    except Exception:

        return ""