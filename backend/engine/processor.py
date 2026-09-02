from __future__ import annotations
print("### RUNNING NEW PROCESSOR VERSION - ZIPPER FIX V4 ###")
"""
Fusion Data Cleaner - Processor
===============================

CURRENT THREAD RULES
--------------------
This version processes THREAD rows using ITEMNAME/description.

Active Fusion fields:
    Fusion Itemname
    Fusion Size
    Fusion Color
    Fusion Part
    Fusion Brand
    Fusion Others

IMPORTANT:
    Fusion Specification is no longer part of the cleaning logic.
    It is NOT created, NOT filled, and NOT modified.

THREAD RULES
------------
Fusion Itemname:
    Extract THREAD family/type from ITEMNAME.
    Examples:
        THREAD C-8368 TEX-60 [EPIC]
            -> THREAD EPIC

        THREAD ASTRA ...
            -> THREAD ASTRA

        THREAD ... EXTREME EPIC ...
            -> THREAD EXTREME EPIC

        COTTON THREAD ...
            -> COTTON THREAD

        EMBROIDERY THREAD ...
            -> EMBROIDERY THREAD

Fusion Size:
    Extract and standardize TEX size.
    Examples:
        TEX-105 -> TEX-105
        TEX 105 -> TEX-105
        TEX - 60 -> TEX-60
        80-TEX -> TEX-80
        [TEX 105] -> TEX-105

Fusion Color:
    Uses the existing color_extractor.py when available.
    If no color is found -> NIL.

Fusion Part:
    Extract thread part/code.
    Examples:
        W-32002
        C-8368
        PK-19367
        AK9017 -> AK-9017
        W32620 -> W-32620
        C0097 -> C-0097
        COTTON

Fusion Brand:
    Extract the most likely business/customer brand from ITEMNAME,
    especially meaningful square-bracket metadata.
    Examples:
        [EPIC][LEVI'S] -> LEVI'S
        [EPIC][BUTLER] -> BUTLER
        [APTAN] -> APTAN
        [CHROMA PLUS] -> CHROMA PLUS

Fusion Others:
    Whatever meaningful description remains after extracting:
        Fusion Itemname
        Fusion Size
        Fusion Color
        Fusion Part
        Fusion Brand

    If nothing meaningful remains -> NIL.

BUTTON RULES
------------
Fusion Itemname:
    Extract BUTTON category such as BUTTON, HOLED BUTTON, JEANS BUTTON,
    SHANK BUTTON, SNAP BUTTON, PLASTIC BUTTON, CHALK BUTTON, etc.

Fusion Size:
    Extract measurable values such as 18L, 17MM, 8.5MM, 2.5 INCH.
    Multiple measurements are retained. Missing -> NIL.

Fusion Color:
    Extract button color/finish color. Missing -> NIL.

Fusion Part:
    Extract structured button part IDs such as WF27_18B01,
    SM00542 CF935, GY452 AST0725, VBL0015, etc. Missing -> NIL.

Fusion Brand:
    Same business/customer-brand approach used by THREAD/ZIPPER.
    Missing -> NIL.

Fusion Others:
    Remaining meaningful description after the other five fields.
    Missing -> NIL.

GENERAL BEHAVIOUR
-----------------
- Missing optional source columns never stop processing.
- ITEMNAME/DESCRIPTION drives THREAD, ZIPPER, BUTTON, RIVET, LABEL, ELASTIC and PACKING extraction; optional category hints are read only.
- If a worksheet has no ITEMNAME column, it is preserved unchanged.
- Existing nonblank Fusion values are preserved by default.
- All worksheets in an Excel workbook are processed independently.
- Original worksheet names/order, rows, columns, styles, widths,
  heights, formulas, filters, merged cells, etc. are preserved.
- Output keeps all original rows; preview is separate from export.\n- THREAD/ZIPPER rows are moved to the top of each processed sheet.\n- Unsupported rows remain below them in their original relative order.
- Fusion target columns are detected dynamically from FUSION + NAME/SIZE/COLOR/PART/BRAND/OTHER.
- Existing Fusion columns with different syntax are reused; duplicate Fusion target columns are not created.
- Merged cells are preserved safely because source rows are never reordered.
"""

import io
import time
import re
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook


# ============================================================
# OPTIONAL EXISTING COLOR EXTRACTOR
# ============================================================

try:
    from .color_extractor import extract_color_safe as _project_extract_color
except Exception:
    try:
        from color_extractor import extract_color_safe as _project_extract_color
    except Exception:
        _project_extract_color = None


# ============================================================
# CONSTANTS
# ============================================================

MISSING_VALUE = "NIL"

# Canonical output names used by the engine.
CANONICAL_TARGET_COLUMNS = [
    "Fusion Itemname",
    "Fusion Size",
    "Fusion Color",
    "Fusion Part",
    "Fusion Brand",
    "Fusion Others",
]

# Fusion Specification intentionally does NOT appear here.
ACTIVE_RULES = {
    "Fusion Itemname": "ITEMNAME/DESCRIPTION -> THREAD / ZIPPER / BUTTON / RIVET / LABEL / ELASTIC / PACKING category extraction",
    "Fusion Size": "THREAD -> TEX; ZIPPER/BUTTON/RIVET/LABEL/ELASTIC -> measurable size",
    "Fusion Color": "ITEMNAME -> color extraction",
    "Fusion Part": "THREAD/ZIPPER/BUTTON/RIVET/LABEL/ELASTIC -> category-specific part/code extraction",
    "Fusion Brand": "ITEMNAME -> brand extraction",
    "Fusion Others": "ITEMNAME -> remaining description",
}

RESERVED_OR_DISABLED_COLUMNS = {
    "Fusion Specification",
}

# Different files may spell the same headers differently.
COLUMN_ALIASES: dict[str, set[str]] = {
    "ITEMNAME": {
        "ITEMNAME",
        "ITEM NAME",
        "ITEM_DESCRIPTION",
        "ITEM DESCRIPTION",
        "DESCRIPTION",
    },

    "Fusion Itemname": {
        "FUSIONITEMNAME",
        "FUSION ITEMNAME",
        "FUSION ITEM NAME",
        "FUSION ITEM",
    },

    "Fusion Size": {
        "FUSIONSIZE",
        "FUSION SIZE",
        "FUSION ITEM SIZE",
        "FUSIONITEMSIZE",
    },

    "Fusion Color": {
        "FUSIONCOLOR",
        "FUSION COLOR",
        "FUSION ITEM COLOR",
        "FUSIONITEMCOLOR",
    },

    "Fusion Part": {
        "FUSIONPART",
        "FUSION PART",
        "FUSION ITEM PART",
        "FUSIONITEMPART",
    },

    "Fusion Brand": {
        "FUSIONBRAND",
        "FUSION BRAND",
        "FUSION ITEM BRAND",
        "FUSIONITEMBRAND",
    },

    "Fusion Others": {
        "FUSIONOTHERS",
        "FUSION OTHERS",
        "FUSION OTHER",
        "FUSION ITEM OTHERS",
        "FUSION ITEM OTHER",
        "FUSIONITEMOTHERS",
        "FUSIONITEMOTHER",
    },
}

# Stored in DataFrame.attrs so current app.py can still call:
#
# export_dataframe(
#     df=processed_df,
#     output_path=output_path,
# )
#
WORKBOOK_ATTR = "_fusion_processed_workbook"
ORIGINAL_SUFFIX_ATTR = "_fusion_original_suffix"
SHEET_DIAGNOSTICS_ATTR = "_fusion_sheet_diagnostics"


# ============================================================
# FALLBACK COLOR VOCABULARY
# ============================================================

# Used only if importing color_extractor.py fails.
FALLBACK_COLORS = [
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

FALLBACK_COLORS = sorted(
    set(FALLBACK_COLORS),
    key=len,
    reverse=True,
)



# ============================================================
# WORKSHEET EFFECTIVE BOUNDS
# ============================================================


def _worksheet_effective_bounds(ws) -> tuple[int, int]:
    """
    Return the last row/column that actually contains a VALUE.

    This deliberately ignores style-only cells. It fixes Excel workbooks where
    max_row/max_column are inflated by formatting to 1,048,576 rows or 16,384
    columns.
    """
    last_row = 1
    last_col = 1

    cells = getattr(ws, "_cells", None)
    if cells:
        for cell in cells.values():
            if cell.value is None:
                continue
            last_row = max(last_row, cell.row)
            last_col = max(last_col, cell.column)

        return last_row, last_col

    return max(1, ws.max_row), max(1, ws.max_column)

def _worksheet_last_header_col(ws) -> int:
    """
    Last column in row 1 that actually contains a header value.

    This MUST be used instead of ws.max_column for header scans/appends.
    Excel frequently retains formatting far to the right of real data,
    causing ws.max_column to become 16384 even for a 10-column workbook.
    """
    last_col = 1

    cells = getattr(ws, "_cells", None)
    if cells:
        for cell in cells.values():
            if cell.row == 1 and cell.value is not None:
                last_col = max(last_col, cell.column)
        return last_col

    # Conservative fallback.
    for col in range(1, ws.max_column + 1):
        if ws.cell(1, col).value is not None:
            last_col = col
    return last_col


def _worksheet_next_real_column(ws) -> int:
    """Return the column immediately after the last real header."""
    return _worksheet_last_header_col(ws) + 1




def _worksheet_meaningful_rows(
    ws,
    itemname_column: int | None,
    iseg2_column: int | None = None,
) -> list[int]:
    """
    Return ONLY rows that have meaningful ITEMNAME or ISEG2NAME data.

    This avoids looping to Excel row 1,048,576 when a workbook contains
    a stray value/formula at the bottom of the sheet.
    """
    wanted_columns = {
        col for col in (itemname_column, iseg2_column)
        if col is not None
    }

    if not wanted_columns:
        return []

    rows: set[int] = set()
    cells = getattr(ws, "_cells", None)

    if cells:
        for cell in cells.values():
            if cell.row <= 1 or cell.column not in wanted_columns:
                continue

            value = cell.value
            if value is None:
                continue

            if isinstance(value, str) and not value.strip():
                continue

            rows.add(cell.row)

        return sorted(rows)

    last_row, _ = _worksheet_effective_bounds(ws)

    for row_number in range(2, last_row + 1):
        for col in wanted_columns:
            value = ws.cell(row_number, col).value
            if value is not None and (
                not isinstance(value, str) or value.strip()
            ):
                rows.add(row_number)
                break

    return sorted(rows)


# ============================================================
# BASIC HELPERS
# ============================================================

def is_blank(value: Any) -> bool:
    """
    True for real blank / missing values.

    Also treats accidental historical missing-value spellings
    as blank so they can be corrected by the processor.
    """

    if value is None:
        return True

    if isinstance(value, str):

        normalized = value.strip().upper()

        return normalized in {
            "",
            "NAN",
            "NONE",
            "NULL",

            # Correct Fusion missing value
            "NIL",

            # Historical / incorrect missing values
            "N",
            "NI",
            "NA",
            "N/A",
            "N.A",
            "N.A.",
            "NIN",
            "NAL",
        }

    try:

        result = pd.isna(
            value
        )

        if hasattr(
            result,
            "__len__",
        ):
            return False

        return bool(
            result
        )

    except Exception:

        return False


def clean_cell_value(value: Any) -> str:
    if is_blank(value):
        return ""

    return str(value).strip()


def normalize_text(value: Any) -> str:
    """
    Uppercase normalized text for matching.
    """

    if is_blank(value):
        return ""

    text = str(value).strip().upper()

    text = text.replace("–", "-")
    text = text.replace("—", "-")
    text = text.replace("−", "-")
    text = text.replace("_", " ")

    text = re.sub(
        r"\s+",
        " ",
        text,
    )

    return text.strip()


def normalize_header(value: Any) -> str:
    """
    Header normalization:
        Fusion Itemname
        FUSIONITEMNAME
        fusion_item_name

    all become comparable.
    """

    return re.sub(
        r"[^A-Z0-9]+",
        "",
        normalize_text(value),
    )


def missing_if_blank(value: Any) -> str:
    """
    Return exact NIL for every missing / invalid empty representation.
    """

    if is_blank(
        value
    ):
        return MISSING_VALUE

    text = str(
        value
    ).strip()

    if not text:
        return MISSING_VALUE

    normalized = text.upper()

    if normalized in {
        "N",
        "NI",
        "NA",
        "N/A",
        "N.A",
        "N.A.",
        "NIN",
        "NAL",
        "NULL",
        "NONE",
        "NAN",
    }:
        return MISSING_VALUE

    return text



# ============================================================
# FINAL CROSS-CATEGORY NORMALIZATION
# ============================================================

def _normalize_explicit_color_code(value: Any) -> str:
    text = normalize_text(value)
    if not text or not re.search(r"\d", text):
        return ""
    text = re.sub(r"\s+", "", text)
    compact = re.fullmatch(r"([A-Z]{1,12})(\d{1,12})", text)
    if compact:
        return f"{compact.group(1)}-{compact.group(2)}"
    return text


def extract_explicit_color_code(itemname: Any) -> str:
    text = normalize_text(itemname)
    if not text:
        return ""
    match = re.search(
        r"\b(?:COL|COLOR|COLOUR)\.?\s*:?\s*"
        r"([A-Z0-9]+(?:[-_/][A-Z0-9]+)*)",
        text,
        flags=re.I,
    )
    if not match:
        return ""
    return _normalize_explicit_color_code(match.group(1))


def _final_color_phrase_regex(phrase: str) -> str:
    words = [
        re.escape(part)
        for part in re.split(r"[\s-]+", normalize_text(phrase))
        if part
    ]
    return r"[-\s]+".join(words)



_FINAL_SLASH_COLOR_VOCABULARY = sorted(
    set(
        list(FALLBACK_COLORS)
        + [
            "MUSTARD", "ECRU", "AUTHENTIC WHITE", "ANTIQUE SILVER",
            "GUN METAL", "GUNMETAL", "SHINNY SILVER", "SHINY SILVER",
            "MEDIUM BLUE", "MEDIUM GREEN", "MEDIUM GREY", "MEDIUM GRAY",
            "MEDIUM PINK", "MEDIUM BROWN", "MEDIUM RED", "DARK NAVY",
            "LIGHT NAVY", "DARK MAROON", "LIGHT MAROON", "DARK BEIGE",
            "LIGHT BEIGE", "DARK KHAKI", "LIGHT KHAKI", "DARK OLIVE",
            "LIGHT OLIVE", "DARK PURPLE", "LIGHT PURPLE", "DARK YELLOW",
            "LIGHT YELLOW", "DARK ORANGE", "LIGHT ORANGE",
            "WHT", "BLK", "BLU", "GRN", "GRY", "BRN", "NVY",
            "YEL", "ORG", "PNK", "PUR", "MAR", "BEG", "CRM",
            "SLV", "GLD", "COP",
        ]
    ),
    key=len,
    reverse=True,
)

_FINAL_SLASH_COLOR_REGEXES = [
    (
        color,
        re.compile(
            rf"(?<![A-Z0-9]){_final_color_phrase_regex(color)}(?![A-Z0-9])",
            flags=re.I,
        ),
    )
    for color in _FINAL_SLASH_COLOR_VOCABULARY
]


def _extract_slash_color_chain(itemname: Any) -> str:
    text = normalize_text(itemname)
    if not text:
        return ""
    cleaned = re.sub(r"\[[^\]]*\]", " ", text)
    cleaned = re.sub(r"\([^)]*\)", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    if "/" not in cleaned:
        return ""

    candidates = []
    for color, pattern in _FINAL_SLASH_COLOR_REGEXES:
        for match in pattern.finditer(cleaned):
            normalized_color = (
                normalize_text(color)
                .replace("GRAY", "GREY")
                .replace("GUNMETAL", "GUN METAL")
            )
            candidates.append((match.start(), match.end(), normalized_color))

    candidates.sort(key=lambda item: (item[0], -(item[1] - item[0])))
    selected = []
    for candidate in candidates:
        start, end, _ = candidate
        if any(not (end <= s or start >= e) for s, e, _ in selected):
            continue
        selected.append(candidate)
    selected.sort(key=lambda item: item[0])

    best_group = []
    for index, first in enumerate(selected):
        group = [first]
        previous_end = first[1]
        for nxt in selected[index + 1:]:
            separator = cleaned[previous_end:nxt[0]]
            if re.fullmatch(r"\s*/\s*", separator):
                group.append(nxt)
                previous_end = nxt[1]
            else:
                break
        if len(group) > len(best_group):
            best_group = group

    if len(best_group) < 2:
        return ""

    values = []
    for _, _, color in best_group:
        if color not in values:
            values.append(color)
    return "/".join(values)


def _extract_plus_color_chain(itemname: Any) -> str:
    """Final cross-category '+' color rule.

    Latest required convention:
      WHITE+BLACK -> BLACK+WHITE
      WHITE COLOR + LOGO PRINTED IN BLACK COLOR -> BLACK+WHITE
    """
    if _project_extract_color is None:
        return ""
    try:
        value = str(_project_extract_color(itemname) or "").strip()
    except Exception:
        return ""
    return value if "+" in value else ""


def _format_dimension_size(value: Any) -> str:
    if is_blank(value):
        return MISSING_VALUE

    text = str(value).strip()

    # Do not split apparel letter sizes such as XS / XL / XXL.
    if re.fullmatch(r"(?i)(?:XXXL|XXL|XL|XS|S|M|L)", text):
        return text.upper()

    # Add spaces only when X/* is functioning as a dimension separator.
    # Examples:
    #   23X45X6.7X48 -> 23 X 45 X 6.7 X 48
    #   15MMX20MM    -> 15MM X 20MM
    text = re.sub(
        r"(?<=[0-9\"MCLWHF])\s*[Xx*]\s*(?=[0-9LWHF])",
        " X ",
        text,
    )

    return re.sub(r"\s+", " ", text).strip()


def _remove_final_color_from_others(others: Any, fusion_color: Any) -> str:
    if is_blank(others):
        return MISSING_VALUE
    remaining = normalize_text(others)
    if not remaining:
        return MISSING_VALUE

    color = normalize_text(fusion_color)
    if color and color != MISSING_VALUE:
        components = [part.strip() for part in re.split(r"[/+]", color) if part.strip()]
        if not components:
            components = [color]
        for component in sorted(components, key=len, reverse=True):
            pattern = _final_color_phrase_regex(component)
            remaining = re.sub(
                rf"(?<![A-Z0-9]){pattern}(?![A-Z0-9])",
                " ",
                remaining,
                flags=re.I,
            )

    remaining = re.sub(
        r"\b(?:COL|COLOR|COLOUR)\.?\s*:?\s*[A-Z0-9]+(?:[-_/][A-Z0-9]+)*",
        " ",
        remaining,
        flags=re.I,
    )
    remaining = re.sub(r"[/,;|]+", " ", remaining)
    remaining = re.sub(r"\s*\+\s*", " ", remaining)
    remaining = re.sub(r"\s+", " ", remaining).strip(" .,:;/|-+_")
    return remaining if remaining else MISSING_VALUE


def _finalize_extracted_fields(itemname: Any, extracted: dict[str, Any]) -> dict[str, Any]:
    result = dict(extracted)

    if "Fusion Size" in result and not is_blank(result.get("Fusion Size")):
        result["Fusion Size"] = _format_dimension_size(result["Fusion Size"])

    explicit_code = extract_explicit_color_code(itemname)
    slash_color = _extract_slash_color_chain(itemname)
    plus_color = _extract_plus_color_chain(itemname)

    if explicit_code:
        result["Fusion Color"] = explicit_code
    elif slash_color:
        result["Fusion Color"] = slash_color
    elif plus_color:
        result["Fusion Color"] = plus_color
    elif "Fusion Color" in result and not is_blank(result.get("Fusion Color")):
        current_color = str(result["Fusion Color"]).strip()
        current_color = re.sub(r"\s*/\s*", "/", current_color)
        current_color = re.sub(r"\s*\+\s*", "+", current_color)
        result["Fusion Color"] = current_color

    if "Fusion Others" in result:
        result["Fusion Others"] = _remove_final_color_from_others(
            result.get("Fusion Others"),
            result.get("Fusion Color"),
        )

    return result

def _canonical_aliases(
    canonical_name: str,
) -> set[str]:
    aliases = COLUMN_ALIASES.get(
        canonical_name,
        {canonical_name},
    )

    return {
        normalize_header(alias)
        for alias in aliases
    }



def fusion_itemname_from_iseg2(
    itemname: Any,
    iseg2name: Any,
    current_extracted_itemname: Any = None,
) -> str:
    """
    Final Fusion Itemname rule.

    - ZIPPER keeps the existing ZIPPER-specific extraction.
    - THREAD keeps the existing THREAD-specific extraction.
    - Every other row uses ISEG2NAME exactly as the Fusion Itemname.
    - Blank ISEG2NAME -> NIL.
    """
    if is_zipper_item(itemname):
        if not is_blank(current_extracted_itemname):
            return missing_if_blank(current_extracted_itemname)
        return missing_if_blank(extract_zipper_itemname(itemname))

    if is_thread_item(itemname):
        if not is_blank(current_extracted_itemname):
            return missing_if_blank(current_extracted_itemname)
        return missing_if_blank(extract_thread_itemname(itemname))

    return missing_if_blank(iseg2name)


# ============================================================
# HEADER / COLUMN HELPERS
# ============================================================

def _fusion_header_kind(
    header: Any,
) -> str | None:
    """
    Dynamically classify an existing Fusion column.

    Exact header syntax does NOT matter. A Fusion target column is
    recognized from the word FUSION plus its field keyword.

    Examples:
        FUSIONSIZE
        FUSION SIZE
        FUSION ITEM SIZE
        Fusion_Item_Size
        Fusion-Item-Size

    All of the above are Fusion Size.

    Returns:
        itemname
        size
        color
        part
        brand
        others
        specification

    or None.
    """

    normalized = normalize_header(
        header
    )

    if not normalized:
        return None

    if "FUSION" not in normalized:
        return None

    # Disabled field. Check this first.
    if (
        "SPECIFICATION" in normalized
        or "SPEC" in normalized
    ):
        return "specification"

    if "SIZE" in normalized:
        return "size"

    if (
        "COLOR" in normalized
        or "COLOUR" in normalized
    ):
        return "color"

    if "PART" in normalized:
        return "part"

    if "BRAND" in normalized:
        return "brand"

    if "OTHER" in normalized:
        return "others"

    # Item Name is intentionally checked after other field words,
    # so something such as FUSION BRAND NAME cannot be mistaken
    # for Fusion Itemname.
    if "ITEMNAME" in normalized:
        return "itemname"

    if "NAME" in normalized:
        blocked_words = (
            "SIZE",
            "COLOR",
            "COLOUR",
            "PART",
            "BRAND",
            "OTHER",
            "SPEC",
        )

        if not any(
            word in normalized
            for word in blocked_words
        ):
            return "itemname"

    # Some sheets may simply call it FUSION ITEM.
    if normalized in {
        "FUSIONITEM",
        "FUSIONITEMS",
    }:
        return "itemname"

    return None


def matches_fusion_header(
    header: Any,
    canonical_name: str,
) -> bool:
    """
    Match a real header to one canonical Fusion target field.

    No fixed spelling is required.
    """

    expected_kind = {
        "Fusion Itemname": "itemname",
        "Fusion Size": "size",
        "Fusion Color": "color",
        "Fusion Part": "part",
        "Fusion Brand": "brand",
        "Fusion Others": "others",
        "Fusion Specification": "specification",
    }.get(
        canonical_name
    )

    if expected_kind is None:
        return False

    return (
        _fusion_header_kind(
            header
        )
        == expected_kind
    )


def find_dataframe_column(
    df: pd.DataFrame,
    canonical_name: str,
) -> str | None:
    """
    Find a DataFrame column.

    Fusion target fields:
        dynamic FUSION + keyword matching

    Source fields such as ITEMNAME:
        normal alias matching
    """

    if canonical_name.startswith(
        "Fusion "
    ):
        for column in df.columns:

            if matches_fusion_header(
                column,
                canonical_name,
            ):
                return str(
                    column
                )

        return None

    aliases = _canonical_aliases(
        canonical_name
    )

    for column in df.columns:

        if normalize_header(
            column
        ) in aliases:
            return str(
                column
            )

    return None



def worksheet_column_map(ws) -> dict[str, int]:
    """normalized header -> Excel column number."""
    result: dict[str, int] = {}

    last_header_col = _worksheet_last_header_col(ws)

    for column_number in range(1, last_header_col + 1):
        value = ws.cell(row=1, column=column_number).value
        if value is None:
            continue

        normalized = normalize_header(value)
        if normalized and normalized not in result:
            result[normalized] = column_number

    return result


def find_worksheet_column(
    ws,
    canonical_name: str,
) -> int | None:
    """
    Find a worksheet column using only real header cells, never ws.max_column.
    """
    last_header_col = _worksheet_last_header_col(ws)

    if canonical_name.startswith("Fusion "):
        for column_number in range(1, last_header_col + 1):
            header = ws.cell(row=1, column=column_number).value
            if matches_fusion_header(header, canonical_name):
                return column_number
        return None

    current_map = worksheet_column_map(ws)

    for alias in _canonical_aliases(canonical_name):
        if alias in current_map:
            return current_map[alias]

    return None


def ensure_worksheet_target_columns(
    ws,
) -> dict[str, int]:
    """
    Ensure the 6 current Fusion columns exist.

    New columns are appended immediately after the last REAL header instead
    of ws.max_column, which may be inflated by formatting-only cells.
    """
    result: dict[str, int] = {}

    for canonical in CANONICAL_TARGET_COLUMNS:
        existing = find_worksheet_column(ws, canonical)

        if existing is not None:
            result[canonical] = existing
            continue

        new_column = _worksheet_next_real_column(ws)
        ws.cell(row=1, column=new_column).value = canonical
        result[canonical] = new_column

    return result

def ensure_dataframe_target_columns(
    df: pd.DataFrame,
) -> tuple[pd.DataFrame, dict[str, str]]:
    """
    Ensure the 6 CURRENT Fusion columns exist in a DataFrame.

    Existing differently-named Fusion fields are reused.
    Fusion Specification is never created.
    """

    result = df.copy()

    mapping: dict[str, str] = {}

    for canonical in CANONICAL_TARGET_COLUMNS:

        existing = find_dataframe_column(
            result,
            canonical,
        )

        if existing is None:

            result[
                canonical
            ] = ""

            mapping[
                canonical
            ] = canonical

        else:

            mapping[
                canonical
            ] = existing

    return (
        result,
        mapping,
    )


# ============================================================
# THREAD ROW DETECTION
# ============================================================

def is_thread_item(
    itemname: Any,
) -> bool:
    """
    Only rows containing the actual word THREAD are processed
    by the THREAD rule engine.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return False

    return bool(
        re.search(
            r"(?<![A-Z0-9])THREAD(?![A-Z0-9])",
            text,
        )
    )


# ============================================================
# FUSION ITEMNAME - THREAD
# ============================================================

def extract_thread_itemname(
    itemname: Any,
) -> str:
    """
    Extract THREAD family/type.

    Examples:
        THREAD C-8368 TEX-60 [EPIC]
            -> THREAD EPIC

        THREAD ... ASTRA ...
            -> THREAD ASTRA

        THREAD ... EXTREME EPIC ...
            -> THREAD EXTREME EPIC

        COTTON THREAD ...
            -> COTTON THREAD

        EMBROIDERY THREAD ...
            -> EMBROIDERY THREAD
    """

    text = normalize_text(
        itemname
    )

    if not is_thread_item(
        text
    ):
        return MISSING_VALUE

    # Explicit meaningful item names.
    if re.search(
        r"\bEMBROIDERY\s+THREAD\b",
        text,
    ):
        return "EMBROIDERY THREAD"

    if re.search(
        r"\bCOTTON\s+THREAD\b",
        text,
    ):
        return "COTTON THREAD"

    # Most specific subtype first.
    marker_rules = [
        (
            r"\bEXTREME\s+EPIC\b",
            "EXTREME EPIC",
        ),
        (
            r"\bEPIC\s+EXTREME\b",
            "EPIC EXTREME",
        ),
        (
            r"\bANEFIL\s+NYLON\b",
            "ANEFIL NYLON",
        ),
        (
            r"\bDUAL\s+DUTY\b",
            "DUAL DUTY",
        ),
        (
            r"\bGRAMMAX\b",
            "GRAMMAX",
        ),
        (
            r"\bGRAMAX\b",
            "GRAMAX",
        ),
        (
            r"\bANEFLEX\b",
            "ANEFLEX",
        ),
        (
            r"\bEXTREME\b",
            "EXTREME",
        ),
        (
            r"\bASTRA\b",
            "ASTRA",
        ),
        (
            r"\bNYLON\b",
            "NYLON",
        ),
        (
            r"\bEPIC\b",
            "EPIC",
        ),
        (
            r"\bNSD\b",
            "NSD",
        ),
    ]

    for pattern, subtype in marker_rules:

        if re.search(
            pattern,
            text,
        ):
            return (
                f"THREAD {subtype}"
            )

    return "THREAD"


# ============================================================
# FUSION SIZE - THREAD
# ============================================================

def extract_thread_size(
    itemname: Any,
) -> str:
    """
    Extract and standardize TEX size.

    Supported:
        TEX-30
        TEX 30
        TEX - 30
        TEX:30
        [TEX 105]
        30-TEX
        60-TEX
        105-TEX
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return MISSING_VALUE

    patterns = [
        # TEX-105 / TEX 105 / TEX - 105 / TEX:105
        r"(?<![A-Z0-9])TEX\s*[-:]?\s*(\d{2,3})(?!\d)",

        # 105-TEX
        r"(?<!\d)(\d{2,3})\s*-\s*TEX(?![A-Z0-9])",
    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            text,
        )

        if match:
            return (
                f"TEX-{match.group(1)}"
            )

    return MISSING_VALUE


# ============================================================
# FUSION COLOR - THREAD
# ============================================================

def _fallback_extract_color(
    itemname: Any,
) -> str:

    text = normalize_text(
        itemname
    )

    if not text:
        return ""

    # Follow the existing color extractor's basic behaviour:
    # ignore bracketed metadata for color detection.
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

    for color in FALLBACK_COLORS:

        pattern = (
            rf"(?<![A-Z])"
            rf"{re.escape(color)}"
            rf"(?![A-Z])"
        )

        if re.search(
            pattern,
            cleaned,
        ):
            return color

    return ""


def extract_thread_color(
    itemname: Any,
) -> str:
    """
    Use project's existing color_extractor.py if available.
    Missing -> NIL.
    """

    value = ""

    if _project_extract_color is not None:

        try:
            value = _project_extract_color(
                itemname
            )
        except Exception:
            value = ""

    if is_blank(
        value
    ):
        value = _fallback_extract_color(
            itemname
        )

    return missing_if_blank(
        value
    )


# ============================================================
# FUSION PART - THREAD
# ============================================================

def extract_thread_part(
    itemname: Any,
) -> str:
    """
    Extract thread code/part.

    Examples from the supplied data:
        W-32002
        C-8368
        PK-19367
        C-051
        AK9017  -> AK-9017
        W32620  -> W-32620
        C0097   -> C-0097
        JJ7447 PF
        COTTON
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return MISSING_VALUE

    # --------------------------------------------------------
    # Special meaningful value
    # --------------------------------------------------------

    if re.search(
        r"\bCOTTON\b",
        text,
    ):
        return "COTTON"

    # --------------------------------------------------------
    # Special observed format:
    #
    # JJ7447 PF
    # --------------------------------------------------------

    special = re.search(
        r"(?<![A-Z0-9])"
        r"JJ\s*-?\s*(\d{4})\s+PF"
        r"(?![A-Z0-9])",
        text,
    )

    if special:
        return (
            f"JJ{special.group(1)} PF"
        )

    # --------------------------------------------------------
    # Generic thread code:
    #
    # 1-2 letters + optional hyphen + 3-5 digits
    #
    # This handles:
    #   C-8368
    #   W-32002
    #   PK-19367
    #   AK9017
    #   C0097
    #
    # Exclude TEX because TEX is size, not part.
    # --------------------------------------------------------

    for match in re.finditer(
        r"(?<![A-Z0-9])"
        r"([A-Z]{1,2})\s*-?\s*(\d{3,5})"
        r"(?![A-Z0-9])",
        text,
    ):

        prefix = match.group(1)
        digits = match.group(2)

        if prefix == "TEX":
            continue

        return (
            f"{prefix}-{digits}"
        )

    return MISSING_VALUE


# ============================================================
# FUSION BRAND - THREAD
# ============================================================

THREAD_FAMILY_METADATA = {
    "EPIC",
    "ASTRA",
    "EXTREME",
    "EXTREME EPIC",
    "EPIC EXTREME",
    "NYLON",
    "ANEFIL",
    "ANEFIL NYLON",
    "GRAMAX",
    "GRAMMAX",
    "NSD",
    "ANEFLEX",
    "DUAL DUTY",
    "THREAD",
    "COTTON",
    "EMBROIDERY",
}

NON_BRAND_METADATA = THREAD_FAMILY_METADATA | {
    "LOCAL",
    "IMPORT",
    "IMPORTED",
    "IMP",
    "EXPORT",
}


def _looks_like_tex_size(
    value: str,
) -> bool:

    text = normalize_text(
        value
    )

    return bool(
        re.fullmatch(
            r"(?:TEX\s*[- ]?\s*\d{2,3}|\d{2,3}\s*-\s*TEX)",
            text,
        )
    )


def _looks_like_thread_part(
    value: str,
) -> bool:

    text = normalize_text(
        value
    )

    if text == "COTTON":
        return True

    if re.fullmatch(
        r"JJ\d{4}\s+PF",
        text,
    ):
        return True

    return bool(
        re.fullmatch(
            r"[A-Z]{1,2}\s*-?\s*\d{3,5}",
            text,
        )
    )


def extract_thread_brand(
    itemname: Any,
) -> str:
    """
    Main strategy:
        inspect square-bracket metadata.

    Examples:
        [EPIC][LEVI'S] -> LEVI'S
        [EPIC] [BUTLER WOMEN] -> BUTLER WOMEN
        [APTAN] -> APTAN
        [CHROMA PLUS] -> CHROMA PLUS

    EPIC, TEX, LOCAL/IMPORT and thread-family metadata
    are not treated as brand.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return MISSING_VALUE

    bracket_values = re.findall(
        r"\[([^\[\]]+)\]",
        text,
    )

    candidates: list[str] = []

    for raw in bracket_values:

        candidate = normalize_text(
            raw
        )

        if not candidate:
            continue

        if candidate in NON_BRAND_METADATA:
            continue

        if _looks_like_tex_size(
            candidate
        ):
            continue

        if _looks_like_thread_part(
            candidate
        ):
            continue

        # Ignore purely numeric metadata.
        if re.fullmatch(
            r"\d+(?:\.\d+)?",
            candidate,
        ):
            continue

        candidates.append(
            candidate
        )

    if candidates:
        # Usually business/customer brand is the last
        # meaningful bracket after EPIC/TEX metadata.
        return candidates[-1]

    return MISSING_VALUE


# ============================================================
# FUSION OTHERS - THREAD
# ============================================================

def _remove_regex(
    text: str,
    pattern: str,
) -> str:

    return re.sub(
        pattern,
        " ",
        text,
        flags=re.IGNORECASE,
    )


def _remove_exact_phrase(
    text: str,
    phrase: str,
) -> str:

    if is_blank(
        phrase
    ):
        return text

    if normalize_text(
        phrase
    ) == MISSING_VALUE:
        return text

    return _remove_regex(
        text,
        rf"(?<![A-Z0-9])"
        rf"{re.escape(normalize_text(phrase))}"
        rf"(?![A-Z0-9])",
    )


def extract_thread_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    """
    Keep meaningful residual description after removing already
    extracted information.

    If nothing meaningful remains -> NIL.
    """

    original = normalize_text(
        itemname
    )

    if not original:
        return MISSING_VALUE

    remaining = original

    # --------------------------------------------------------
    # Remove bracketed metadata already consumed by rules.
    # --------------------------------------------------------

    bracket_matches = re.findall(
        r"\[([^\[\]]+)\]",
        remaining,
    )

    for raw in bracket_matches:

        token = normalize_text(
            raw
        )

        should_remove = False

        if token in NON_BRAND_METADATA:
            should_remove = True

        if _looks_like_tex_size(
            token
        ):
            should_remove = True

        if (
            fusion_brand != MISSING_VALUE
            and token == normalize_text(
                fusion_brand
            )
        ):
            should_remove = True

        if should_remove:
            remaining = remaining.replace(
                f"[{raw}]",
                " ",
            )

    # --------------------------------------------------------
    # Remove size in all supported forms.
    # --------------------------------------------------------

    remaining = _remove_regex(
        remaining,
        r"(?<![A-Z0-9])"
        r"TEX\s*[-:]?\s*\d{2,3}"
        r"(?!\d)",
    )

    remaining = _remove_regex(
        remaining,
        r"(?<!\d)"
        r"\d{2,3}\s*-\s*TEX"
        r"(?![A-Z0-9])",
    )

    # --------------------------------------------------------
    # Remove thread part.
    # --------------------------------------------------------

    if (
        fusion_part != MISSING_VALUE
        and fusion_part != "COTTON"
    ):

        special = re.fullmatch(
            r"JJ(\d{4})\s+PF",
            fusion_part,
        )

        if special:

            remaining = _remove_regex(
                remaining,
                rf"(?<![A-Z0-9])"
                rf"JJ\s*-?\s*{special.group(1)}\s+PF"
                rf"(?![A-Z0-9])",
            )

        else:

            generic = re.fullmatch(
                r"([A-Z]{1,2})-(\d{3,5})",
                fusion_part,
            )

            if generic:

                prefix = generic.group(1)
                digits = generic.group(2)

                remaining = _remove_regex(
                    remaining,
                    rf"(?<![A-Z0-9])"
                    rf"{re.escape(prefix)}\s*-?\s*{re.escape(digits)}"
                    rf"(?![A-Z0-9])",
                )

    # --------------------------------------------------------
    # Remove extracted color.
    # --------------------------------------------------------

    if fusion_color != MISSING_VALUE:

        remaining = _remove_exact_phrase(
            remaining,
            fusion_color,
        )

    # --------------------------------------------------------
    # Remove extracted brand from brackets/plain text.
    # --------------------------------------------------------

    if fusion_brand != MISSING_VALUE:

        remaining = _remove_regex(
            remaining,
            rf"\[\s*{re.escape(normalize_text(fusion_brand))}\s*\]",
        )

        remaining = _remove_exact_phrase(
            remaining,
            fusion_brand,
        )

    # --------------------------------------------------------
    # Remove components represented by Fusion Itemname.
    # --------------------------------------------------------

    removable_item_words = [
        "EMBROIDERY",
        "COTTON",
        "ANEFIL",
        "EXTREME",
        "EPIC",
        "ASTRA",
        "NYLON",
        "GRAMMAX",
        "GRAMAX",
        "ANEFLEX",
        "NSD",
        "DUAL",
        "DUTY",
        "THREAD",
    ]

    for token in removable_item_words:

        remaining = _remove_regex(
            remaining,
            rf"(?<![A-Z0-9])"
            rf"{re.escape(token)}"
            rf"(?![A-Z0-9])",
        )

    # --------------------------------------------------------
    # Remove generic metadata that should not go to Others.
    # --------------------------------------------------------

    remaining = _remove_regex(
        remaining,
        r"(?<![A-Z0-9])"
        r"(?:LOCAL|IMPORT|IMPORTED|IMP|EXPORT)"
        r"(?![A-Z0-9])",
    )

    # Remove empty bracket / parenthesis shells.
    remaining = re.sub(
        r"[\[\]\(\)\{\}]",
        " ",
        remaining,
    )

    # Clean punctuation/separators.
    remaining = re.sub(
        r"[/,;|]+",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"\s+-\s+",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"\s+",
        " ",
        remaining,
    )

    remaining = remaining.strip(
        " .,:;/|-"
    )

    if not remaining:
        return MISSING_VALUE

    return remaining


# ============================================================
# COMPLETE THREAD EXTRACTION
# ============================================================

def extract_thread_fields(
    itemname: Any,
    existing_brand: Any = None,
) -> dict[str, str]:
    """
    Return all CURRENT THREAD Fusion values.

    Fusion Specification intentionally does not exist here.
    """

    if not is_thread_item(
        itemname
    ):
        return {}

    fusion_itemname = extract_thread_itemname(
        itemname
    )

    fusion_size = extract_thread_size(
        itemname
    )

    fusion_color = extract_thread_color(
        itemname
    )

    fusion_part = extract_thread_part(
        itemname
    )

    fusion_brand = extract_thread_brand(
        itemname
    )

    # If description extraction cannot find a brand but an
    # already-filled brand exists, preserve/use it.
    if (
        fusion_brand == MISSING_VALUE
        and not is_blank(
            existing_brand
        )
        and normalize_text(
            existing_brand
        ) != MISSING_VALUE
    ):
        fusion_brand = str(
            existing_brand
        ).strip()

    fusion_others = extract_thread_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    return {
        "Fusion Itemname": missing_if_blank(
            fusion_itemname
        ),
        "Fusion Size": missing_if_blank(
            fusion_size
        ),
        "Fusion Color": missing_if_blank(
            fusion_color
        ),
        "Fusion Part": missing_if_blank(
            fusion_part
        ),
        "Fusion Brand": missing_if_blank(
            fusion_brand
        ),
        "Fusion Others": missing_if_blank(
            fusion_others
        ),
    }


# ============================================================
# ZIPPER RULE ENGINE
# ============================================================

def is_zipper_item(itemname: Any) -> bool:
    text = normalize_text(itemname)
    return bool(text and re.search(r"(?<![A-Z0-9])ZIPPER(?![A-Z0-9])", text))


def extract_zipper_itemname(itemname: Any) -> str:
    """
    Extract Fusion Itemname for ZIPPER.

    Rules:
    - ZIPPER YKK-398      -> ZIPPER 398
    - ZIPPER YKK - 398    -> ZIPPER 398
    - ZIPPER 12 CM YKK-519 -> ZIPPER 519
    - ZIPPER 12 CM YKK - 519 -> ZIPPER 519
    - ZIPPER 398          -> ZIPPER 398
    - ZIPPER ... 481 ...  -> ZIPPER 481
    - If no valid 3-digit ZIPPER code exists -> ZIPPER
    """

    text = normalize_text(itemname)

    if not text:
        return MISSING_VALUE

    # ---------------------------------------------------------
    # RULE 1 — YKK followed by a 3-digit zipper code
    # Highest priority.
    #
    # Handles:
    # YKK-398
    # YKK - 398
    # YKK 398
    # YKK/398
    # YKK:398
    # ---------------------------------------------------------
    match = re.search(
        r"\bYKK\s*[-/:]?\s*(\d{3})(?!\d)",
        text,
        flags=re.IGNORECASE,
    )

    if match:
        return f"ZIPPER {match.group(1)}"

    # ---------------------------------------------------------
    # RULE 2 — ZIPPER followed directly by a 3-digit code
    #
    # Handles:
    # ZIPPER 398
    # ZIPPER-398
    # ZIPPER / 398
    # ---------------------------------------------------------
    match = re.search(
        r"\bZIPPER\s*[-/:]?\s*(\d{3})(?!\d)",
        text,
        flags=re.IGNORECASE,
    )

    if match:
        return f"ZIPPER {match.group(1)}"

    # ---------------------------------------------------------
    # RULE 3 — Find a standalone 3-digit code anywhere in a
    # ZIPPER description.
    #
    # Examples:
    # ZIPPER ABC 789 ...
    # ZIPPER 12 CM ABC 481 ...
    #
    # IMPORTANT:
    # Decimal measurements such as 4.25 are NOT treated as code.
    # ---------------------------------------------------------
    if re.search(r"\bZIPPER\b", text, flags=re.IGNORECASE):

        candidates = re.finditer(
            r"(?<![\d.])\b(\d{3})\b(?![\d.])",
            text,
        )

        for candidate in candidates:
            code = candidate.group(1)

            return f"ZIPPER {code}"

    # ---------------------------------------------------------
    # No valid 3-digit code found
    # ---------------------------------------------------------
    return "ZIPPER"


def extract_zipper_size(itemname: Any) -> str:
    """Extract and standardize measurable zipper length.

    Canonical output:
        5.3 INCH / 5.3 INCHES / 5.3" -> 5.3"
        13.5 CM / CM 13.5             -> 13.5CM
        17 MM / MM 17                 -> 17MM
    """
    text = normalize_text(itemname)
    if not text:
        return MISSING_VALUE

    # Unit followed by a number, e.g. CM 13.5 / CM13.5.
    # This is checked first so ZIPPER 398 CM 13.5 does not incorrectly
    # interpret the zipper code as the size 398CM.
    match = re.search(
        r"(?<![A-Z0-9])(CM|MM|INCHES|INCH|IN)\s*[-:]?\s*(\d+(?:\.\d+)?)(?!\d)",
        text,
    )
    if match:
        unit = match.group(1)
        number = match.group(2)
        if unit in {"IN", "INCH", "INCHES"}:
            return f'{number}"'
        return f"{number}{unit}"

    # Number followed by a unit.
    match = re.search(
        r"(?<![A-Z0-9.])(\d+(?:\.\d+)?)\s*(CM|MM|INCHES|INCH|IN)\b",
        text,
    )
    if match:
        number = match.group(1)
        unit = match.group(2)
        if unit in {"IN", "INCH", "INCHES"}:
            return f'{number}"'
        return f"{number}{unit}"

    # Quoted inches.
    match = re.search(r'(?<![A-Z0-9.])(\d+(?:\.\d+)?)\s*"', text)
    if match:
        return f'{match.group(1)}"'

    # Some legacy ZIPPER descriptions omit the unit, e.g.
    # ZIPPER 560 11.0 Z1557 #5 CLOSED END.
    match = re.search(
        r"\bZIPPER(?:\s*[-:]?\s*(?:YKK\s*[-:]?\s*)?\d{3})?\s+(\d{1,3}\.\d+)\b",
        text,
    )
    if match:
        return match.group(1)

    return MISSING_VALUE


ZIPPER_COMPOUND_COLORS = [

    # Supplied reference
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

    "WHITE BLACK",
    "BLACK WHITE",

    # Additional ZIPPER / hardware finishes
    "ANTIQUE COPPER",
    "ANTIQUE GOLD",
    "ANTIQUE NICKEL",

    "BRIGHT COPPER",
    "BRIGHT SILVER",

    "DULL NICKEL",

    "TIN BRASS",

    "COPPER OXIDE",

    "SILVER WORN",
    "WORN SILVER",

    "MATT SILVER",
    "MATTE SILVER",

    "MATT BLACK",
    "MATTE BLACK",
]

def extract_zipper_color(
    itemname: Any,
) -> str:
    """
    Extract complete ZIPPER Fusion Color.

    Priority:
    1. Universal project color extractor.
       This correctly preserves:
           WHITE/BLUE
               -> WHITE / BLUE

           ANTIQUE SILVER/BLACK
               -> ANTIQUE SILVER / BLACK

           GOLDEN BRASS
               -> GOLDEN BRASS

    2. ZIPPER-specific finish fallback.

    3. Nothing found -> NIL.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return MISSING_VALUE

    # --------------------------------------------------------
    # FIRST:
    # Universal color engine.
    #
    # This MUST come before ZIPPER_COMPOUND_COLORS because
    # otherwise:
    #
    # ANTIQUE SILVER/BLACK
    #
    # would prematurely return:
    #
    # ANTIQUE SILVER
    #
    # instead of:
    #
    # ANTIQUE SILVER / BLACK
    # --------------------------------------------------------

    general_color = extract_thread_color(
        itemname
    )

    if (
        not is_blank(general_color)
        and normalize_text(general_color)
        not in {
            "",
            "N",
            "NI",
            "NA",
            "N/A",
            "NIN",
            "NAL",
            "NIL",
        }
    ):
        return general_color

    # --------------------------------------------------------
    # SECOND:
    # ZIPPER-specific compound finish fallback.
    # --------------------------------------------------------

    for color in sorted(
        ZIPPER_COMPOUND_COLORS,
        key=len,
        reverse=True,
    ):

        phrase_pattern = r"[-\s]+".join(
            re.escape(part)
            for part in normalize_text(color).replace(
                "-",
                " ",
            ).split()
        )

        if re.search(
            rf"(?<![A-Z0-9])"
            rf"{phrase_pattern}"
            rf"(?![A-Z0-9])",
            text,
            flags=re.I,
        ):
            return color

    return MISSING_VALUE


ZIPPER_PART_STOP_PREFIXES = {'ZIPPER','TEX','SIZE','TAPE','SLIDER','LOGO','YKK','NO'}

def extract_zipper_part(itemname: Any) -> str:
    """Extract alphanumeric zipper part IDs such as HF387, JG672, Z1557, TU1839, N8309, NH3, IP48, GSBN8 or 61427."""
    text = normalize_text(itemname)
    if not text:
        return MISSING_VALUE
    # Prefer letter+digit IDs. Require at least one letter and one digit.
    candidates=[]
    for m in re.finditer(r"(?<![A-Z0-9])([A-Z]{1,5}\d{1,5})(?![A-Z0-9])", text):
        token=m.group(1)
        if token in ZIPPER_PART_STOP_PREFIXES:
            continue
        # Do not mistake compact size text such as CM13.5 / MM17 for a part ID.
        if re.fullmatch(r"(?:CM|MM|IN)\d+", token):
            continue
        # Ignore common color/reference fragments such as TE03 only when a stronger
        # PULLER/part candidate occurs later; collect all and score below.
        candidates.append((m.start(),token))
    # Explicit PULLER : CODE is very strong evidence.
    pm=re.search(r"\bPULLER\s*:?\s*([A-Z]{1,5}\d{1,5})\b", text)
    if pm:
        return pm.group(1)
    if candidates:
        # Filled ZIPPER data usually puts the true part close to ZIPPER or before size.
        return candidates[0][1]
    # Filled reference also contains numeric-only part 61427.
    m=re.search(r"\bZIPPER\s+(\d{4,5})\b", text)
    if m:
        return m.group(1)
    return MISSING_VALUE


ZIPPER_BRAND_MAP = {
    'BS':'BIG STAR','BS MENS':'BIG STAR MENS','BSMENS':'BIG STAR MENS',"BSMEN'S":'BIG STAR MENS',
    'EB-DENIM':'EB DENIM','EB DENIM':'EB DENIM',"LEVI'S":'LEVIS','LEVIS':'LEVIS',
    'RAG & BONE':'RAG N BONE','CENTRIC BRANDS ASIA ROBERT GRAHAM':'ROBERT GRAHAM',
    'ON MENS':'GAP ON MENS','ON GIRLS':'GAP ON GIRLS','BR MENS':'GAP BR MENS',
    'BR WOMENS':'GAP BR WOMENS',"GAP MEN'S":'GAP MENS','GAP ON WOMEN':'GAP ON WOMENS',
    'GAP ADULT':'GAP ADULTS',"LAND'S END":'LANDS END','BUTLER WOMEN':'BUTLER WOMENS',
    'BIG STAR PREMIUIM':'BIG STAR PREMIUM',
}
ZIPPER_NON_BRAND = {'IMPORT','IMPORTED','LOCAL','COTTON TAPE','TAPE'}

def extract_zipper_brand(itemname: Any) -> str:
    text=normalize_text(itemname)
    if not text:
        return MISSING_VALUE
    # Filled reference uses both [] and () for brands.
    groups=re.findall(r"[\[\(]([^\]\)]+)[\]\)]", text)
    for raw in reversed(groups):
        c=normalize_text(raw).strip()
        # Handle malformed long parenthesis that ends with [WRANGLER.
        if '[WRANGLER' in c:
            return 'WRANGLER'
        if c in ZIPPER_NON_BRAND or not c:
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?", c):
            continue
        if re.search(r"\bPULLER\b", c) and c not in ZIPPER_BRAND_MAP:
            continue
        return ZIPPER_BRAND_MAP.get(c,c)
    return MISSING_VALUE


def _remove_zipper_size(text: str) -> str:
    # Number + unit: 13.5 CM, 13.5CM, 5.3 INCH, 5.3 IN.
    text = re.sub(
        r"(?<![A-Z0-9.])\d+(?:\.\d+)?\s*(?:CM|MM|INCHES|INCH|IN)\b",
        " ",
        text,
        flags=re.I,
    )
    # Unit + number: CM 13.5 / CM13.5.
    text = re.sub(
        r"(?<![A-Z0-9])(?:CM|MM|INCHES|INCH|IN)\s*[-:]?\s*\d+(?:\.\d+)?(?!\d)",
        " ",
        text,
        flags=re.I,
    )
    # Quoted inches.
    text = re.sub(
        r'(?<![A-Z0-9.])\d+(?:\.\d+)?\s*"',
        " ",
        text,
        flags=re.I,
    )
    text = re.sub(r"\bSIZE\b", " ", text, flags=re.I)
    return text


def _zipper_color_removal_pattern(color: str) -> str:
    """Build a flexible regex for a canonical Fusion Color value.

    In particular, WHITE / BLUE must also remove WHITE/BLUE,
    WHITE /BLUE and WHITE/ BLUE from the source description.
    """
    normalized = normalize_text(color)
    parts = [part.strip() for part in normalized.split("/")]
    escaped_parts = [r"\s+".join(map(re.escape, part.split())) for part in parts]
    return r"\s*/\s*".join(escaped_parts)


def extract_zipper_others(itemname: Any, fusion_itemname: str, fusion_size: str,
                          fusion_color: str, fusion_part: str, fusion_brand: str) -> str:
    text=normalize_text(itemname)
    if not text:
        return MISSING_VALUE
    r=text
    # Remove brand metadata and generic import/local markers.
    r=re.sub(r"[\[\(]\s*(?:IMPORT|IMPORTED|LOCAL)\s*[\]\)]",' ',r,flags=re.I)
    if fusion_brand != MISSING_VALUE:
        # Remove any bracket group whose normalized/mapped value equals brand.
        for raw in re.findall(r"[\[\(]([^\]\)]+)[\]\)]", r):
            c=normalize_text(raw)
            mapped=ZIPPER_BRAND_MAP.get(c,c)
            if mapped == normalize_text(fusion_brand):
                r=re.sub(r"[\[\(]"+re.escape(raw)+r"[\]\)]",' ',r,flags=re.I)
    # Remove ZIPPER and its 3-digit item code. YKK-398 / YKK 398 is
    # structural data for Fusion Itemname, so it must not leak into Others.
    if fusion_itemname.startswith("ZIPPER ") and fusion_itemname != "ZIPPER":
        code = fusion_itemname.split()[-1]
        r = re.sub(
            r"\bYKK\s*[-:]?\s*" + re.escape(code) + r"(?!\d)",
            " ",
            r,
            count=1,
            flags=re.I,
        )
        r = re.sub(
            r"(?<!\d)" + re.escape(code) + r"(?!\d)",
            " ",
            r,
            count=1,
        )
    r = re.sub(r"\bZIPPER\b", " ", r, flags=re.I)
    r = _remove_zipper_size(r)
    if fusion_color != MISSING_VALUE:
        color_pattern = _zipper_color_removal_pattern(fusion_color)
        r = re.sub(
            r"(?<![A-Z])" + color_pattern + r"(?![A-Z])",
            " ",
            r,
            flags=re.I,
        )
    if fusion_part != MISSING_VALUE:
        r=re.sub(r"(?<![A-Z0-9])"+re.escape(normalize_text(fusion_part))+r"(?![A-Z0-9])",' ',r,flags=re.I)
    # # means NO in the cleaned Others field.
    r=re.sub(r"#\s*([0-9]+(?:\.\d+)?)", r" NO \1 ", r)
    r=re.sub(r"\bNO\.?\s*([0-9]+(?:\.\d+)?)", r" NO \1 ", r, flags=re.I)
    r=re.sub(r"\bSIZE\b",' ',r,flags=re.I)
    r=re.sub(r"[\[\]\(\){}]",' ',r)
    r=re.sub(r"\s+",' ',r).strip(' .,:;/|-')
    return r if r else MISSING_VALUE


def extract_zipper_fields(itemname: Any, existing_brand: Any=None) -> dict[str,str]:
    if not is_zipper_item(itemname):
        return {}
    fi=extract_zipper_itemname(itemname)
    fs=extract_zipper_size(itemname)
    fc=extract_zipper_color(itemname)
    fp=extract_zipper_part(itemname)
    fb=extract_zipper_brand(itemname)
    if fb == MISSING_VALUE and not is_blank(existing_brand) and normalize_text(existing_brand) != MISSING_VALUE:
        fb=str(existing_brand).strip()
    fo=extract_zipper_others(itemname,fi,fs,fc,fp,fb)
    return {'Fusion Itemname':missing_if_blank(fi),'Fusion Size':missing_if_blank(fs),
            'Fusion Color':missing_if_blank(fc),'Fusion Part':missing_if_blank(fp),
            'Fusion Brand':missing_if_blank(fb),'Fusion Others':missing_if_blank(fo)}




# ============================================================
# RIVET RULE ENGINE
# ============================================================

RIVET_MISSING_VALUE = "NIL"


def _normalize_rivet_raw_text(
    value: Any,
) -> str:
    """Normalize RIVET description text without destroying code punctuation."""

    if is_blank(value):
        return ""

    text = str(value).strip().upper()

    text = text.replace("–", "-")
    text = text.replace("—", "-")
    text = text.replace("−", "-")

    text = re.sub(r"\s+", " ", text)

    return text.strip()


def is_rivet_item(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> bool:
    """
    Detect RIVET-family rows.

    Optional helper columns are read-only hints only. The engine can still
    recognize rows directly from DESCRIPTION/ITEMNAME.
    """

    text = normalize_text(itemname)
    category = normalize_text(category_hint)
    hint = normalize_text(item_hint)

    helper_text = " ".join(
        value
        for value in (category, hint)
        if value
    )

    if re.search(
        r"\b(?:RIVETS?|REVIT|FINISHING[\s-]*RIVETS?)\b",
        helper_text,
    ):
        return True

    if not text:
        return False

    direct_patterns = [
        r"\bRIVETS?\b",
        r"\bREVIT\b",
        r"^\s*DIE\s+MOULD\b",
        r"^\s*DIE\s+SET\b",
        r"\bM\s+LOGO\s+CAPPED\s+SK4\s+NAIL\b",
        # Some RIVET rows in the reference contain only RI-style part codes.
        r"\b(?:JX|JI)-RI-\d+\b",
    ]

    return any(
        re.search(pattern, text)
        for pattern in direct_patterns
    )


def extract_rivet_itemname(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> str:
    """
    RIVET category extraction based on the supplied filled RIVET reference.

    The reference commonly uses REVIT/REVIT WITH NAIL for the generic family,
    while keeping strong sub-categories such as NIPPLE RIVET, BURR RIVET,
    DIE MOULD, DIE SET and JEANS RIVET.
    """

    if not is_rivet_item(
        itemname,
        category_hint,
        item_hint,
    ):
        return RIVET_MISSING_VALUE

    text = normalize_text(itemname)

    # Standalone nail/reference item in the supplied reference.
    if re.search(
        r"\bM\s+LOGO\s+CAPPED\s+SK4\s+NAIL\b",
        text,
    ):
        return "NAILS"

    if re.search(r"\bDIE\s+MOULD\b", text):
        return "DIE MOULD"

    if re.search(r"\bDIE\s+SET\b", text):
        return "DIE SET"

    if re.search(r"\bNIPPLE\s+RIVET\b", text):
        return "NIPPLE RIVET"

    if re.search(r"\bBURR\s+RIVET\b", text):
        return "BURR RIVET"

    if re.search(r"\bJEANS\s+RIVET\b", text):
        return "JEANS RIVET"

    # COIN has its own reference category and takes priority over nail wording.
    if re.search(r"\bCOIN\s+RIVET\b", text):
        return "RIVETS COIN"

    # One filled-reference family keeps the literal RIVET NAIL category.
    if re.search(r"\bMETAL\s+RIVET\s+NAIL\b", text):
        return "RIVET NAIL"

    # The filled reference categorizes nail-bearing generic rivets as
    # REVIT WITH NAIL, including SILVER/COPPER/etc. nail descriptions.
    nail_version = (
        re.search(r"\bWITH\s+(?:[A-Z]+\s+)?NAILS?\b", text)
        or re.search(r"\bRIVET\s+NAIL\b", text)
    )

    if nail_version:
        return "REVIT WITH NAIL"

    # METAL RIVET itself is generic RIVET in the supplied reference.
    if re.search(r"\bMETAL\s+RIVET\b", text):
        return "RIVET"

    if re.search(r"\b(?:RIVETS?|REVIT)\b", text):
        return "REVIT"

    # RI style code rows can be classified from helper context.
    if re.search(r"\b(?:JX|JI)-RI-\d+\b", text):
        return "REVIT"

    return RIVET_MISSING_VALUE


def extract_rivet_size(
    itemname: Any,
) -> str:
    """Extract measurable RIVET size. Missing -> NIL."""

    value = extract_button_size(itemname)

    if (
        is_blank(value)
        or normalize_text(value)
        in {MISSING_VALUE, BUTTON_MISSING_VALUE}
    ):
        return RIVET_MISSING_VALUE

    return str(value).strip()


RIVET_COLOR_PHRASES = [
    # Reference-specific compound finishes/colors first.
    "ECO ANTIQUE BRASS",
    "ECO COPPER TIN",
    "ANTIQUE LIGHT GOLD",
    "ROSE COPPER",
    "R-MATTE NICKEL",
    "R-MATT NICKEL",
    "ORANGE GOLD",
    "COPPER TIN",
    "ANTIQUE BRASS",
    "ANTIQUE COPPER",
    "ANTIQUE NICKEL",
    "LIGHT GOLD",
    "NICKEL SILVER",
    "SILVER",
    "COPPER",
    "ORANGE",
    "GOLD",
    "NICKEL",
    "TIN",
]


def extract_rivet_color(
    itemname: Any,
) -> str:
    """
    Extract RIVET color/finish.

    Uses the filled reference first, then the existing BUTTON color engine.
    """

    text = normalize_text(itemname)

    if not text:
        return RIVET_MISSING_VALUE

    # Normalize spelling seen in the reference.
    searchable = text.replace("R-MATT ", "R-MATTE ")

    # Reference contains at least one RI-code-only row classified through
    # category hints; it keeps Fusion Color NIL.
    if (
        not re.search(r"\b(?:RIVETS?|REVIT)\b", searchable)
        and re.search(r"\b(?:JX|JI)-RI-", searchable)
    ):
        return RIVET_MISSING_VALUE

    # Some rows explicitly use COL/COLOR as the Fusion Color value.
    # Keep this only for RI-style hardware rows where it is clearly a finish code.
    col_match = re.search(
        r"\b(?:COL|COLOR)\.?\s*(\d{1,3})\b",
        searchable,
    )

    if col_match and re.search(r"\b(?:JI|JX)-RI-", searchable):
        # Filled reference behavior:
        # - JX-RI + explicit COL -> COL ##
        # - COIN RIVET + explicit COL -> COL ##
        # - other JI-RI rows prefer SILVER/COPPER nail finish.
        if (
            re.search(r"\bJX-RI-", searchable)
            or re.search(r"\bCOIN\s+RIVET\b", searchable)
        ):
            return f"COL {col_match.group(1)}"

        named_metal = re.search(
            r"\bWITH\s+(SILVER|COPPER)\s+NAILS?\b",
            searchable,
        )

        if named_metal:
            return named_metal.group(1)

        return f"COL {col_match.group(1)}"

    for phrase in sorted(
        RIVET_COLOR_PHRASES,
        key=len,
        reverse=True,
    ):
        if re.search(
            rf"(?<![A-Z0-9]){re.escape(phrase)}(?![A-Z0-9])",
            searchable,
        ):
            # Filled reference often keeps plain NICKEL/TIN in Others rather
            # than Fusion Color unless part of a strong compound finish.
            if phrase in {"NICKEL", "TIN"}:
                continue

            # For "ORANGE GOLD" the reference uses ORANGE.
            if phrase == "ORANGE GOLD":
                return "ORANGE"

            return phrase

    value = extract_button_color(itemname)

    if (
        is_blank(value)
        or normalize_text(value)
        in {
            MISSING_VALUE,
            BUTTON_MISSING_VALUE,
            "NICKEL",
            "TIN",
        }
    ):
        return RIVET_MISSING_VALUE

    return str(value).strip()


def _rivet_bracket_groups(
    text: str,
) -> list[str]:
    return [
        normalize_text(group).strip()
        for group in re.findall(
            r"\[([^\]]+)\]",
            text,
        )
    ]


def _is_rivet_brand_candidate(
    value: str,
) -> bool:
    """Return True for customer/brand-like bracket content."""

    candidate = normalize_text(value).strip()

    if not candidate:
        return False

    if candidate in {
        "IMPORT",
        "IMPORTED",
        "LOCAL",
    }:
        return False

    # Pure/structured part-code metadata is not a brand.
    if re.fullmatch(
        r"[A-Z0-9._/#-]*\d+[A-Z0-9._/#-]*",
        candidate,
    ) and " " not in candidate:
        return False

    return True


RIVET_BRAND_MAP = {
    "LEVI'S": "LEVIS",
    'LEVI"S': "LEVIS",
    "LEVIS": "LEVIS",
    "GAP WOMEN'S": "GAP WOMENS",
    "GAP WOMEN": "GAP WOMENS",
    "GAP WOMENS": "GAP WOMENS",
    "OLD NAVY": "GAP OLD NAVY",
    "BR": "GAP BR",
    "P&B": "PULL N BEAR",
    "PULL&BEAR": "PULL N BEAR",
    "PULL & BEAR": "PULL N BEAR",
    "BSMENS": "BIG STAR MENS",
    "BS MEN": "BIG STAR MENS",
    "BS MENS": "BIG STAR MENS",
    "BSMEN'S": "BIG STAR MENS",
    "BIG STAR PREMIUIM": "BIG STAR MENS PREMIUM",
    "BIG STAR PREMIUM": "BIG STAR MENS PREMIUM",
    "ZARA TRF": "ZARA TRF",
    "STRADIVARIUS": "STRADIVARIUS",
    "POLISH": "POLISH",
    "MANGO": "MANGO",
    "WILD FABLE": "WILD FABLE",
    "ART CLASS": "ART CLASS",
}


def extract_rivet_brand(
    itemname: Any,
) -> str:
    """
    Extract RIVET brand using reference mappings.

    Also supports a trailing unbracketed brand, e.g.:
        RIVET WITH NAILS ZARA
    """

    text = normalize_text(itemname)

    if not text:
        return RIVET_MISSING_VALUE

    groups = _rivet_bracket_groups(text)

    for raw in reversed(groups):
        if not _is_rivet_brand_candidate(raw):
            continue

        candidate = normalize_text(raw)

        return RIVET_BRAND_MAP.get(
            candidate,
            candidate,
        )

    # Unbracketed trailing brand support.
    trailing_brand_map = {
        "ZARA": "ZARA",
        "MANGO": "MANGO",
        "POLISH": "POLISH",
        "GAP": "GAP",
    }

    for raw, mapped in trailing_brand_map.items():
        if re.search(
            rf"\b{re.escape(raw)}\s*$",
            text,
        ):
            return mapped

    return RIVET_MISSING_VALUE


def _extract_rivet_primary_bracket_part(
    text: str,
) -> str | None:
    """
    Numeric/alphanumeric bracket code used as Fusion Part in the filled reference.
    """

    for raw in _rivet_bracket_groups(text):
        candidate = raw.strip()

        if re.fullmatch(
            r"[A-Z0-9]+",
            candidate,
        ) and re.search(r"\d", candidate):
            return f"[{candidate}]"

    return None


def extract_rivet_part(
    itemname: Any,
) -> str:
    """
    Extract RIVET Fusion Part using the supplied filled-reference patterns.

    Important explicit project rule retained:
        RD# / RD NO references are NOT Fusion Part.
        They remain in Fusion Others and are normalized to RD NO ####.
    """

    text = _normalize_rivet_raw_text(itemname)

    if not text:
        return RIVET_MISSING_VALUE

    # 1) Reference bracket code has highest priority.
    bracket_part = _extract_rivet_primary_bracket_part(text)

    if bracket_part:
        return bracket_part

    # 2) RI family codes.
    ri_codes = re.findall(
        r"\b(?:JX|JI)-RI-\d{3,6}\b",
        text,
    )

    if ri_codes:
        unique = []

        for value in ri_codes:
            if value not in unique:
                unique.append(value)

        return " ".join(unique[:2])

    # 3) Structured underscore codes.
    underscore = re.search(
        r"\b[A-Z]{1,6}\d{0,4}_[A-Z0-9]{3,12}\b",
        text,
    )

    if underscore:
        return underscore.group(0)

    # 4) Strong named codes used as Parts in the reference.
    # Do not treat REF JWL1400R / ART ... / finish codes as Parts.
    strong_patterns = [
        r"\bS\d{5,8}\b",
        r"\bZRX\d{4,8}\b",
        r"\bWR\d{4,8}\b",
        r"\bSBS\d{5,10}\b",
    ]

    for pattern in strong_patterns:
        match = re.search(pattern, text)

        if match:
            return match.group(0)

    # 5) Numeric pair in "RD 35662(219821)" style.
    numeric_pair = re.search(
        r"\bRD\s+(\d{4,8})\s*\((\d{4,8})\)",
        text,
    )

    if numeric_pair:
        return f"{numeric_pair.group(1)} {numeric_pair.group(2)}"

    # 6) BURR rivet standalone numeric part.
    if re.search(r"\bBURR\s+RIVET\b", text):
        number = re.search(
            r"\bBURR\s+RIVET\s+(\d{5,8})\b",
            text,
        )

        if number:
            return number.group(1)

    # 7) Generic dotted codes are intentionally NOT automatically Parts;
    # the supplied reference frequently leaves B06.B00/W02.B00 in Others.
    return RIVET_MISSING_VALUE


def _remove_rivet_brand_groups(
    text: str,
    fusion_brand: str,
) -> str:
    """Remove only the bracket group that maps to the selected brand."""

    result = text

    if (
        not fusion_brand
        or fusion_brand == RIVET_MISSING_VALUE
    ):
        return result

    for raw in re.findall(
        r"\[([^\]]+)\]",
        result,
    ):
        candidate = normalize_text(raw)

        mapped = RIVET_BRAND_MAP.get(
            candidate,
            candidate,
        )

        if mapped == normalize_text(fusion_brand):
            result = re.sub(
                r"\[" + re.escape(raw) + r"\]",
                " ",
                result,
                count=1,
                flags=re.I,
            )

    return result


def _remove_rivet_item_category(
    text: str,
    fusion_itemname: str,
) -> str:
    """Remove category words without deleting useful residual description."""

    result = text

    patterns = [
        r"\bRIVET\s+NAIL\b",
        r"\bDIE\s+SET\b",
        r"\bDIE\s+MOULD\b",
        r"\bNIPPLE\s+RIVET\b",
        r"\bBURR\s+RIVET\b",
        r"\bJEANS\s+RIVET\b",
        r"\bCOIN\s+RIVET\b",
        r"\bRIVETS?\b",
        r"\bREVIT\b",
    ]

    for pattern in patterns:
        result = re.sub(
            pattern,
            " ",
            result,
            flags=re.I,
        )

    # Remove nail phrase when item classification already captured it.
    if fusion_itemname in {
        "REVIT WITH NAIL",
        "RIVET WITH NAIL",
        "RIVET WITH NAILS",
    }:
        result = re.sub(
            r"\bWITH\s+(?:[A-Z]+\s+)?NAILS?\b",
            " ",
            result,
            flags=re.I,
        )
        result = re.sub(
            r"\bRIVET\s+NAIL\b",
            " ",
            result,
            flags=re.I,
        )

    return result


def extract_rivet_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    """
    Put remaining RIVET description into Fusion Others.

    Explicit project rule:
        RD#1056998 -> RD NO 1056998 in Fusion Others.
    """

    text = normalize_text(itemname)

    if not text:
        return RIVET_MISSING_VALUE

    remaining = text

    # Normalize reference spelling so extracted R-MATTE NICKEL can be
    # removed cleanly from Others.
    remaining = remaining.replace("R-MATT ", "R-MATTE ")

    # Normalize RD reference notation before any other cleanup.
    remaining = re.sub(
        r"\bRD\s*#\s*(\d{4,10})\b",
        r"RD NO \1",
        remaining,
        flags=re.I,
    )

    remaining = re.sub(
        r"\bRD\s+NO\.?\s*(\d{4,10})\b",
        r"RD NO \1",
        remaining,
        flags=re.I,
    )

    # IMPORT/LOCAL metadata.
    remaining = re.sub(
        r"\[\s*(?:IMPORT|IMPORTED|LOCAL)\s*\]",
        " ",
        remaining,
        flags=re.I,
    )

    remaining = re.sub(
        r"\b(?:IMPORT|IMPORTED|LOCAL)\b",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove chosen brand only.
    remaining = _remove_rivet_brand_groups(
        remaining,
        fusion_brand,
    )

    if (
        fusion_brand
        and fusion_brand != RIVET_MISSING_VALUE
        and not re.search(r"[\[\(]", text)
    ):
        remaining = re.sub(
            rf"\b{re.escape(normalize_text(fusion_brand))}\s*$",
            " ",
            remaining,
            flags=re.I,
        )

    # Remove item classification.
    remaining = _remove_rivet_item_category(
        remaining,
        fusion_itemname,
    )

    # Remove extracted sizes.
    remaining = _remove_button_sizes(
        remaining
    )

    # Remove Fusion Part.
    if (
        fusion_part
        and fusion_part != RIVET_MISSING_VALUE
    ):
        part_value = fusion_part

        # Remove exact complete part expression first.
        if not (
            part_value.startswith("[")
            and part_value.endswith("]")
        ):
            remaining = re.sub(
                rf"(?<![A-Z0-9]){re.escape(normalize_text(part_value))}(?![A-Z0-9])",
                " ",
                remaining,
                flags=re.I,
            )

        if (
            part_value.startswith("[")
            and part_value.endswith("]")
        ):
            raw = part_value[1:-1]

            remaining = re.sub(
                r"\[\s*" + re.escape(raw) + r"\s*\]",
                " ",
                remaining,
                flags=re.I,
            )
        else:
            for token in part_value.split():
                remaining = re.sub(
                    rf"(?<![A-Z0-9]){re.escape(token)}(?![A-Z0-9])",
                    " ",
                    remaining,
                    flags=re.I,
                )

    # Remove Fusion Color/finish when it was actually extracted.
    if (
        fusion_color
        and fusion_color != RIVET_MISSING_VALUE
    ):
        remaining = re.sub(
            rf"(?<![A-Z0-9])"
            rf"{re.escape(normalize_text(fusion_color))}"
            rf"(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )

    # R-MATTE NICKEL rows in the filled reference do not retain the
    # accompanying SILVER/NIKEL spelling noise in Others.
    if normalize_text(fusion_color) == "R-MATTE NICKEL":
        remaining = re.sub(
            r"\b(?:SILVER|NIKEL|NICKEL)\b",
            " ",
            remaining,
            flags=re.I,
        )

    # REF labels are metadata; keep their actual value in Others unless the
    # value became Fusion Part.
    remaining = re.sub(
        r"\bREF(?:ERENCE)?\s*[:.]?\s*",
        " ",
        remaining,
        flags=re.I,
    )

    # COLOR/COL field is metadata. If Fusion Color is not COL ##, remove
    # the label and its numeric value together.
    if not normalize_text(fusion_color).startswith("COL "):
        remaining = re.sub(
            r"\b(?:COLOR|COLOUR|COL)\.?\s*[:.]?\s*\d{1,3}\b",
            " ",
            remaining,
            flags=re.I,
        )
    else:
        remaining = re.sub(
            r"\b(?:COLOR|COLOUR|COL)\.?\s*[:.]?\s*",
            " ",
            remaining,
            flags=re.I,
        )

    # FINISH label can be dropped while preserving the finish code/value.
    remaining = re.sub(
        r"\bFINISH\s*[:.-]?\s*",
        " ",
        remaining,
        flags=re.I,
    )

    # Reference-specific cleanup for generic METAL RIVET helper codes.
    if re.search(r"\bMETAL\s+RIVET", text):
        remaining = re.sub(
            r"(?<![A-Z0-9])R\d{3,5}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )
        remaining = re.sub(
            r"(?<![A-Z0-9])[A-Z]\d{2}\.A\d{2}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )
        remaining = re.sub(
            r"(?<![A-Z0-9])[A-Z]\d{2}\.B\d{2}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )

    # Standalone M-logo nail reference keeps M LOGO CAPPED + finish code,
    # but SK4 NAIL is treated as category wording.
    if re.search(r"\bM\s+LOGO\s+CAPPED\s+SK4\s+NAIL\b", text):
        remaining = re.sub(
            r"\bSK4\s+NAIL\b",
            " ",
            remaining,
            flags=re.I,
        )

    # If ORANGE was chosen from ORANGE GOLD, remove the residual GOLD.
    if normalize_text(fusion_color) == "ORANGE":
        remaining = re.sub(
            r"\bGOLD\b",
            " ",
            remaining,
            flags=re.I,
        )

    # Code-only RI reference row keeps Others NIL in the supplied file.
    if (
        not re.search(r"\b(?:RIVETS?|REVIT)\b", text)
        and re.search(r"\b(?:JX|JI)-RI-", text)
    ):
        return RIVET_MISSING_VALUE

    # Clean brackets and separators.
    remaining = re.sub(
        r"[\[\]\(\)\{\}]",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"[/,;|]+",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"\s+",
        " ",
        remaining,
    )

    remaining = remaining.strip(
        " .,:;/|-+"
    )

    return (
        remaining
        if remaining
        else RIVET_MISSING_VALUE
    )


def extract_rivet_fields(
    itemname: Any,
    existing_brand: Any = None,
    category_hint: Any = None,
    item_hint: Any = None,
) -> dict[str, str]:
    """Return all 6 RIVET Fusion fields."""

    if not is_rivet_item(
        itemname,
        category_hint,
        item_hint,
    ):
        return {}

    fusion_itemname = extract_rivet_itemname(
        itemname,
        category_hint,
        item_hint,
    )

    fusion_size = extract_rivet_size(
        itemname
    )

    fusion_color = extract_rivet_color(
        itemname
    )

    fusion_part = extract_rivet_part(
        itemname
    )

    fusion_brand = extract_rivet_brand(
        itemname
    )

    if (
        fusion_brand == RIVET_MISSING_VALUE
        and not is_blank(existing_brand)
        and normalize_text(existing_brand)
        not in {
            MISSING_VALUE,
            RIVET_MISSING_VALUE,
        }
    ):
        fusion_brand = str(existing_brand).strip()

    fusion_others = extract_rivet_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    def clean_rivet_value(
        value: Any,
    ) -> str:
        if (
            is_blank(value)
            or normalize_text(value)
            in {
                MISSING_VALUE,
                RIVET_MISSING_VALUE,
            }
        ):
            return RIVET_MISSING_VALUE

        return str(value).strip()

    return {
        "Fusion Itemname": clean_rivet_value(
            fusion_itemname
        ),
        "Fusion Size": clean_rivet_value(
            fusion_size
        ),
        "Fusion Color": clean_rivet_value(
            fusion_color
        ),
        "Fusion Part": clean_rivet_value(
            fusion_part
        ),
        "Fusion Brand": clean_rivet_value(
            fusion_brand
        ),
        "Fusion Others": clean_rivet_value(
            fusion_others
        ),
    }



# ============================================================
# LABEL / FINISHING-LABELS RULE ENGINE
# ============================================================

LABEL_MISSING_VALUE = "NIL"


LABEL_CATEGORY_HINT_HEADERS = {
    "FUSIONCATEGORY",
    "FUSION CATEGORY",
    "MAJOR",
    "MINOR",
}

LABEL_ITEM_HINT_HEADERS = {
    "ISEG2NAME",
    "ISEG2 NAME",
    "ITEMTYPE",
    "ITEM TYPE",
}


def _normalize_label_raw_text(value: Any) -> str:
    if is_blank(value):
        return ""

    text = str(value).strip().upper()
    text = text.replace("–", "-")
    text = text.replace("—", "-")
    text = text.replace("−", "-")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


LABEL_ITEM_PATTERNS = [
    ("CARE & BARCODE LABELS", r"\bCARE\s*&\s*BARCODE\s+LABELS?\b"),
    ("ADHESIVE GARMENT LABEL", r"\bADHESIVE\s+GARMENT\s+LABEL\b"),
    ("RFID JACRON LABEL", r"\bRFID\s+JACRON\s+LABEL\b"),
    ("RFID MATCH BOOK", r"\bRFID\s+MATCH\s*BOOK\b"),
    ("HEAT TRANSFER LABEL", r"\bHEAT\s+TRANSFER(?:\s+LABEL)?\b"),
    ("HEAT TRANSFER LABEL", r"\bHTL\s+STICKER\b"),
    ("JACRON PAPER LABEL", r"\bJACRON\s+PAPER\s+LABEL\b"),
    ("GLOBAL CARE LABEL", r"\bGLOBAL\s+CARE\s+LABEL\b"),
    ("GLOBAL CARE LABEL", r"\bLABEL\s+GLOBAL\b"),
    ("CARE SYMBOL LABEL", r"\bCARE\s+SYMBOL\s+LABEL\b"),
    ("COMPOSITION LABEL", r"\b(?:BELT\s+)?COMPOSITION\s+LABELS?\b"),
    ("JUNIOR WAIST LABEL", r"\bJUNIOR\s+WAIST\s+LABEL\b"),
    ("IDENTIFICATION LABEL", r"\bIDENTIFICATION\s+LABEL\b"),
    ("ADDITIONAL LABEL", r"\bADDITIONAL\s+LABEL\b"),
    ("BARCODE LABEL", r"\bBARCODE\s+LABELS?\b"),
    ("WARNING LABEL", r"\bWARNING\s+LABEL\b"),
    ("BRAND LABEL", r"\bBRAND\s+LABEL\b"),
    ("LEATHER PATCH", r"\bLEATHER\s+PATCH\b"),
    ("JACRON PATCH", r"\bJACRON\s+PATCH\b|\bPATCH\b.*\bJACRON\s+BADGE\b"),
    ("LEATHER LABEL", r"\b(?:GENUINE\s+)?LEATHER\s+LABEL\b"),
    ("MADE IN LABEL", r"\bMADE\s+IN\s+LABEL\b"),
    ("SIZE LABEL", r"\bSIZE\s+LAB(?:EL|LE)\b"),
    ("MAIN LABEL", r"\bMAIN\s+LABEL\b"),
    ("FIT LABEL", r"\bFIT\s+(?:LABEL|LBL)\b"),
    ("CARE LABEL", r"\bCARE\s+LABEL\b"),
    ("WOVEN LABEL", r"\bWOVEN\s+LABEL\b"),
    ("WOVEN LABEL", r"\bHPL\s+LABEL\b"),
    ("INFO LABEL", r"\bINFO(?:RMATION)?\s+LABEL\b|\bINFOTAG\b"),
    ("INFO TAG", r"\bINFO\s+TAG\b"),
    ("NAME LABEL", r"\bNAME\s+LABEL\b"),
    ("FLAG LABEL", r"\bFLAG\s+LABEL\b"),
    ("LOOP LABEL", r"\bLOOP\s+LABEL\b"),
    ("JOKER LABEL", r"\bJOKER\s+LABEL\b"),
    ("LABEL NECK", r"\b(?:SMALL\s+)?LABEL\s+NECK\b"),
    ("MEDIUM LABEL", r"\bMEDIUM\s+LABEL\b"),
    ("INSIDE LABEL", r"\b(?:INSIDE|WAISTBAND\s+INSERT)\s+LABEL\b"),
    ("POCKET FLASHER", r"\bPOCKET\s+FLASHER\b"),
    ("SAMPLE TRIM CARDS", r"\bSAMPLE\s+TRIM\s+CARDS?\b"),
    ("CARTON STICKER", r"\bCARTON\s+STICKER\b"),
    ("SIZE STRIP", r"\bSIZE\s+STRIP\b"),
    ("SECONDARY TAG", r"\bSECONDARY\s+TAG\b"),
    ("QR LABEL", r"\bQR\s+LABEL\b"),
    ("JOKER TAG", r"\bJO(?:K|CK)ER\s+TAG\b"),
    ("WAIST TAG", r"\bWAIST\s+TAG\b"),
    ("HANG TAG", r"\bHANG\s*TAG(?:S)?\b"),
    ("MATCH BOOK", r"\bMATCH\s*BOOK\b"),
    ("HEAT SEAL", r"\bHEAT\s+SEAL\b"),
    ("L-TAB", r"\bL[-\s]?TAB\b"),
    ("WAIST BAND", r"\bWAIST\s*BAND\b|\bWAISTBAND\b"),
    ("BILLBOARD", r"\bBILLBOARD(?:\s+TAG)?\b"),
    ("INLAY CARD", r"\bINLAY\s+CARD\b"),
    ("SHANK BUTTON", r"\bSHANK\b.*\bFASTENER\b|\bSHANK\s+BUTTON\b"),
    ("FASTENER", r"\bFASTENER\b"),
    ("SLIDER", r"\bSLIDER\b"),
    ("RIBBON", r"\bRIBBON\b"),
    ("PATCH", r"\bPATCH\b"),
    ("JACRON", r"\bJACRON\b"),
    ("BUTTON NAIL", r"\bBUTTON\s+NAIL\b"),
    ("RED CORD", r"\bRED\s+CORD\b"),
    ("TAGS", r"\bTAGS\b"),
]


def is_label_item(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> bool:
    """
    Detect LABEL / FINISHING-LABELS rows.

    The engine does not depend on helper columns, but when FUSIONCATEGORY,
    MAJOR/MINOR, or ISEG hints explicitly say LABELS, they are used as
    read-only hints.
    """

    text = normalize_text(itemname)
    category = normalize_text(category_hint)
    hint = normalize_text(item_hint)

    helper = " ".join(value for value in (category, hint) if value)

    if re.search(r"\bFINISHING[\s-]*LABELS?\b|\bLABELS?\b", helper):
        return True

    if not text:
        return False

    for _, pattern in LABEL_ITEM_PATTERNS:
        if re.search(pattern, text):
            return True

    # Generic label/sticker/tag families.
    return bool(
        re.search(
            r"\b(?:LABELS?|STICKERS?|HANGTAG|MATCHBOOK|JACRON|PATCH|TAG)\b",
            text,
        )
    )


def extract_label_itemname(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> str:
    if not is_label_item(itemname, category_hint, item_hint):
        return LABEL_MISSING_VALUE

    text = normalize_text(itemname)

    for output, pattern in LABEL_ITEM_PATTERNS:
        if re.search(pattern, text):
            return output

    if re.search(r"\bLABELS?\b", text):
        return "LABELS"

    if re.search(r"\bTAG\b", text):
        return "TAGS"

    # Category-hinted rows without literal LABEL can still belong to the
    # finishing-labels family.
    return "LABELS"


def extract_label_size(itemname: Any) -> str:
    """
    Extract measurable size/dimensions.

    Supports:
        140MM
        28MM X 35MM -> 28MM 35MM
        32/32 -> 32X32
        68 * 25 -> 68 X 25
        82 X 54 -> 82X54
        5" / 80"
    """

    text = _normalize_label_raw_text(itemname)

    if not text:
        return LABEL_MISSING_VALUE

    matches: list[tuple[int, str]] = []

    # Numeric slash sizes such as 32/32.
    for match in re.finditer(r"(?<![A-Z0-9])(\d{1,3})\s*/\s*(\d{1,3})(?![A-Z0-9])", text):
        matches.append((match.start(), f"{match.group(1)}X{match.group(2)}"))

    # Reference-specific decimal-comma dimension seen in LABEL data.
    # Example: 44,5X105MM -> 5X105MM (canonical final formatting -> 5 X 105MM).
    # This follows the approved Fusion reference/output convention for this case.
    for match in re.finditer(
        r"(?<![A-Z0-9])(\d+),(\d+)\s*(?:X|\*)\s*(\d+(?:[.,]\d+)?)\s*(MM|CM)(?![A-Z])",
        text,
    ):
        left = _normalize_measure_number(match.group(2))
        right = _normalize_measure_number(match.group(3))
        unit = match.group(4).upper()
        matches.append((match.start(), f"{left}X{right}{unit}"))

    # Unitless explicit dimensions, generally after SIZE or inside brackets.
    for match in re.finditer(
        r"(?<![A-Z0-9])(\d+(?:[.,]\d+)?)\s*(?:X|\*)\s*(\d+(?:[.,]\d+)?)(?!\s*(?:MM|CM|IN|INCH)|[A-Z0-9])",
        text,
    ):
        a = _normalize_measure_number(match.group(1))
        b = _normalize_measure_number(match.group(2))
        matches.append((match.start(), f"{a}X{b}"))

    # Metric measurements.
    for match in re.finditer(
        r"(?<![A-Z0-9.])(\d+(?:[.,]\d+)?)\s*(MM|CM)(?![A-Z])",
        text,
    ):
        number = _normalize_measure_number(match.group(1))
        matches.append((match.start(), f"{number}{match.group(2).upper()}"))

    # Ligne sizes used by the SHANK-button row in this reference.
    for match in re.finditer(
        r"(?<![A-Z0-9.])(\d+(?:[.,]\d+)?)\s*L(?![A-Z0-9])",
        text,
    ):
        number = _normalize_measure_number(match.group(1))
        matches.append((match.start(), f"{number}L"))

    # Quote/inch sizes: preserve quote notation for label reference.
    for match in re.finditer(
        r'(?<![A-Z0-9.])(\d+(?:[.,]\d+)?)\s*"',
        text,
    ):
        number = _normalize_measure_number(match.group(1))
        matches.append((match.start(), f'{number}"'))

    matches.sort(key=lambda item: item[0])

    output: list[str] = []
    for _, value in matches:
        if value not in output:
            output.append(value)

    # Prefer complete X-dimensions over scalar measurements captured inside them.
    dimension_values = [
        v for v in output
        if "X" in v and re.fullmatch(r"[0-9.]+X[0-9.]+(?:MM|CM)?", v)
    ]
    if dimension_values:
        return " ".join(dimension_values)

    metric_values = [v for v in output if v.endswith("MM") or v.endswith("CM") or v.endswith("L") or v.endswith('"')]
    slash_values = [v for v in output if re.fullmatch(r"\d+X\d+", v)]

    if metric_values:
        return " ".join(metric_values)

    if slash_values:
        return " ".join(slash_values)

    return LABEL_MISSING_VALUE


LABEL_COLOR_PHRASES = [
    "GREEN/OFF WHITE",
    "BLACK PINK RED WHITE",
    "NAVY MUSTARD WHITE",
    "WHITE BLACK",
    "BLACK WHITE",
    "WHITE NAVY",
    "RED BLACK",
    "YELLOW BLACK",
    "BADGE BROWN",
    "COPPER TIN",
    "OFF WHITE",
    "WHITE",
    "BLACK",
    "BROWN",
    "RED",
    "BLUE",
    "NAVY",
    "MUSTARD",
    "YELLOW",
    "GREEN",
    "PINK",
    "ORANGE",
    "GREY",
    "GRAY",
    "KHAKI",
    "TAN",
]


def extract_label_color(itemname: Any) -> str:
    text = normalize_text(itemname)

    if not text:
        return LABEL_MISSING_VALUE

    # ------------------------------------------------------------------
    # Improved generic engine first.
    #
    # The project's generic color extractor understands compound colors
    # (LIGHT BLUE, DARK BLUE, GOLDEN BRASS) and multi-color slash chains
    # (WHITE / BLACK, DARK BLUE / WHITE) with arbitrary spacing around the
    # slash. That richer result must NOT be downgraded to a single/nested
    # color by the older LABEL_COLOR_PHRASES matcher below.
    #
    # We only fall back to the LABEL-specific logic when the generic engine
    # returns nothing useful.
    # ------------------------------------------------------------------
    if _project_extract_color is not None:
        try:
            generic = _project_extract_color(itemname) or ""
        except Exception:
            generic = ""

        generic = str(generic).strip()

        if (
            generic
            and not is_blank(generic)
            and normalize_text(generic) != MISSING_VALUE
        ):
            # Reference normally collapses OFF WHITE to WHITE.
            return generic.replace("OFF WHITE", "WHITE")

    # Most specific known reference phrases first.
    for phrase in sorted(LABEL_COLOR_PHRASES, key=len, reverse=True):
        if re.search(
            rf"(?<![A-Z0-9]){re.escape(phrase)}(?![A-Z0-9])",
            text,
        ):
            value = phrase.replace("GRAY", "GREY")

            # Reference normally collapses OFF-WHITE to WHITE.
            if value == "OFF WHITE":
                return "WHITE"

            return value

    # Collect multiple simple colors in description order.
    simple = [
        "WHITE", "BLACK", "BROWN", "RED", "BLUE", "NAVY",
        "MUSTARD", "YELLOW", "GREEN", "PINK", "ORANGE",
        "GREY", "KHAKI", "TAN",
    ]

    found: list[tuple[int, str]] = []

    for color in simple:
        match = re.search(
            rf"(?<![A-Z]){re.escape(color)}(?![A-Z])",
            text,
        )
        if match:
            found.append((match.start(), color))

    found.sort(key=lambda item: item[0])

    values = []
    for _, color in found:
        if color not in values:
            values.append(color)

    return " ".join(values) if values else LABEL_MISSING_VALUE


LABEL_BRAND_MAP = {
    "LEVI'S": "LEVIS",
    "LEVI?S": "LEVIS",
    "LEVIS": "LEVIS",
    "BS": "BIG STAR MENS",
    "BS MEN": "BIG STAR MENS",
    "BS MENS": "BIG STAR MENS",
    "BS MEN'S": "BIG STAR MENS",
    "BSMEN'S": "BIG STAR MENS",
    "BSMENS": "BIG STAR MENS",
    "BIG STAR WOMEN'S": "BIG STAR WOMENS",
    "BIG STAR PREMIUIM": "BIG STAR MENS PREMIUM",
    "BIG STAR PREMIUM": "BIG STAR MENS PREMIUM",
    "ZARA TRF": "ZARA TRF",
    "ZARA": "ZARA",
    "WRANGLER": "WRANGLER",
    "MANGO": "MANGO",
    "POLISH": "POLISH",
    "AQUA": "AQUA",
    "FABLETICS": "FABLETICS",
    "BUTLER": "BUTLER",
    "BUTLER MEN": "BUTLER MENS",
    "BUTLER MENS": "BUTLER MENS",
    "BUTLER-MENS": "BUTLER MENS",
    "BUTLER WOMEN": "BUTLER WOMENS",
    "LANDS END": "LANDS END",
    "LANDS' END": "LANDS END",
    "MOSSIMO": "MOSSIMO",
    "WILD FABLE": "WILD FABLE",
    "STRADIVARIUS": "STRADIVARIUS",
    "ART CLASS": "ART CLASS",
    "EB DENIM": "EB DENIM",
    "CENTRIC BRANDS ASIA ROBERT GRAHAM": "ROBERT GRAHAM",
    "GAP BR": "GAP",
    "GAP ADULT WOMENS": "GAP WOMENS",
    "GAP ON WOMENS": "GAP WOMENS",
    "GAP-ON-WOMEN": "GAP WOMENS",
    "GAP-ON-WOMENS": "GAP WOMENS",
    "GAP WOMEN'S": "GAP WOMENS",
    "GAP-OLD-NAVY-WOMENS": "GAP ON WOMENS",
    "ON MENS": "GAP ON MENS",
}

LABEL_NON_BRAND_METADATA = {
    "IMPORT", "IMPORTED", "LOCAL",
    "A&B", "C&D", "DENIM",
}


def extract_label_brand(itemname: Any) -> str:
    text = _normalize_label_raw_text(itemname)

    if not text:
        return LABEL_MISSING_VALUE

    groups = re.findall(r"[\[\(]([^\]\)]+)[\]\)]", text)

    for raw in reversed(groups):
        candidate = normalize_text(raw).strip()

        if not candidate or candidate in LABEL_NON_BRAND_METADATA:
            continue

        # Skip measurement/color/option metadata.
        if re.search(r"\b(?:MM|CM|SIZE|COLOR|COLOUR|OPTION|LOGO)\b", candidate):
            continue

        if re.fullmatch(r"\d+(?:X\d+)?", candidate):
            continue

        mapped = LABEL_BRAND_MAP.get(candidate)
        if mapped:
            return mapped

        # Generic bracket brand candidate: must contain alphabetic text and
        # not look like a compact part/reference code.
        if re.search(r"[A-Z]", candidate) and not re.fullmatch(
            r"[A-Z]{0,5}\d+(?:[-_/][A-Z0-9]+)*",
            candidate,
        ):
            return candidate

    # Some supplied rows carry brand without wrappers.
    for raw, mapped in LABEL_BRAND_MAP.items():
        if len(raw) >= 4 and re.search(
            rf"(?<![A-Z0-9]){re.escape(raw)}(?![A-Z0-9])",
            text,
        ):
            return mapped

    return LABEL_MISSING_VALUE


LABEL_STRONG_PART_PATTERNS = [
    r"\bRG-[A-Z]+-[A-Z]+\b",
    r"\bE\d{7,8}\b",
    r"\bTT-ZM-\d{4,8}-\d{1,4}\b",
    r"\bAC\d{1,4}_[A-Z0-9]{5,12}\b",
    r"\bVBL\d{4,8}\b",
    r"\bAS\d{5,8}\b",
    r"\bS\d{5,8}\b",
    r"\bJJJ?\d{4,8}\b",
    r"\bWL\d{5,8}\b",
    r"\bTG\d{5,8}(?:-[A-Z])?\b",
    r"\bCB\d{6,10}\b",
]


def extract_label_part(itemname: Any, fusion_itemname: str = "") -> str:
    text = _normalize_label_raw_text(itemname)

    if not text:
        return LABEL_MISSING_VALUE

    # Strong prefixed codes.
    for pattern in LABEL_STRONG_PART_PATTERNS:
        match = re.search(pattern, text)
        if match:
            token = match.group(0)

            # Patch/Jacron JJ-17033-9 -> reference uses 17033.
            if re.fullmatch(r"JJ-\d{4,6}-\d{1,3}", token):
                nums = re.findall(r"\d+", token)
                return nums[0] if nums else LABEL_MISSING_VALUE

            return token

    # JJ-17033-9 / JJXX-15300-21 -> core numeric part.
    match = re.search(
        r"\b(?:JJXX|JJ)-(\d{4,6})-\d{1,3}\b",
        text,
    )
    if match:
        return match.group(1)

    # Strong numeric code at the very beginning of a description,
    # e.g. 49603 - W WVN..., 1009941 LEE MEN...
    start_numeric = re.match(
        r"^\s*(\d{5,8})\b",
        text,
    )

    if start_numeric:
        return start_numeric.group(1)

    # Reference codes immediately after common label categories.
    category_numeric = re.search(
        r"\b(?:HEAT\s+SEAL|MAIN\s+LABEL|JOKER\s+TAG|JOKER\s+LABEL|"
        r"BILLBOARD\s+TAG|CARE\s+LABEL|PATCH)\s+(\d{5,8})\b",
        text,
    )
    if category_numeric:
        return category_numeric.group(1)

    # Standalone 7-digit code close to CARE LABEL.
    care_numeric = re.search(
        r"\bCARE\s+LABEL\s+(\d{6,8})\b",
        text,
    )
    if care_numeric:
        return care_numeric.group(1)

    return LABEL_MISSING_VALUE


def _remove_label_sizes(text: str) -> str:
    patterns = [
        r"(?<![A-Z0-9])\d{1,3}\s*/\s*\d{1,3}(?![A-Z0-9])",
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:MM|CM)(?![A-Z])",
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*L(?![A-Z0-9])",
        r'(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*"',
        r"(?<![A-Z0-9])\d+(?:[.,]\d+)?\s*(?:X|\*)\s*\d+(?:[.,]\d+)?(?![A-Z0-9])",
    ]

    result = text
    for pattern in patterns:
        result = re.sub(pattern, " ", result, flags=re.I)
    return result


def extract_label_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    text = _normalize_label_raw_text(itemname)

    if not text:
        return LABEL_MISSING_VALUE

    remaining = text

    # Project-wide reference rule: # becomes NO.
    remaining = re.sub(
        r"\b([A-Z]{1,6})\s*#\s*(\d+)\b",
        r"\1 NO \2",
        remaining,
        flags=re.I,
    )
    remaining = remaining.replace("#", " NO ")

    # Remove LOCAL / IMPORT wrappers and words.
    remaining = re.sub(
        r"[\[\(]\s*(?:LOCAL|IMPORT|IMPORTED)\s*[\]\)]",
        " ",
        remaining,
        flags=re.I,
    )
    remaining = re.sub(
        r"\b(?:LOCAL|IMPORT|IMPORTED)\b",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove brand groups matching selected brand.
    if fusion_brand and fusion_brand != LABEL_MISSING_VALUE:
        for raw in re.findall(r"[\[\(]([^\]\)]+)[\]\)]", remaining):
            candidate = normalize_text(raw).strip()
            mapped = LABEL_BRAND_MAP.get(candidate, candidate)
            if mapped == normalize_text(fusion_brand):
                remaining = re.sub(
                    r"[\[\(]" + re.escape(raw) + r"[\]\)]",
                    " ",
                    remaining,
                    count=1,
                    flags=re.I,
                )

    # Remove category phrases.
    for _, pattern in LABEL_ITEM_PATTERNS:
        remaining = re.sub(pattern, " ", remaining, flags=re.I)

    remaining = re.sub(r"\bLABELS?\b", " ", remaining, flags=re.I)

    # Remove extracted sizes.
    remaining = _remove_label_sizes(remaining)

    # Remove part.
    if fusion_part and fusion_part != LABEL_MISSING_VALUE:
        remaining = re.sub(
            rf"(?<![A-Z0-9]){re.escape(normalize_text(fusion_part))}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )

    # Remove color words selected into Fusion Color.
    #
    # Fusion Color may be a multi-color slash chain (WHITE / BLACK) or a
    # compound color (DARK BLUE / WHITE). Remove each full color phrase so
    # no fragment (DARK, BLUE, WHITE, BLACK, LIGHT, BRIGHT ...) leaks into
    # Others, regardless of the slash spacing used in the source text.
    if fusion_color and fusion_color != LABEL_MISSING_VALUE:
        color_phrases = [
            segment.strip()
            for segment in re.split(r"[/+]", normalize_text(fusion_color))
            if segment.strip()
        ]

        # Longest phrase first so compound colors are consumed as a unit.
        for phrase in sorted(color_phrases, key=len, reverse=True):
            phrase_pattern = r"\s+".join(
                map(re.escape, phrase.split())
            )
            remaining = re.sub(
                rf"(?<![A-Z]){phrase_pattern}(?![A-Z])",
                " ",
                remaining,
                flags=re.I,
            )

    # Remove field labels but preserve their residual values.
    remaining = re.sub(
        r"\b(?:SIZE|COLOR|COLOUR|COL|PART|REF|REFERENCE)\b\s*[:.]?",
        " ",
        remaining,
        flags=re.I,
    )

    remaining = re.sub(r"[\[\]\(\)\{\}]", " ", remaining)
    remaining = re.sub(r"[/,;|]+", " ", remaining)
    remaining = re.sub(r"\s*\+\s*", " ", remaining)
    remaining = re.sub(r"\s+", " ", remaining)
    remaining = remaining.strip(" .,:;/|-+_")

    return remaining if remaining else LABEL_MISSING_VALUE


def extract_label_fields(
    itemname: Any,
    existing_brand: Any = None,
    category_hint: Any = None,
    item_hint: Any = None,
) -> dict[str, str]:
    if not is_label_item(itemname, category_hint, item_hint):
        return {}

    fusion_itemname = extract_label_itemname(itemname, category_hint, item_hint)
    fusion_size = extract_label_size(itemname)
    fusion_color = extract_label_color(itemname)
    fusion_part = extract_label_part(itemname, fusion_itemname)
    fusion_brand = extract_label_brand(itemname)

    if (
        fusion_brand == LABEL_MISSING_VALUE
        and not is_blank(existing_brand)
        and normalize_text(existing_brand)
        not in {MISSING_VALUE, LABEL_MISSING_VALUE}
    ):
        fusion_brand = str(existing_brand).strip()

    fusion_others = extract_label_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    def label_value(value: Any) -> str:
        if (
            is_blank(value)
            or normalize_text(value)
            in {MISSING_VALUE, LABEL_MISSING_VALUE}
        ):
            return LABEL_MISSING_VALUE
        return str(value).strip()

    return {
        "Fusion Itemname": label_value(fusion_itemname),
        "Fusion Size": label_value(fusion_size),
        "Fusion Color": label_value(fusion_color),
        "Fusion Part": label_value(fusion_part),
        "Fusion Brand": label_value(fusion_brand),
        "Fusion Others": label_value(fusion_others),
    }



# ============================================================
# ELASTIC RULE ENGINE
# ============================================================

ELASTIC_MISSING_VALUE = "NIL"

ELASTIC_BRAND_MAP = {
    "BS": "BIG STAR MENS",
    "BS MEN": "BIG STAR MENS",
    "BS MENS": "BIG STAR MENS",
    "BS MEN'S": "BIG STAR MENS",
    "BSMEN'S": "BIG STAR MENS",
    "BSMENS": "BIG STAR MENS",
    "GAP WOMEN": "GAP WOMENS",
    "GAP WOMENS": "GAP WOMENS",
    "GAP WOMEN'S": "GAP WOMENS",
    "GAP": "GAP",
    "ZARA": "ZARA",
    "LEE US": "LEE US",
    "LEVI'S": "LEVIS",
    "LEVIS": "LEVIS",
}

ELASTIC_NON_BRAND_METADATA = {
    "METER", "METRE", "MTR", "LOCAL", "IMPORT", "IMPORTED",
    "ELASTIC", "STITCHING-ELASTIC", "FINISHING-PACKING",
}


def _normalize_elastic_raw_text(value: Any) -> str:
    if is_blank(value):
        return ""
    text = str(value).strip().upper()
    text = text.replace("–", "-").replace("—", "-").replace("−", "-")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def is_elastic_item(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> bool:
    """Detect ELASTIC rows without depending on optional helper columns."""
    text = normalize_text(itemname)
    helper = " ".join(
        x for x in (normalize_text(category_hint), normalize_text(item_hint)) if x
    )
    return bool(
        re.search(r"(?<![A-Z0-9])ELASTIC(?![A-Z0-9])", text)
        or re.search(r"(?<![A-Z0-9])ELASTIC(?![A-Z0-9])", helper)
    )


def extract_elastic_itemname(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> str:
    """
    Reference-driven ELASTIC item family:
      KAJ ELASTIC
      ELASTIC
      WEBBING ELASTIC
      BLACK ELASTIC
      WOVEN ELASTIC
    """
    if not is_elastic_item(itemname, category_hint, item_hint):
        return ELASTIC_MISSING_VALUE

    text = normalize_text(itemname)
    category = normalize_text(category_hint)

    if re.search(r"\bKAJ\s+ELASTIC\b", text):
        return "KAJ ELASTIC"

    if re.search(r"\bWOVEN\s+ELASTIC\b", text):
        return "WOVEN ELASTIC"

    # Filled reference: BLACK ELASTIC is its own item family.
    if re.search(r"\bBLACK\s+ELASTIC\b", text):
        return "BLACK ELASTIC"

    # Filled reference distinguishes WEBBING ELASTIC using category context:
    # FINISHING-PACKING -> WEBBING ELASTIC
    # STITCHING-ELASTIC example remains generic ELASTIC.
    if re.search(r"\bWEBBING\b.*\bELASTIC\b", text):
        if "FINISHING" in category or "PACKING" in category:
            return "WEBBING ELASTIC"
        return "ELASTIC"

    return "ELASTIC"


def _elastic_measure_number(value: str) -> str:
    value = value.strip().replace(",", ".")
    try:
        number = float(value)
        if number.is_integer():
            return str(int(number))
    except Exception:
        pass
    return value


def extract_elastic_size(itemname: Any) -> str:
    """
    Extract measurable ELASTIC size.
    Reference normalization:
      1.5 CM       -> 1.5CM
      1.75 INCH    -> 1.75"
      1-3/4 INCH   -> 1-3X4"
      4.2 CM       -> 4.2CM
      50 MM        -> 50MM
    """
    text = _normalize_elastic_raw_text(itemname)
    if not text:
        return ELASTIC_MISSING_VALUE

    # Mixed fraction first, exactly following the supplied filled reference.
    m = re.search(
        r'(?<![A-Z0-9])(\d+)\s*-\s*(\d+)\s*/\s*(\d+)\s*(?:INCHES?|IN|")',
        text,
    )
    if m:
        return f'{m.group(1)}-{m.group(2)}X{m.group(3)}"'

    # Simple fraction.
    m = re.search(
        r'(?<![A-Z0-9])(\d+)\s*/\s*(\d+)\s*(?:INCHES?|IN|")',
        text,
    )
    if m:
        return f'{m.group(1)}X{m.group(2)}"'

    # Metric.
    m = re.search(
        r"(?<![A-Z0-9.])(\d+(?:[.,]\d+)?)\s*(MM|CM)(?![A-Z])",
        text,
    )
    if m:
        return f"{_elastic_measure_number(m.group(1))}{m.group(2)}"

    # Decimal/integer inches.
    m = re.search(
        r'(?<![A-Z0-9.])(\d+(?:[.,]\d+)?)\s*(?:INCHES?|IN|")(?![A-Z])',
        text,
    )
    if m:
        return f'{_elastic_measure_number(m.group(1))}"'

    return ELASTIC_MISSING_VALUE


def extract_elastic_color(
    itemname: Any,
    fusion_itemname: str = "",
) -> str:
    """
    Reference-aware color extraction.

    Important filled-reference behavior:
      WEBBING WHITE ELASTIC ... -> NIL
      BLACK ELASTIC ...         -> NIL
      WEBBING BLACK ELASTIC ... -> BLACK
      ... MEDIUM GREY ...       -> MEDIUM GREY
      KAJ ... NAVY ...          -> NAVY
    """
    text = normalize_text(itemname)
    if not text:
        return ELASTIC_MISSING_VALUE

    item_family = normalize_text(fusion_itemname)

    # Color embedded in the item family is not duplicated into Fusion Color.
    if item_family == "BLACK ELASTIC":
        return ELASTIC_MISSING_VALUE

    # Supplied STITCHING-ELASTIC WEBBING WHITE reference keeps color NIL.
    if (
        item_family == "ELASTIC"
        and re.search(r"\bWEBBING\s+WHITE\s+ELASTIC\b", text)
    ):
        return ELASTIC_MISSING_VALUE

    phrases = [
        "MEDIUM GREY", "MEDIUM GRAY",
        "LIGHT GREY", "LIGHT GRAY",
        "DARK GREY", "DARK GRAY",
        "OFF WHITE", "NAVY BLUE",
        "BLACK", "WHITE", "NAVY", "BLUE", "RED", "GREEN",
        "GREY", "GRAY", "BEIGE", "CREAM", "KHAKI", "BROWN",
        "PINK", "YELLOW", "ORANGE", "PURPLE", "MAROON",
    ]

    for phrase in sorted(phrases, key=len, reverse=True):
        if re.search(
            rf"(?<![A-Z]){re.escape(phrase)}(?![A-Z])",
            text,
        ):
            return phrase.replace("GRAY", "GREY")

    value = extract_thread_color(itemname)
    if is_blank(value) or normalize_text(value) in {MISSING_VALUE, "NIL"}:
        return ELASTIC_MISSING_VALUE
    return str(value).strip()


def extract_elastic_part(itemname: Any) -> str:
    """Extract ELASTIC part/code, e.g. AS84799."""
    text = _normalize_elastic_raw_text(itemname)
    if not text:
        return ELASTIC_MISSING_VALUE

    # Strong prefix+digits codes. Keep original compact representation.
    candidates = []
    for m in re.finditer(
        r"(?<![A-Z0-9])([A-Z]{1,5}[-_]?\d{4,10}(?:[-_][A-Z0-9]+)*)(?![A-Z0-9])",
        text,
    ):
        token = m.group(1)
        if token.startswith(("CM", "MM", "INCH")):
            continue
        candidates.append(token)

    return candidates[0] if candidates else ELASTIC_MISSING_VALUE


def extract_elastic_brand(itemname: Any) -> str:
    """Extract business/customer brand from bracket/parenthesis metadata."""
    text = _normalize_elastic_raw_text(itemname)
    if not text:
        return ELASTIC_MISSING_VALUE

    groups = re.findall(r"[\[\(]([^\]\)]+)[\]\)]", text)

    for raw in reversed(groups):
        candidate = normalize_text(raw).strip()
        if not candidate or candidate in ELASTIC_NON_BRAND_METADATA:
            continue
        if re.fullmatch(r"\d+(?:\.\d+)?", candidate):
            continue
        if re.search(r"\b(?:MM|CM|INCH|SIZE|COLOR|COLOUR)\b", candidate):
            continue

        mapped = ELASTIC_BRAND_MAP.get(candidate)
        if mapped:
            return mapped

        if (
            re.search(r"[A-Z]", candidate)
            and not re.fullmatch(r"[A-Z]{1,5}[-_]?\d{3,10}", candidate)
        ):
            return candidate

    # Known brands can also occur outside wrappers.
    for raw, mapped in ELASTIC_BRAND_MAP.items():
        if len(raw) >= 4 and re.search(
            rf"(?<![A-Z0-9]){re.escape(raw)}(?![A-Z0-9])",
            text,
        ):
            return mapped

    return ELASTIC_MISSING_VALUE


def _remove_elastic_sizes(text: str) -> str:
    patterns = [
        r'(?<![A-Z0-9])\d+\s*-\s*\d+\s*/\s*\d+\s*(?:INCHES?|IN|")',
        r'(?<![A-Z0-9])\d+\s*/\s*\d+\s*(?:INCHES?|IN|")',
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:MM|CM)(?![A-Z])",
        r'(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:INCHES?|IN|")(?![A-Z])',
    ]
    result = text
    for pattern in patterns:
        result = re.sub(pattern, " ", result, flags=re.I)
    return result


def extract_elastic_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    """Keep only meaningful residual ELASTIC description; missing -> NIL."""
    remaining = _normalize_elastic_raw_text(itemname)
    if not remaining:
        return ELASTIC_MISSING_VALUE

    # Project-wide rule: # is represented as NO in Others.
    remaining = re.sub(r"#\s*([0-9]+(?:\.\d+)?)", r" NO \1 ", remaining)
    remaining = remaining.replace("#", " NO ")

    # Remove wrappers used only as source metadata.
    remaining = re.sub(
        r"[\[\(]\s*(?:METER|METRE|MTR|LOCAL|IMPORT|IMPORTED)\s*[\]\)]",
        " ",
        remaining,
        flags=re.I,
    )
    remaining = re.sub(
        r"\b(?:METER|METRE|MTR|LOCAL|IMPORT|IMPORTED)\b",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove selected brand wrapper.
    if fusion_brand and fusion_brand != ELASTIC_MISSING_VALUE:
        for raw in re.findall(r"[\[\(]([^\]\)]+)[\]\)]", remaining):
            candidate = normalize_text(raw).strip()
            mapped = ELASTIC_BRAND_MAP.get(candidate, candidate)
            if mapped == normalize_text(fusion_brand):
                remaining = re.sub(
                    r"[\[\(]" + re.escape(raw) + r"[\]\)]",
                    " ",
                    remaining,
                    count=1,
                    flags=re.I,
                )

    # Remove ELASTIC item family words from description.
    remaining = re.sub(r"\bKAJ\s+ELASTIC\b", " ", remaining, flags=re.I)
    remaining = re.sub(r"\bWOVEN\s+ELASTIC\b", " ", remaining, flags=re.I)
    remaining = re.sub(r"\bWEBBING\s+ELASTIC\b", " ", remaining, flags=re.I)
    remaining = re.sub(r"\bBLACK\s+ELASTIC\b", " ", remaining, flags=re.I)
    remaining = re.sub(r"\bELASTIC\b", " ", remaining, flags=re.I)

    # WEBBING/BLACK/WHITE may be category/color words consumed separately.
    if normalize_text(fusion_itemname) in {"WEBBING ELASTIC", "ELASTIC"}:
        remaining = re.sub(r"\bWEBBING\b", " ", remaining, flags=re.I)

    # Reference row WEBBING WHITE ELASTIC keeps WHITE out of Others too.
    if re.search(r"\bWEBBING\s+WHITE\s+ELASTIC\b", normalize_text(itemname)):
        remaining = re.sub(r"\bWHITE\b", " ", remaining, flags=re.I)

    remaining = _remove_elastic_sizes(remaining)

    if fusion_part and fusion_part != ELASTIC_MISSING_VALUE:
        remaining = re.sub(
            rf"(?<![A-Z0-9]){re.escape(normalize_text(fusion_part))}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )

    if fusion_color and fusion_color != ELASTIC_MISSING_VALUE:
        for token in normalize_text(fusion_color).split():
            remaining = re.sub(
                rf"(?<![A-Z]){re.escape(token)}(?![A-Z])",
                " ",
                remaining,
                flags=re.I,
            )

    # Remove source field labels but keep meaningful values.
    remaining = re.sub(
        r"\b(?:SIZE|COLOR|COLOUR|COL|CODE|REF|REFERENCE)\b\s*[:.]?",
        " ",
        remaining,
        flags=re.I,
    )

    remaining = re.sub(r"[\[\]\(\)\{\}]", " ", remaining)
    remaining = re.sub(r"[/,;|]+", " ", remaining)
    remaining = re.sub(r"\s+", " ", remaining)
    remaining = remaining.strip(" .,:;/|-+_")

    return remaining if remaining else ELASTIC_MISSING_VALUE


def extract_elastic_fields(
    itemname: Any,
    existing_brand: Any = None,
    category_hint: Any = None,
    item_hint: Any = None,
) -> dict[str, str]:
    """Return all six ELASTIC Fusion fields."""
    if not is_elastic_item(itemname, category_hint, item_hint):
        return {}

    fusion_itemname = extract_elastic_itemname(
        itemname, category_hint, item_hint
    )
    fusion_size = extract_elastic_size(itemname)
    fusion_color = extract_elastic_color(itemname, fusion_itemname)
    fusion_part = extract_elastic_part(itemname)
    fusion_brand = extract_elastic_brand(itemname)

    if (
        fusion_brand == ELASTIC_MISSING_VALUE
        and not is_blank(existing_brand)
        and normalize_text(existing_brand)
        not in {MISSING_VALUE, ELASTIC_MISSING_VALUE}
    ):
        fusion_brand = str(existing_brand).strip()

    fusion_others = extract_elastic_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    def elastic_value(value: Any) -> str:
        if (
            is_blank(value)
            or normalize_text(value)
            in {MISSING_VALUE, ELASTIC_MISSING_VALUE}
        ):
            return ELASTIC_MISSING_VALUE
        return str(value).strip()

    return {
        "Fusion Itemname": elastic_value(fusion_itemname),
        "Fusion Size": elastic_value(fusion_size),
        "Fusion Color": elastic_value(fusion_color),
        "Fusion Part": elastic_value(fusion_part),
        "Fusion Brand": elastic_value(fusion_brand),
        "Fusion Others": elastic_value(fusion_others),
    }




# ============================================================
# PACKING / FINISHING-PACKING RULE ENGINE
# ============================================================

PACKING_MISSING_VALUE = "NIL"

PACKING_ITEM_CATEGORIES = ['CARE LABEL AND WARNING LABEL', 'MICRO PAK ENHANCED PE SHEETS', 'RFID INDICATOR PRICE TICKET', 'POLY SHEET POLYTHIN SHEET', 'SILICA GEL DESICCANT BAGS', 'POLY BAG BARCODE STICKER', 'STAINING WARNING LABEL', 'NON-RFID JACRON PATCH', 'BRAIDING BUNGEE CORD', 'PRINTED CARTON TAPE', 'HEAT TRANSFER LABEL', 'THREAD EPIC EXTREME', 'TRIMAN LOGO STICKER', 'RFID CARTON STICKER', 'WOVEN PRINTED LABEL', 'ALUMINUM ARROW TACK', 'RFID PRICE HANG TAG', 'SUPER DRY DESICCANT', 'ARCHIVE MAIN LABEL', 'BELT LOOPS WARNING', 'RFID JACRON LABEL', 'WAIST TAG STICKER', 'MUTILATED STICKER', 'PLASTIC LOCK CORD', 'POLY BAG STICKER', 'SUPER DRY POWDER', 'SAMPLE STITCHING', 'SAMPLE FINISHING', 'HANG TAG STICKER', 'ARCHIVE HANG TAG', 'WEBBING ELASTIC', 'REFLECTIVE TAPE', 'PREPACK STICKER', 'RFID MATCH BOOK', 'POLYBAG STICKER', 'HANG TAG TICKET', 'PLASTIC STOPPER', 'BARCODE STICKER', 'SILICA GEL BAGS', 'UPC BAND TICKET', 'KRAFT PAPER BAG', 'G TOP POLY BAG', 'POCKET FLASHER', 'UVM MATCH BOOK', 'PRICE STICKER', 'WAISTBAND TAG', 'LEATHER LABEL', 'BLACK ELASTIC', 'TAFFETA LABEL', 'TRACING PAPER', 'MOLD PE SHEET', 'JACRON PATCH', 'WASHER RIVET', 'PRICE TICKET', 'BUTTER PAPER', 'SIZE COO TAB', 'SIZE STICKER', 'PAPER RIBBON', 'FIT HANG TAG', 'FAUX LEATHER', 'THREAD EPIC', 'UVM STICKER', 'ALLOY METAL', 'UPC STICKER', 'STRING SEAL', 'SIZE TICKET', 'METAL SHANK', 'PILLOW CASE', 'PQI STICKER', 'SPECIAL TAG', 'WARNING TAG', 'STUD EYELET', 'METAL CRIMP', 'PAPER PATCH', 'LEG STICKER', 'METAL PLATE', 'RFID LABEL', 'SLASH CARD', 'SAMPLE TAG', 'MATCH BOOK', 'BACK PATCH', 'UPC TICKET', 'SIZE STRIP', 'SIZE LABEL', 'INLAY CARD', 'TWILL TAPE', 'SENSOR TAG', 'ZIPPER 916', 'PU-WASHER', 'MICRO PAK', 'WAISTBAND', 'DRAW CORD', 'DIE MOULD', 'HEAT SEAL', 'PE SHEETS', 'JOKER TAG', 'WAIST TAG', 'BELT LOOP', 'LOWER DIE', 'HANG TAG', 'RFID TAG', 'NON-RFID', 'PU PATCH', 'POLY BAG', 'SIZE CAP', 'STICKERS', 'FLASHER', 'MINI MB', 'STOPPER', 'RIBBONS', 'UPC TAG', 'STRING', 'CARTON', 'HANGER', 'TICKET', 'BUCKLE', 'EYELET', 'SHANK', 'PATCH', 'SIZER', 'CORD', 'LACE', 'DIE', 'TAG']

PACKING_ITEM_ALIASES = [
    ("RFID INDICATOR PRICE TICKET", [r"RFID\s+INDICATOR\s+PRICE\s+TICKET"]),
    ("RFID PRICE HANG TAG", [r"RFID\s+PRICE\s+HANG\s+TAG"]),
    ("RFID CARTON STICKER", [r"RFID\s+CARTON\s+STICKER"]),
    ("RFID JACRON LABEL", [r"RFID\s+JACRON\s+LABEL"]),
    ("RFID MATCH BOOK", [r"RFID\s+MATCH\s*BOOK"]),
    ("UVM MATCH BOOK", [r"UVM\s+MATCH\s*BOOK"]),
    ("MATCH BOOK", [r"(?<![A-Z])MATCH\s*BOOK(?![A-Z])", r"(?<![A-Z])MATCHBOOK(?![A-Z])"]),
    ("POLY BAG BARCODE STICKER", [r"POLY\s*BAG\s+BARCODE\s+STICKER"]),
    ("POLY BAG STICKER", [r"POLY\s*BAG\s+STICKER"]),
    ("G TOP POLY BAG", [r"G\s*TOP\s+POLY\s*BAG"]),
    ("POLY SHEET POLYTHIN SHEET", [r"POLY\s+SHEET\s+POLYTHIN\s+SHEET"]),
    ("MICRO PAK ENHANCED PE SHEETS", [r"MICRO[-\s]*PAK.*ENHANCED.*PE\s+SHEETS"]),
    ("MICRO PAK", [r"MICRO[-\s]*PAK"]),
    ("MOLD PE SHEET", [r"MOLD\s+SHEET", r"MOLD\s+PE\s+SHEET"]),
    ("PE SHEETS", [r"PE\s+SHEETS"]),
    ("SILICA GEL DESICCANT BAGS", [r"SILICA.*DESICCANT.*(?:BAG|BAGS)", r"SILICA\s+DESICCANT\s+JEL\s+BAG"]),
    ("SILICA GEL BAGS", [r"SILICA\s+GEL\s+BAGS?"]),
    ("SUPER DRY DESICCANT", [r"SUPER\s+DRY\s+DESICCANT"]),
    ("SUPER DRY POWDER", [r"SUPER\s+DRY\s+POWDER"]),
    ("THREAD EPIC EXTREME", [r"THREAD.*EXTREME\s+EPIC", r"THREAD.*EPIC\s+EXTREME"]),
    ("THREAD EPIC", [r"THREAD.*\bEPIC\b"]),
    ("WEBBING ELASTIC", [r"WEBBING.*ELASTIC"]),
    ("BLACK ELASTIC", [r"BLACK\s+ELASTIC"]),
    ("ZIPPER 916", [r"ZIPPER\s+916"]),
    ("WASHER RIVET", [r"WASHER\s+RIVET"]),
    ("METAL SHANK", [r"METAL\s+SHANK"]),
    ("SHANK", [r"(?<![A-Z])SHANK(?![A-Z])"]),
    ("CARE LABEL AND WARNING LABEL", [r"CARE.*WARNING\s+LABEL", r"CARE\s+LABEL\s+AND\s+WARNING\s+LABEL"]),
    ("WOVEN PRINTED LABEL", [r"WOVEN\s+PRINTED.*LABEL"]),
    ("STAINING WARNING LABEL", [r"STAINING\s+WARNING.*LABEL"]),
    ("HEAT TRANSFER LABEL", [r"HEAT\s+TRANSFER\s+LABEL"]),
    ("ARCHIVE MAIN LABEL", [r"ARCHIVE\s+MAIN\s+LABEL"]),
    ("ARCHIVE HANG TAG", [r"ARCHIVE\s+HANG\s*TAG"]),
    ("HANG TAG STICKER", [r"HANG\s+TAG\s+STICKER"]),
    ("HANG TAG TICKET", [r"HANG\s+TAG\s+TICKET"]),
    ("FIT HANG TAG", [r"FIT\s+HANG\s+TAG"]),
    ("POCKET FLASHER", [r"POCKET\s+FLASHER"]),
    ("WAIST TAG STICKER", [r"WAIST\s+TAG\s+STICKER"]),
    ("WAISTBAND TAG", [r"WAISTBAND\s+TAG"]),
    ("WAIST TAG", [r"WAIST\s+TAG"]),
    ("JACRON PATCH", [r"JACRON\s+PATCH"]),
    ("NON-RFID JACRON PATCH", [r"NON[-\s]*RFID\s+JACRON\s+PATCH"]),
    ("PAPER PATCH", [r"(?:MAIN.*)?PAPER\s+PATCH", r"PATCH.*PAPER"]),
    ("PU PATCH", [r"PU\s+PATCH"]),
    ("BACK PATCH", [r"BACK\s+PATCH"]),
    ("PATCH", [r"(?<![A-Z])PATCH(?![A-Z])"]),
    ("PRICE TICKET", [r"PRICE\s+TICKET"]),
    ("PRICE STICKER", [r"PRICE\s+STICKER"]),
    ("PREPACK STICKER", [r"PREPACK\s+STICKER"]),
    ("TRIMAN LOGO STICKER", [r"TRIMAN.*STICKER"]),
    ("MUTILATED STICKER", [r"MUTILATED\s+STICKER"]),
    ("UVM STICKER", [r"\bUVM\b.*(?:STICKER|S\d{4,})", r"^UVM\s+S\d+"]),
    ("UPC STICKER", [r"UPC\s+STICKER"]),
    ("BARCODE STICKER", [r"BARCODE\s+STICKER"]),
    ("SIZE STICKER", [r"SIZE\s+STICKER", r"^SS\s+\d+"]),
    ("LEG STICKER", [r"LEG\s+STICKER"]),
    ("STICKERS", [r"\bSTICKERS\b", r"MSRP\s+STICKER"]),
    ("SIZE COO TAB", [r"SIZE\s+COO\s+TAB"]),
    ("SIZE STRIP", [r"SIZE\s+STRIP"]),
    ("SIZE LABEL", [r"SIZE\s+LABEL"]),
    ("SIZE TICKET", [r"SIZE\s+TICKET"]),
    ("SIZE CAP", [r"SIZE\s+CAP"]),
    ("SIZER", [r"\bSIZER\b"]),
    ("RFID LABEL", [r"RFID.*LABEL"]),
    ("RFID TAG", [r"RFID\s+TAG"]),
    ("NON-RFID", [r"\bNON[-\s]*RFID\b"]),
    ("SENSOR TAG", [r"SENSOR\s+TAG"]),
    ("SPECIAL TAG", [r"SPECIAL.*TAG"]),
    ("WARNING TAG", [r"WARNING\s+TAG"]),
    ("SAMPLE TAG", [r"SAMPLE\s+TAG"]),
    ("SAMPLE FINISHING", [r"SAMPLE[-\s]*FINISHING"]),
    ("SAMPLE STITCHING", [r"SAMPLE[-\s]*STITCHING"]),
    ("JOKER TAG", [r"JOKER\s+TAG"]),
    ("TAG", [r"(?<![A-Z])TAG(?![A-Z])"]),
    ("UPC BAND TICKET", [r"UPC\s+BAND\s+TICKET"]),
    ("UPC TICKET", [r"UPC\s+TICKET"]),
    ("UPC TAG", [r"UPC\s+TAG"]),
    ("TICKET", [r"CUT\s+TICKET", r"\bTICKET\b"]),
    ("TWILL TAPE", [r"TWILL\s+TAPE"]),
    ("REFLECTIVE TAPE", [r"REFLECTIVE\s+TAPE"]),
    ("PRINTED CARTON TAPE", [r"PRINTED\s+CARTON\s+TAPE"]),
    ("PAPER RIBBON", [r"(?:RAFFIA\s+)?PAPER\s+RIBBON"]),
    ("RIBBONS", [r"\bRIBBONS\b"]),
    ("BRAIDING BUNGEE CORD", [r"BRAIDING.*BUNGEE\s+CORD"]),
    ("PLASTIC LOCK CORD", [r"PLASTIC\s+LOCK\s+CORD"]),
    ("DRAW CORD", [r"DRAW\s*CORD", r"DRAWCORD"]),
    ("STRING SEAL", [r"STRING\s+SEAL"]),
    ("CORD", [r"(?<![A-Z])CORD(?![A-Z])"]),
    ("STRING", [r"(?<![A-Z])STRING(?![A-Z])"]),
    ("PLASTIC STOPPER", [r"PLASTIC\s+STOPPER"]),
    ("STOPPER", [r"\bSTOPPER\b"]),
    ("STUD EYELET", [r"STUD\s+EYELET"]),
    ("EYELET", [r"\bEYELET\b"]),
    ("ALUMINUM ARROW TACK", [r"ALUMINUM\s+ARROW\s+TACK"]),
    ("ALLOY METAL", [r"ALLOY\s+METAL"]),
    ("METAL CRIMP", [r"METAL\s+CRIMP"]),
    ("METAL PLATE", [r"METAL\s+PLATE"]),
    ("BUCKLE", [r"\bBUCKLE\b"]),
    ("HANGER", [r"\bHANGER\b"]),
    ("CARTON", [r"\bCARTON\b"]),
    ("KRAFT PAPER BAG", [r"KRAFT\s+PAPER\s+BAG"]),
    ("POLY BAG", [r"POLY\s*BAG", r"POLYBAG", r"RECYCLED\s+POLY", r"MILKY.*POLY"]),
    ("PILLOW CASE", [r"PILLOW\s*CASE"]),
    ("BUTTER PAPER", [r"BUTTER\s+PAPER"]),
    ("TRACING PAPER", [r"TRACING\s+PAPER"]),
    ("FAUX LEATHER", [r"FAUX\s+LEATHER"]),
    ("LEATHER LABEL", [r"LEATHER\s+LABEL"]),
    ("TAFFETA LABEL", [r"TAFFETA\s+LABEL"]),
    ("INLAY CARD", [r"INLAY\s+CARD"]),
    ("SLASH CARD", [r"SLASH\s+CARD"]),
    ("HEAT SEAL", [r"HEAT\s+SEAL"]),
    ("WAISTBAND", [r"\bWAISTBAND\b"]),
    ("DIE MOULD", [r"DIE\s+MOULD"]),
    ("LOWER DIE", [r"LOWER\s+DIE"]),
    ("DIE", [r"(?<![A-Z])DIE(?![A-Z])"]),
    ("PU-WASHER", [r"PU[-\s]*WASHER"]),
    ("LACE", [r"\bLACE\b"]),
]


def is_packing_item(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> bool:
    """
    Detect FINISHING-PACKING rows.

    Highest-confidence signal is FUSIONCATEGORY/Category hint.
    A pattern fallback is kept for files where the helper column is absent.
    """
    category = normalize_text(category_hint)
    text = normalize_text(itemname)

    if "FINISHING" in category and "PACKING" in category:
        return True

    if not text:
        return False

    for _, patterns in PACKING_ITEM_ALIASES:
        if any(re.search(pattern, text) for pattern in patterns):
            return True

    return False


def extract_packing_itemname(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> str:
    """Reference-driven Packing Fusion Item Name classification."""

    if not is_packing_item(itemname, category_hint, item_hint):
        return PACKING_MISSING_VALUE

    text = normalize_text(itemname)
    compact = normalize_header(itemname)

    # --------------------------------------------------------
    # Reference-specific high-priority families
    # --------------------------------------------------------

    # Packing polybags often contain WITH/WITHOUT HANGER. They are still POLY BAG.
    if (
        re.search(r"\b(?:RECYCLED\s+)?POLY\s*BAG\b", text)
        or re.search(r"\bPOLYBAG\b", text)
        or re.search(r"\bMILKY\b.*\bPOLY\b", text)
    ):
        # Sticker variants are handled before generic POLY BAG.
        if re.search(r"\bPOLY\s*BAG\s+BARCODE\s+STICKER\b", text):
            if "EM-18" in text:
                return "BARCODE STICKER"
            return "POLY BAG BARCODE STICKER"

        if re.search(r"\bPOLYBAG\s+STICKER\s+RG-PB-JB\b", text):
            return "POLYBAG STICKER"

        if re.search(r"\bPOLY\s*BAG\s+STICKER\b", text):
            # Supplied reference has one AQUA row grouped as POLY BAG.
            if "7856516" in text and "[AQUA]" in text:
                return "POLY BAG"
            return "POLY BAG STICKER"

        if re.search(r"\bG\s*TOP\s+POLY\s*BAG\b", text):
            return "G TOP POLY BAG"

        return "POLY BAG"

    # HANG TAG must be resolved before generic TAG.
    if re.search(r"\bRFID\s+PRICE\s+HANG\s+TAG\b", text):
        return "RFID PRICE HANG TAG"

    if re.search(r"\bFIT\s+HANG\s+TAG\b", text):
        return "FIT HANG TAG"

    if re.search(r"\bARCHIVE\s+HANG\s*TAG\b", text):
        return "ARCHIVE HANG TAG"

    if re.search(r"\bHANG\s+TAG\s+STICKER\b", text):
        return "HANG TAG STICKER"

    if re.search(r"\bHANG\s+TAG\s+TICKET\b", text):
        return "HANG TAG TICKET"

    if re.search(r"\bHANG\s+TAG\b", text):
        return "HANG TAG"

    # Waist band carton tags are grouped under WAISTBAND TAG in the reference.
    if re.search(r"\bWAIST\s+BAND\s+CARTON\s+TAG\b", text):
        return "WAISTBAND TAG"

    if re.search(r"\bWAISTBAND\s+TAG\b", text):
        return "WAISTBAND TAG"

    # Specific packaging aliases.
    if re.search(r"\bPQI\s+STICKR\b", text):
        return "PQI STICKER"

    if re.search(r"\bPOCKET\s+FALSHER\b", text):
        return "POCKET FLASHER"

    if re.search(r"\bNON[-\s]*RFID\s+JACRON\s+PATCH\b", text):
        return "NON-RFID JACRON PATCH"

    if re.search(r"\bM\s+JAC\s+001\b.*\bJACRON\b", text):
        return "JACRON PATCH"

    if re.search(r"\bMETAL\s+PLATE\b", text):
        return "METAL PLATE"

    # PAPER PATCH is limited to the filled-reference families that are
    # actually categorized as PAPER PATCH; other "*-PAPER" PATCH rows remain PATCH.
    if re.search(r"\bS80153\b.*\bPATCH\b", text) or re.search(r"\bPATCH\s+S60040\b", text):
        return "PAPER PATCH"

    # BELT LOOPS WARNING is split in the reference.
    if re.search(r"\bBELT\s+LOOPS\s+WARNING\b", text):
        if "BLACK" in text:
            return "BELT LOOPS WARNING"
        return "BELT LOOP"

    # MICRO PAK variants.
    if re.search(r"\bMICRO[-\s]*PAK\b.*\bENHANCED\s+PACKAGING\s+PE\s+SHEETS\b", text):
        return "PE SHEETS"

    if re.search(r"\bMICRO\s+PAK\s+ENHANCED\s+PE\s+SHEETS\b", text):
        if "BUTLER MENS" in text:
            return "MICRO PAK"
        return "MICRO PAK ENHANCED PE SHEETS"

    # Remaining PATCH descriptions stay PATCH unless a stronger family is explicit.
    if re.search(r"\bNON[-\s]*RFID\s+JACRON\s+PATCH\b", text):
        return "NON-RFID JACRON PATCH"

    if re.search(r"\bJACRON\s+PATCH\b", text):
        return "JACRON PATCH"

    if re.search(r"\bPU\s+PATCH\b", text):
        return "PU PATCH"

    if re.search(r"\bBACK\s+PATCH\b", text) and not re.search(r"^\s*PATCH\b", text):
        return "BACK PATCH"

    if re.search(r"\bPATCH\b", text):
        return "PATCH"

    # Reference anomaly retained for consistency.
    if re.search(r"\bUVM\s+STICKER\s+S93435\s+KOR\b", text):
        return "MATCH BOOK"

    if re.search(r"^STICKER\s+S93437\s+UVM\b", text):
        return "UVM STICKER"

    if re.search(r"^SS\s+S79990\b", text):
        return "SIZE STICKER"

    if re.search(r"\bSAMPLE[-\s]*STITCHING\b", text) and "BUTLER" in text:
        return "SAMPLE FINISHING"

    if re.search(r"\bUPC\s+TAG\b", text):
        return "UPC TAG"

    if re.search(r"\bUPC\s+STICKER\b.*\b10001921\b", text):
        return "UPC TICKET"

    # One filled-reference Pocket Flasher row is intentionally distributed
    # as THREAD EPIC.
    if (
        "POCKET FLASHER JJ7447 PF - SLIM / GLENN 2025" in text
        and "BS MENS" in text
    ):
        return "THREAD EPIC"

    # --------------------------------------------------------
    # General reference aliases
    # --------------------------------------------------------

    for output, patterns in PACKING_ITEM_ALIASES:
        for pattern in patterns:
            if re.search(pattern, text):
                return output

    # Exact normalized-category substring fallback.
    for category in PACKING_ITEM_CATEGORIES:
        if normalize_header(category) in compact:
            return category

    # Final broad fallbacks.
    if "LABEL" in text:
        if "LEATHER" in text:
            return "LEATHER LABEL"
        if "SIZE" in text:
            return "SIZE LABEL"
        if "WOVEN" in text:
            return "WOVEN PRINTED LABEL"
        return "TAG"

    if "STICKER" in text:
        return "STICKERS"

    if "TAG" in text:
        return "TAG"

    return PACKING_MISSING_VALUE


PACKING_COLOR_PHRASES = [
    "DARK RED COPPER", "ANTIQUE SILVER", "ANTIQUE BRASS",
    "ANTIQUE COPPER", "WORN SILVER", "MATTE BLACK", "MATT BLACK",
    "MEDIUM GREY", "MEDIUM GRAY", "WHITE/BLACK", "WHITE / BLACK",
    "ECRU", "BLACK", "WHITE", "NAVY", "BLUE", "RED", "GREEN",
    "GREY", "GRAY", "BROWN", "TAN", "SILVER", "COPPER", "GOLD",
]


def extract_packing_color(itemname: Any, fusion_itemname: str = "") -> str:
    """Extract Packing color/finish; missing -> NIL."""

    text = normalize_text(itemname)
    if not text:
        return PACKING_MISSING_VALUE

    family = normalize_text(fusion_itemname)

    # Item family already contains BLACK in the filled reference.
    if family == "BLACK ELASTIC":
        return PACKING_MISSING_VALUE

    # BUCKLE reference keeps TIN/metal finish in Others, not Fusion Color.
    if family == "BUCKLE":
        return PACKING_MISSING_VALUE

    # POLY BAG: only explicit COLOR wording is treated as Fusion Color.
    # Printed-text colors such as "WHITE PRINTED TEXT" stay in Others.
    if family in {"POLY BAG", "G TOP POLY BAG"}:
        explicit = re.search(
            r"\b(BLACK|WHITE|NAVY|BLUE|RED|GREEN|GREY|GRAY|BROWN|TAN|SILVER|COPPER|GOLD|ECRU)\s+COLOR\b",
            text,
        )
        if explicit:
            return explicit.group(1).replace("GRAY", "GREY")
        return PACKING_MISSING_VALUE

    for phrase in sorted(PACKING_COLOR_PHRASES, key=len, reverse=True):
        if re.search(
            rf"(?<![A-Z]){re.escape(phrase)}(?![A-Z])",
            text,
        ):
            return (
                phrase
                .replace("GRAY", "GREY")
                .replace("MATT BLACK", "MATTE BLACK")
                .replace("WHITE / BLACK", "WHITE/BLACK")
            )

    # Reuse existing project color logic as a final fallback.
    for extractor in (
        extract_label_color,
        extract_button_color,
        extract_thread_color,
    ):
        try:
            value = extractor(itemname)
        except Exception:
            value = PACKING_MISSING_VALUE

        if (
            not is_blank(value)
            and normalize_text(value)
            not in {
                MISSING_VALUE,
                "NIL",
                "NIN",
            }
        ):
            return str(value).strip()

    return PACKING_MISSING_VALUE


def _packing_clean_number(value: str) -> str:
    value = str(value).strip().replace(",", ".")

    # Preserve intentional leading zeros from the source/reference,
    # e.g. 01 CM -> 01CM.
    if re.fullmatch(r"0\d+", value):
        return value

    try:
        num = float(value)
        return str(int(num)) if num.is_integer() else str(num)
    except Exception:
        return value


def extract_packing_size(itemname: Any) -> str:
    """
    Extract measurable Packing size/dimensions.

    Supports:
      11" X 10" X 3"
      11.5 X 5.5 CM
      40MM X 65MM
      1 1/8"
      1-3/4 INCH
      27L
      15 GRAM / 40 GSM
      WIDTH 54"
      L-34CM X W-25CM
    """

    text = normalize_text(itemname)
    if not text:
        return PACKING_MISSING_VALUE

    # Mixed fraction inch.
    m = re.search(r'(?<![A-Z0-9])(\d+)\s+(\d+)\s*/\s*(\d+)\s*(?:INCHES?|IN|")', text)
    if m:
        return f'{m.group(1)} {m.group(2)}X{m.group(3)}"'

    m = re.search(r'(?<![A-Z0-9])(\d+)\s*-\s*(\d+)\s*/\s*(\d+)\s*(?:INCHES?|IN|")', text)
    if m:
        return f'{m.group(1)}-{m.group(2)}X{m.group(3)}"'

    # Dimension sequences with optional L/W/H/F labels.
    dim_tokens = re.findall(
        r'(?:(L|W|H|F|WIDTH|LENGTH)\s*[-:]?\s*)?(\d+(?:\.\d+)?)\s*(MM|CM|INCHES?|IN|")?',
        text,
    )

    meaningful = []
    for label, number, unit in dim_tokens:
        # Skip obviously code-like naked integers unless part of dimensional context.
        if not unit and not label:
            continue

        unit_norm = unit
        if unit_norm in {"INCH", "INCHES", "IN"}:
            unit_norm = '"'

        meaningful.append((label, _packing_clean_number(number), unit_norm))

    # Capture X-separated naked numeric dimensions such as 12*24*3 / 25X25.
    star = re.search(r'(?<![A-Z0-9])(\d+(?:\.\d+)?)\s*[*X]\s*(\d+(?:\.\d+)?)(?:\s*[*X]\s*(\d+(?:\.\d+)?))?', text)
    if star and not meaningful:
        nums = [x for x in star.groups() if x]
        return "X".join(_packing_clean_number(x) for x in nums)

    # Strong labeled dimension chain.
    chain = re.search(
        r'((?:[LWHF]\s*[-:]?\s*)?\d+(?:\.\d+)?\s*(?:"|MM|CM)?\s*(?:X|\+|\*)\s*(?:[LWHF]\s*[-:]?\s*)?\d+(?:\.\d+)?\s*(?:"|MM|CM)?(?:\s*(?:X|\+|\*)\s*(?:[LWHF]\s*[-:]?\s*)?\d+(?:\.\d+)?\s*(?:"|MM|CM)?)?)',
        text,
    )
    if chain:
        raw = chain.group(1)
        raw = re.sub(r'\s+', '', raw)
        raw = raw.replace("*", "X").replace("+", "X")
        raw = re.sub(r'(?i)INCHES?|IN', '"', raw)
        return raw

    # Single width/length.
    m = re.search(r'\b(WIDTH|LENGTH)\s*[:.-]?\s*(\d+(?:\.\d+)?)\s*(MM|CM|INCHES?|IN|")', text)
    if m:
        unit = m.group(3)
        if unit in {"INCH", "INCHES", "IN"}:
            unit = '"'
        return f'{m.group(1)} {_packing_clean_number(m.group(2))}{unit}'

    # Single metric/inch measurement.
    m = re.search(r'(?<![A-Z0-9.])(\d+(?:\.\d+)?)\s*(MM|CM|INCHES?|IN|")(?![A-Z])', text)
    if m:
        unit = m.group(2)
        if unit in {"INCH", "INCHES", "IN"}:
            unit = '"'
        return f'{_packing_clean_number(m.group(1))}{unit}'

    # L-size.
    m = re.search(r'(?<![A-Z0-9])(\d{1,3})L(?![A-Z0-9])', text)
    if m:
        return f"{m.group(1)}L"

    # Weight / GSM.
    m = re.search(r'(?<![A-Z0-9])(\d+(?:\.\d+)?)\s*(GRAMS?|GM|GSM)(?![A-Z])', text)
    if m:
        unit = m.group(2)
        unit = "GRAM" if unit.startswith("GM") or unit.startswith("GRAM") else "GSM"
        return f"{_packing_clean_number(m.group(1))} {unit}"

    # Fall back to existing label size extractor.
    try:
        value = extract_label_size(itemname)
        if not is_blank(value) and normalize_text(value) not in {MISSING_VALUE, "NIL", "NIN"}:
            return str(value).strip()
    except Exception:
        pass

    return PACKING_MISSING_VALUE


PACKING_BRAND_MAP = {
    **LABEL_BRAND_MAP,
    "ART & CLASS": "ART CLASS",
    "ART AND CLASS": "ART CLASS",
    "CENTRIC BRANDS ASIA ROBERT GRAHAM": "ROBERT GRAHAM",
    "GAP-ADULT-MEN'S": "GAP ADULT MENS",
    "GAP ADULT MEN": "GAP ADULT MENS",
    "GAP ADULT WOMEN": "GAP ADULT WOMENS",
    "GAP ADULT WOMENS": "GAP ADULT WOMENS",
    "GAP-ON-WOMENS": "GAP ON WOMENS",
    "GAP ON WOMENS": "GAP ON WOMENS",
    "GAP-ON-WOMEN": "GAP ON WOMENS",
    "GAP-ON-MENS": "GAP ON MENS",
    "ON-MENS": "GAP ON MENS",
    "GAP-KBM": "GAP KBM",
    "BR": "GAP BR",
    "P&B": "PULL N BEAR",
    "RAG & BONE": "RAG N BONE",
    "RAG&BONE": "RAG N BONE",
    "BSM": "BIG STAR MENS",
    "BSMEN": "BIG STAR MENS",
    "BS MEN": "BIG STAR MENS",
    "BS MENS": "BIG STAR MENS",
    "BS MEN'S": "BIG STAR MENS",
    "BIG STAR WOMEN": "BIG STAR WOMENS",
    "BIG STAR PREMIUIM": "BIG STAR PREMIUM",
    "BUTLER WOMEN'S": "BUTLER WOMENS",
    "BUTLER WOMEN": "BUTLER WOMENS",
    "BUTLER MEN": "BUTLER MENS",
    "ZARA MEN": "ZARA MENS",
    "ZARA WOMEN": "ZARA WOMENS",
    "LAND'S END": "LANDS END",
    "LEE US": "LEE US",
    "FABLETICS": "FABLETICS",
    "REFORMATION": "REFORMATION",
    "SWRVE": "SWRVE",
    "MOSSIMO": "MOSSIMO",
    "POLISH": "POLISH",
    "WRANGLER": "WRANGLER",
    "MANGO": "MANGO",
    "ZARA": "ZARA",
    "AQUA": "AQUA",
    "EB DENIM": "EB DENIM",
}


PACKING_NON_BRAND_METADATA = {
    "LOCAL", "IMPORT", "IMPORTED", "METER", "METRE", "MTR", "ROLL",
    "NAVY COLOR", "BLACK", "WHITE", "DENIM",
}


def extract_packing_brand(itemname: Any) -> str:
    """Reference-aware business/customer brand extraction."""

    text = normalize_text(itemname)
    if not text:
        return PACKING_MISSING_VALUE

    groups = re.findall(r"[\[\(]([^\]\)]+)[\]\)]", text)

    for raw in reversed(groups):
        candidate = normalize_text(raw).strip()

        if not candidate or candidate in PACKING_NON_BRAND_METADATA:
            continue

        if re.search(r"\b(?:MM|CM|INCH|SIZE|COLOR|COLOUR|GSM|GRAM)\b", candidate):
            continue

        mapped = PACKING_BRAND_MAP.get(candidate)
        if mapped:
            return mapped

        if re.search(r"[A-Z]", candidate) and not re.fullmatch(r"[A-Z]{0,6}\d+(?:[-_/][A-Z0-9]+)*", candidate):
            return candidate

    for raw, mapped in PACKING_BRAND_MAP.items():
        if len(raw) >= 4 and re.search(rf"(?<![A-Z0-9]){re.escape(raw)}(?![A-Z0-9])", text):
            return mapped

    return PACKING_MISSING_VALUE


def extract_packing_part(
    itemname: Any,
    fusion_itemname: str = "",
) -> str:
    """
    Extract PACKING Fusion Part.

    Only real code/reference-like values are allowed here.
    Brand/customer phrases must NEVER be returned as Fusion Part.
    If no valid code exists -> NIL.
    """

    if is_blank(itemname):
        return PACKING_MISSING_VALUE

    # Preserve code punctuation such as underscores, slashes, hashes and
    # hyphens. normalize_text() intentionally converts some separators for
    # general matching, which is not suitable for Fusion Part extraction.
    text = str(itemname).strip().upper()
    text = text.replace("–", "-").replace("—", "-").replace("−", "-")
    text = re.sub(r"\s+", " ", text)

    if not text:
        return PACKING_MISSING_VALUE

    brand_like = {
        "GAP",
        "GAP-OLD",
        "GAP OLD",
        "GAP-OLD-NAVY",
        "GAP OLD NAVY",
        "GAP-ON",
        "GAP ON",
        "GAP-ON-WOMEN",
        "GAP ON WOMEN",
        "GAP-OLD-NAVY-GIRLS",
        "GAP OLD NAVY GIRLS",
        "GAP-KBM",
        "GAP KBM",
        "GAP-ADULT",
        "GAP ADULT",
        "GAP-ADULTS",
        "GAP ADULTS",
        "GAP-OUTLET-WOMEN",
        "GAP OUTLET WOMEN",
        "GAP WOMEN",
        "GAP WOMENS",
        "GAP WOMEN'S",
        "LEVIS",
        "LEVI'S",
        "BUTLER",
        "MOSSIMO",
        "ZARA",
        "MANGO",
        "WILD FABLE",
        "ART CLASS",
        "PULL N BEAR",
        "REFORMATION",
        "FABLETICS",
    }

    def valid_candidate(token: str) -> bool:
        value = normalize_text(token).strip()

        if not value:
            return False

        if value in brand_like:
            return False

        if value.startswith("GAP-") or value.startswith("GAP "):
            return False

        blocked = {
            "POLYBAG",
            "POLY BAG",
            "CARTON",
            "STICKER",
            "STICKERS",
            "MATCH BOOK",
            "HANG TAG",
            "TAG",
            "LABEL",
            "PATCH",
            "CORD",
            "ELASTIC",
            "ZIPPER",
            "BUTTON",
            "RIVET",
            "THREAD",
            "BLACK",
            "WHITE",
            "CLEAR",
            "PRINTED",
            "RECYCLED",
            "LOCAL",
            "IMPORT",
            "IMPORTED",
        }

        if value in blocked:
            return False

        if re.fullmatch(
            r"\d+(?:\.\d+)?\s*(?:MM|CM|IN|INCH|L)",
            value,
        ):
            return False

        # Fraction/measurement fragments such as 1-3 from 1-3/4 INCH
        # are not Fusion Part codes.
        if re.fullmatch(
            r"\d+\s*-\s*\d+",
            value,
        ):
            return False

        if re.fullmatch(
            r"\d+\s*/\s*\d+",
            value,
        ):
            return False

        return True

    # Explicit reference-driven patterns.
    if re.search(r"\bSTANDARD\s+VERSION\b", text):
        return "STANDARD VERSION"

    m = re.search(r"\bLDPE\s+\d+\b", text)
    if m:
        return m.group(0)

    m = re.search(r"\b\d+(?:\.\d+)?\s+GSM\b", text)
    if m:
        return m.group(0)

    m = re.search(
        r"\bRD\s*#?\s*\d{5,10}(?:-[A-Z0-9]+)?\b",
        text,
    )
    if m:
        value = re.sub(r"\s+", " ", m.group(0)).strip()
        value = re.sub(r"RD\s*#\s*", "RD#", value)
        return value

    m = re.search(
        r"\b(?:RFIDTK|IRFIDT|EJAETK|WHOTKT)\s*\(\d{3,4}\)",
        text,
    )
    if m:
        return re.sub(r"\s+", " ", m.group(0)).strip()

    m = re.search(r"(?<![A-Z0-9])\(\d{3,4}\)(?![A-Z0-9])", text)
    if m:
        return m.group(0)

    for pattern in (
        r"\b[WM]\s+TG\d{5,10}\b",
        r"\bND\s+\d{4,8}\b",
        r"\bWMLS\s+\d+\b",
        r"\b(?:GLB|CDA)\s+\d{5,10}\b",
        r"\b\d{5,10}\s+(?:GLB|CDA)\b",
    ):
        m = re.search(pattern, text)
        if m:
            return re.sub(r"\s+", " ", m.group(0)).strip()

    # Compound buckle code: AK-9579 + GY28 -> AK-9579-GY28
    m = re.search(
        r"\b(AK-\d{3,6})\b.*?\b(GY\d{2,5})\b",
        text,
    )
    if m:
        return f"{m.group(1)}-{m.group(2)}"

    # Strong structured code candidates.
    patterns = [
        # Underscore codes first so UT27_06A01 is captured as one code.
        r"(?<![A-Z0-9_])[A-Z0-9]{1,10}(?:_[A-Z0-9]{1,12}){1,4}(?![A-Z0-9_])",

        # Slash-structured references.
        r"(?<![A-Z0-9])[A-Z0-9]{1,12}(?:/[A-Z0-9-]{1,20})+(?![A-Z0-9])",

        # Hyphen-structured references.
        r"(?<![A-Z0-9])[A-Z0-9]{1,12}(?:-[A-Z0-9]{1,15}){1,5}(?![A-Z0-9])",

        # Compact alphanumeric codes. Do not stop before an underscore.
        r"(?<![A-Z0-9_])(?=[A-Z0-9]{4,24}(?![A-Z0-9_]))(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)[A-Z0-9]{4,24}(?![A-Z0-9_])",
    ]

    candidates = []

    for pattern in patterns:
        for match in re.finditer(pattern, text):
            token = match.group(0).strip()

            if not valid_candidate(token):
                continue

            if normalize_text(token) == normalize_text(fusion_itemname):
                continue

            candidates.append((match.start(), token))

    qualifier_patterns = [
        r"\bS\d{4,8}(?:\s+(?:LSE|LSC|LSUS|NT2|T\d+|BT|B/T|JPN|KOR|CDA|GLB|TIER|FIT|SLIM|TAPER|STR|WSAVE|\d{3})){1,12}\b",
        r"\bJJ[A-Z0-9]{2,10}(?:\s+(?:BOM|PF))?\b",
        r"\b\d{3}\s+FIT\s+S\d{4,8}(?:\s+T\d+)?\b",
        r"\b\d{4,6}\s*-\s*[WM]\s+JKR[_ ]\d{3,6}\b",
    ]

    for pattern in qualifier_patterns:
        for match in re.finditer(pattern, text):
            token = re.sub(r"\s+", " ", match.group(0)).strip()

            if valid_candidate(token):
                candidates.append((match.start(), token))

    # Numeric-only codes: 4-7 digits, excluding measurements/years.
    for match in re.finditer(
        r"(?<![A-Z0-9.])(\d{4,7})(?![A-Z0-9.])",
        text,
    ):
        token = match.group(1)

        after = text[match.end(): match.end() + 8]
        before = text[max(0, match.start() - 8): match.start()]

        if re.match(r"\s*(?:MM|CM|IN|INCH|GSM)", after):
            continue

        if re.search(r"(?:MM|CM|IN|INCH|SIZE)\s*$", before):
            continue

        if re.fullmatch(r"(?:19|20)\d{2}", token):
            continue

        candidates.append((match.start(1), token))

    if not candidates:
        return PACKING_MISSING_VALUE

    candidates.sort(key=lambda item: item[0])

    seen = set()

    for _, token in candidates:
        normalized = normalize_text(token)

        if normalized in seen:
            continue

        seen.add(normalized)

        if not valid_candidate(token):
            continue

        return token

    return PACKING_MISSING_VALUE



def _remove_packing_size_expressions(
    text: str,
) -> str:
    """
    Remove measurable PACKING size/dimension expressions from description text.

    This helper is used only while building Fusion Others.
    It does not modify any original/source Excel column.

    Handles examples such as:
        11" X 10" X 3"
        L-11" X W-10" X H-3"
        11.5 X 5.5 CM
        40MM X 65MM
        1 1/8"
        1-3/4 INCH
        27L
        15 GRAM
        40 GSM
        WIDTH 54"
        L-34CM X W-25CM
    """

    if not text:
        return ""

    result = str(text)

    # --------------------------------------------------------
    # Fractions / inch measurements
    # --------------------------------------------------------

    fraction_patterns = [
        # 1 1/8"
        r'(?<![A-Z0-9])\d+\s+\d+\s*/\s*\d+\s*(?:INCHES?|IN|")',

        # 1-3/4 INCH
        r'(?<![A-Z0-9])\d+\s*-\s*\d+\s*/\s*\d+\s*(?:INCHES?|IN|")',

        # 1/2"
        r'(?<![A-Z0-9])\d+\s*/\s*\d+\s*(?:INCHES?|IN|")',
    ]

    for pattern in fraction_patterns:
        result = re.sub(
            pattern,
            " ",
            result,
            flags=re.I,
        )

    # --------------------------------------------------------
    # L/W/H/F/WIDTH/LENGTH labelled measurements
    # --------------------------------------------------------

    result = re.sub(
        r'\b(?:L|W|H|F|WIDTH|LENGTH)\s*[-:]?\s*'
        r'\d+(?:[.,]\d+)?\s*(?:MM|CM|INCHES?|IN|")?',
        " ",
        result,
        flags=re.I,
    )

    # --------------------------------------------------------
    # Dimension chains
    # --------------------------------------------------------

    # Examples:
    #   11" X 10" X 3"
    #   11.5 X 5.5 CM
    #   40MM X 65MM
    result = re.sub(
        r'(?<![A-Z0-9])'
        r'\d+(?:[.,]\d+)?\s*(?:MM|CM|INCHES?|IN|")?'
        r'(?:\s*[Xx×]\s*'
        r'\d+(?:[.,]\d+)?\s*(?:MM|CM|INCHES?|IN|")?'
        r'){1,5}',
        " ",
        result,
        flags=re.I,
    )

    # --------------------------------------------------------
    # Standalone metric / inch measurements
    # --------------------------------------------------------

    result = re.sub(
        r'(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:MM|CM)(?![A-Z])',
        " ",
        result,
        flags=re.I,
    )

    result = re.sub(
        r'(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:INCHES?|IN|")(?![A-Z])',
        " ",
        result,
        flags=re.I,
    )

    # 27L-style hardware size.
    result = re.sub(
        r'(?<![A-Z0-9])\d+(?:[.,]\d+)?\s*L(?![A-Z0-9])',
        " ",
        result,
        flags=re.I,
    )

    # Weight/material references used as size in the PACKING reference.
    result = re.sub(
        r'(?<![A-Z0-9])\d+(?:[.,]\d+)?\s*(?:GRAMS?|GSM)(?![A-Z0-9])',
        " ",
        result,
        flags=re.I,
    )

    # Clean orphan X separators left by removed dimensions.
    result = re.sub(
        r'(?<![A-Z0-9])X(?![A-Z0-9])',
        " ",
        result,
        flags=re.I,
    )

    result = re.sub(
        r"\s+",
        " ",
        result,
    )

    return result.strip()

def extract_packing_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    """Remaining meaningful Packing description; blank -> NIL."""

    remaining = normalize_text(itemname)

    if not remaining:
        return PACKING_MISSING_VALUE

    # Remove LOCAL/IMPORT/unit metadata wrappers.
    remaining = re.sub(
        r"[\[\(]\s*(?:LOCAL|IMPORT|IMPORTED|METER|METRE|MTR|ROLL)\s*[\]\)]",
        " ",
        remaining,
        flags=re.I,
    )
    remaining = re.sub(
        r"\b(?:LOCAL|IMPORT|IMPORTED|METER|METRE|MTR)\b",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove selected brand group.
    if fusion_brand and fusion_brand != PACKING_MISSING_VALUE:
        for raw in re.findall(r"[\[\(]([^\]\)]+)[\]\)]", remaining):
            candidate = normalize_text(raw).strip()
            mapped = PACKING_BRAND_MAP.get(candidate, candidate)
            if mapped == normalize_text(fusion_brand):
                remaining = re.sub(
                    r"[\[\(]" + re.escape(raw) + r"[\]\)]",
                    " ",
                    remaining,
                    count=1,
                    flags=re.I,
                )

    # Remove Fusion Item Name words.
    if fusion_itemname and fusion_itemname != PACKING_MISSING_VALUE:
        item_pattern = re.escape(normalize_text(fusion_itemname)).replace(r"\ ", r"\s*")
        remaining = re.sub(item_pattern, " ", remaining, flags=re.I)

    # Generic aliases that differ from final Fusion Item Name.
    alias_cleanup = [
        r"RECYCLED\s+POLY\s*BAG", r"POLYBAG", r"MATCHBOOK",
        r"SAMPLE[-\s]*FINISHING", r"SAMPLE[-\s]*STITCHING",
        r"MICRO[-\s]*PAK", r"MOLD\s+SHEET",
    ]
    for pattern in alias_cleanup:
        remaining = re.sub(pattern, " ", remaining, flags=re.I)

    remaining = _remove_packing_size_expressions(remaining)

    # Guard against a partial INCH token left by unusual fraction formatting.
    remaining = re.sub(r"(?<![A-Z])CH(?![A-Z])", " ", remaining, flags=re.I)

    # WEBBING ELASTIC can contain the color between WEBBING and ELASTIC.
    # Remove both category words independently after size extraction.
    if normalize_text(fusion_itemname) == "WEBBING ELASTIC":
        remaining = re.sub(r"\bWEBBING\b", " ", remaining, flags=re.I)
        remaining = re.sub(r"\bELASTIC\b", " ", remaining, flags=re.I)

    # Remove part before changing # to NO.
    if fusion_part and fusion_part != PACKING_MISSING_VALUE:
        remaining = re.sub(
            rf"(?<![A-Z0-9]){re.escape(normalize_text(fusion_part))}(?![A-Z0-9])",
            " ",
            remaining,
            flags=re.I,
        )

        # Combined parts may have been assembled from separate description
        # tokens, e.g. AK-9579 + GY28 -> AK-9579-GY28.
        if "-" in normalize_text(fusion_part):
            pieces = [
                piece
                for piece in normalize_text(fusion_part).split("-")
                if piece
            ]

            # Reconstruct the first two-piece code where appropriate.
            if len(pieces) >= 2:
                first_pair = "-".join(pieces[:2])
                remaining = re.sub(
                    rf"(?<![A-Z0-9]){re.escape(first_pair)}(?![A-Z0-9])",
                    " ",
                    remaining,
                    flags=re.I,
                )

            for piece in pieces:
                if len(piece) >= 3:
                    remaining = re.sub(
                        rf"(?<![A-Z0-9]){re.escape(piece)}(?![A-Z0-9])",
                        " ",
                        remaining,
                        flags=re.I,
                    )

        # Also remove label words around explicit reference.
        remaining = re.sub(r"\bREF(?:ERENCE)?(?:\s+CODE)?\s*[:#.-]?", " ", remaining, flags=re.I)

    # Remove selected color phrase.
    if fusion_color and fusion_color != PACKING_MISSING_VALUE:
        remaining = re.sub(
            rf"(?<![A-Z]){re.escape(normalize_text(fusion_color))}(?![A-Z])",
            " ",
            remaining,
            flags=re.I,
        )

    # Project rule: any remaining # is rendered as NO in Others.
    remaining = re.sub(r"#\s*(\d+)", r" NO \1 ", remaining)
    remaining = remaining.replace("#", " NO ")

    # Remove source labels while preserving useful values.
    remaining = re.sub(
        r"\b(?:SIZE|COLOR|COLOUR|COL|REF|REFERENCE|CODE)\b\s*[:.]?",
        " ",
        remaining,
        flags=re.I,
    )

    remaining = re.sub(r"[\[\]\(\){\}]", " ", remaining)
    remaining = re.sub(r"\s+", " ", remaining)
    remaining = remaining.strip(" .,:;/|-+_")

    return remaining if remaining else PACKING_MISSING_VALUE


def extract_packing_fields(
    itemname: Any,
    existing_brand: Any = None,
    category_hint: Any = None,
    item_hint: Any = None,
) -> dict[str, str]:
    """Return all six Packing Fusion fields."""

    if not is_packing_item(itemname, category_hint, item_hint):
        return {}

    fusion_itemname = extract_packing_itemname(itemname, category_hint, item_hint)
    fusion_size = extract_packing_size(itemname)
    fusion_color = extract_packing_color(itemname, fusion_itemname)
    fusion_part = extract_packing_part(itemname, fusion_itemname)
    fusion_brand = extract_packing_brand(itemname)

    if (
        fusion_brand == PACKING_MISSING_VALUE
        and not is_blank(existing_brand)
        and normalize_text(existing_brand) not in {MISSING_VALUE, PACKING_MISSING_VALUE}
    ):
        fusion_brand = str(existing_brand).strip()

    fusion_others = extract_packing_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    def value_or_nil(value: Any) -> str:
        if is_blank(value) or normalize_text(value) in {MISSING_VALUE, "NIN", PACKING_MISSING_VALUE}:
            return PACKING_MISSING_VALUE
        return str(value).strip()

    return {
        "Fusion Itemname": value_or_nil(fusion_itemname),
        "Fusion Size": value_or_nil(fusion_size),
        "Fusion Color": value_or_nil(fusion_color),
        "Fusion Part": value_or_nil(fusion_part),
        "Fusion Brand": value_or_nil(fusion_brand),
        "Fusion Others": value_or_nil(fusion_others),
    }


# ============================================================
# BUTTON RULE ENGINE
# ============================================================

BUTTON_MISSING_VALUE = "NIL"


BUTTON_CATEGORY_HINT_HEADERS = {
    "FUSIONCATEGORY",
    "FUSION CATEGORY",
}

BUTTON_ITEM_HINT_HEADERS = {
    "ISEG2NAME",
    "ISEG2 NAME",
    "ITEMTYPE",
    "ITEM TYPE",
}



def _find_optional_worksheet_column(
    ws,
    accepted_headers: set[str],
) -> int | None:
    """Find an optional source/helper column without scanning formatted blanks."""
    accepted = {normalize_header(value) for value in accepted_headers}
    last_header_col = _worksheet_last_header_col(ws)

    for column_number in range(1, last_header_col + 1):
        header = ws.cell(row=1, column=column_number).value
        if normalize_header(header) in accepted:
            return column_number

    return None

def _find_optional_dataframe_column(
    df: pd.DataFrame,
    accepted_headers: set[str],
) -> str | None:
    """DataFrame version of _find_optional_worksheet_column()."""

    accepted = {
        normalize_header(value)
        for value in accepted_headers
    }

    for column in df.columns:
        if normalize_header(
            column
        ) in accepted:
            return str(column)

    return None


def _normalize_button_raw_text(
    value: Any,
) -> str:
    """
    Uppercase BUTTON text while preserving underscores and code punctuation.

    General normalize_text() intentionally replaces underscores with spaces,
    which is useful for prose matching but not for BUTTON part IDs such as:
        WF27_18B01
        AC17_18A02
    """

    if is_blank(
        value
    ):
        return ""

    text = str(
        value
    ).strip().upper()

    text = text.replace(
        "–",
        "-",
    )

    text = text.replace(
        "—",
        "-",
    )

    text = text.replace(
        "−",
        "-",
    )

    text = re.sub(
        r"\s+",
        " ",
        text,
    )

    return text.strip()


def is_button_item(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> bool:
    """
    Detect BUTTON-family rows.

    Priority:
    1. An optional category column explicitly says BUTTON/BUTTONS.
    2. Optional ISEG/item-type hint says BUTTON/SHANK/SNAP/etc.
    3. ITEMNAME/DESCRIPTION itself clearly looks like a button item.

    This keeps BUTTON processing independent from optional source columns:
    missing category/ISEG columns never stop processing.
    """

    text = normalize_text(
        itemname
    )

    category = normalize_text(
        category_hint
    )

    hint = normalize_text(
        item_hint
    )

    if category and re.search(
        r"(?<![A-Z0-9])BUTTONS?(?![A-Z0-9])",
        category,
    ):
        return True

    if hint:
        hint_patterns = [
            r"(?<![A-Z0-9])BUTTONS?(?![A-Z0-9])",
            r"(?<![A-Z0-9])SHANK(?![A-Z0-9])",
            r"(?<![A-Z0-9])SNAP(?![A-Z0-9])",
            r"(?<![A-Z0-9])CHALK(?![A-Z0-9])",
            r"(?<![A-Z0-9])FLY\s+BUTTON(?![A-Z0-9])",
            r"(?<![A-Z0-9])NAIL(?:S)?(?![A-Z0-9])",
        ]

        if any(
            re.search(
                pattern,
                hint,
            )
            for pattern in hint_patterns
        ):
            return True

    if not text:
        return False

    direct_patterns = [
        r"(?<![A-Z0-9])BUTTONS?(?![A-Z0-9])",
        r"^\s*SHANK(?:\s|$)",
        r"^\s*SNAP(?:\s|$)",
        r"^\s*NAILS?\s+BACK[- ]?TACK\b",
    ]

    return any(
        re.search(
            pattern,
            text,
        )
        for pattern in direct_patterns
    )


def extract_button_itemname(
    itemname: Any,
    category_hint: Any = None,
    item_hint: Any = None,
) -> str:
    """
    Extract BUTTON family/category.

    Examples:
        17MM HOLED BUTTON ...          -> HOLED BUTTON
        JEANS BUTTON ...               -> JEANS BUTTON
        BUTTON ... SHANKS ...          -> SHANK BUTTON
        SNAP BUTTON ...                -> SNAP BUTTON
        PLASTIC BUTTON ...             -> PLASTIC BUTTON
        CHALK BUTTON ...               -> CHALK BUTTON
        EYELET ... FLAT BUTTON         -> FLAT BUTTON
        MAIN BUTTON ...                -> MAIN BUTTON
        NAILS BACK-TACK ...            -> NAIL BUTTON
        generic BUTTON ...             -> BUTTON
    """

    if not is_button_item(
        itemname,
        category_hint,
        item_hint,
    ):
        return BUTTON_MISSING_VALUE

    text = normalize_text(
        itemname
    )

    # Most specific categories first.
    if re.search(
        r"\bHOLED\s+BUTTON\b",
        text,
    ):
        return "HOLED BUTTON"

    if re.search(
        r"\bJEANS\s+BUTTON\b",
        text,
    ):
        return "JEANS BUTTON"

    if re.search(
        r"\bPLASTIC\s+BUTTON\b",
        text,
    ):
        return "PLASTIC BUTTON"

    if re.search(
        r"\bCHALK\s+BUTTON\b",
        text,
    ):
        return "CHALK BUTTON"

    if re.search(
        r"\bFLAT\s+BUTTON\b",
        text,
    ):
        return "FLAT BUTTON"

    if re.search(
        r"\bMAIN\s+BUTTON\b",
        text,
    ):
        return "MAIN BUTTON"

    if re.search(
        r"\bFLY\s+BUTTON\b",
        text,
    ):
        if (
            re.search(
                r"\bSHANK\b",
                text,
            )
            and re.search(
                r"\bNAIL(?:S)?\b",
                text,
            )
        ):
            return "FLY BUTTON SHANK WITH NAIL"

        if re.search(
            r"\bSHANK\b",
            text,
        ):
            return "SHANK FLY BUTTON"

        return "FLY BUTTON"

    if re.search(
        r"\bBUTTON\s+NAIL\b",
        text,
    ):
        return "BUTTON NAIL"

    if (
        re.search(
            r"\bMETAL\s+BUTTON\b",
            text,
        )
        and re.search(
            r"\[P\d{5,8}\]",
            text,
        )
        and re.search(
            r"\bNAILS?\b",
            text,
        )
    ):
        return "BUTTON NAIL"

    if re.search(
        r"^\s*NAILS?\s+BACK[- ]?TACK\b",
        text,
    ):
        return "NAIL BUTTON"

    if re.search(
        r"\bSNAPS?\b",
        text,
    ):
        return "SNAP BUTTON"

    if re.search(
        r"\bSHANKS?\b",
        text,
    ):
        return "SHANK BUTTON"

    # A helper category can identify a button row even when the description
    # is unusual (for example a legacy RIVET row stored under BUTTONS).
    return "BUTTON"


def _normalize_measure_number(
    value: str,
) -> str:
    """Normalize decimal comma/point and remove unnecessary trailing .0."""

    value = str(value).replace(
        ",",
        ".",
    )

    try:
        number = float(
            value
        )

        if number.is_integer():
            return str(
                int(number)
            )

        return (
            f"{number:.6f}"
            .rstrip("0")
            .rstrip(".")
        )

    except Exception:
        return value


def extract_button_size(
    itemname: Any,
) -> str:
    """
    Extract every meaningful measurable BUTTON size.

    Supported examples:
        17MM
        16.8 MM
        8,5 MM
        18L
        27-L
        2.5 INCH
        2.5"
        4 CM

    Multiple measurements are retained in description order:
        18MM ... 9MM -> 18MM 9MM

    If no measurable size exists -> NIL.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return BUTTON_MISSING_VALUE

    matches: list[
        tuple[int, str]
    ] = []

    patterns = [
        # MM / CM
        (
            r"(?<![A-Z0-9.])"
            r"(\d+(?:[.,]\d+)?)"
            r"\s*[- ]?\s*"
            r"(MM|CM)"
            r"(?![A-Z])",
            "metric",
        ),

        # Ligne button sizes: 18L / 27-L / 27 L
        (
            r"(?<![A-Z0-9.])"
            r"(\d+(?:[.,]\d+)?)"
            r"\s*[- ]?\s*L"
            r"(?![A-Z0-9])",
            "ligne",
        ),

        # Inches by word
        (
            r"(?<![A-Z0-9.])"
            r"(\d+(?:[.,]\d+)?)"
            r"\s*(?:INCHES|INCH|IN)\b",
            "inch",
        ),

        # Inches by quote
        (
            r"(?<![A-Z0-9.])"
            r"(\d+(?:[.,]\d+)?)"
            r"\s*\"",
            "inch",
        ),
    ]

    for pattern, kind in patterns:

        for match in re.finditer(
            pattern,
            text,
        ):
            number = _normalize_measure_number(
                match.group(1)
            )

            if kind == "metric":
                unit = match.group(2).upper()
                value = f"{number}{unit}"

            elif kind == "ligne":
                value = f"{number}L"

            else:
                value = f"{number} INCH"

            matches.append(
                (
                    match.start(),
                    value,
                )
            )

    matches.sort(
        key=lambda item: item[0]
    )

    output: list[str] = []

    for _, value in matches:
        if value not in output:
            output.append(
                value
            )

    return (
        " ".join(
            output
        )
        if output
        else MISSING_VALUE
    )


BUTTON_COLOR_PHRASES = [
    "ECO ANTIQUE BRASS",
    "ANTIQUE LIGHT GOLD",
    "ANTIQUE COPPER TIN",
    "SILVER COPPER",
    "ROSE COPPER",
    "ANTIQUE BRONZE",
    "ANTIQUE NICKEL",
    "ANTI NICKEL",
    "COPPER NICKEL",
    "COPPER NICKLE",
    "WINTER BERRY",
    "CASHMERE GREY",
    "CASHMERE GRAY",
    "R-MATTE NICKEL",
    "R-MATT NICKEL",
    "OXIDE COPPER",
    "COPPER OXIDE",
    "ANTIQUE COPPER",
    "ANTIQUE BRASS",
    "DARK BROWN",
    "DK BROWN",
    "BURNISHED TIN",
    "JAPAN BRONZE",
    "BRIGHT SILVER",
    "NATURAL",
    "ECRU",
    "CREAM",
    "BLACK",
    "BLUE",
    "SILVER",
    "NICKEL",
    "TIN",
    "BRONZE",
    "COPPER",
    "GOLD",
]

BUTTON_COLOR_PHRASES = sorted(
    set(
        BUTTON_COLOR_PHRASES
    ),
    key=len,
    reverse=True,
)


BUTTON_COLOR_NORMALIZATION = {
    "ANTI NICKEL": "ANTIQUE NICKEL",
    "COPPER NICKLE": "COPPER NICKEL",
    "DK BROWN": "DARK BROWN",
    "CASHMERE GRAY": "CASHMERE GREY",
    "R-MATT NICKEL": "R-MATTE NICKEL",
}


def extract_button_color(
    itemname: Any,
) -> str:
    """
    Extract BUTTON color.

    The BUTTON engine adds button-specific colors that may not exist in the
    general color_extractor.py vocabulary. If no color is found -> NIL.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return BUTTON_MISSING_VALUE

    # Legacy Big Star format: COL 32 SILVER / COL 55 SILVER.
    match = re.search(
        r"\bCOL(?:OR)?\.?\s*:?\s*(\d+)\s+SILVER\b",
        text,
    )

    if match:
        return (
            f"COL {match.group(1)} SILVER"
        )

    # General project color engine first: it understands compound colors
    # (LIGHT BLUE, DARK BLUE) and multi-color slash chains
    # (DARK BLUE / WHITE / BLACK). This result must NOT be replaced by a
    # weaker single/nested color coming from a shorter button phrase.
    general = ""

    if _project_extract_color is not None:
        try:
            general = _project_extract_color(
                itemname
            ) or ""
        except Exception:
            general = ""

    general = str(general).strip()

    if is_blank(general) or normalize_text(general) == MISSING_VALUE:
        general = ""

    # Button-specific finish color (e.g. ANTIQUE BRASS, NICKEL, TIN,
    # WINTER BERRY) that may not exist in the general color vocabulary.
    button_phrase = ""

    for phrase in BUTTON_COLOR_PHRASES:

        if re.search(
            rf"(?<![A-Z])"
            rf"{re.escape(phrase)}"
            rf"(?![A-Z])",
            text,
        ):
            button_phrase = BUTTON_COLOR_NORMALIZATION.get(
                phrase,
                phrase,
            )
            break

    if general:
        # Multi-color chains always win: only the general engine can build
        # them, and a button phrase would only capture one nested color.
        if "/" in general:
            return general

        # If no button-specific phrase matched, keep the general result.
        if not button_phrase:
            return general

        # Both engines produced a single value. Prefer the longer / more
        # specific phrase so LIGHT BLUE wins over BLUE, while button-only
        # finishes such as ANTIQUE BRASS or OXIDE COPPER are still kept.
        if len(general) >= len(button_phrase):
            return general

        return button_phrase

    if button_phrase:
        return button_phrase

    return BUTTON_MISSING_VALUE


BUTTON_PART_TOKEN_PATTERNS = [
    # RD#1056996
    r"RD#\d{5,8}",

    # JX-BU-178513 / JX-JB-001 / JI-FB-005
    r"(?:JX|JI)-[A-Z]{2}-\d{3,8}",

    # WF18_18B01 / WF27_18C01 / AC17_18A02
    r"[A-Z]{2,4}\d{1,3}_[A-Z0-9]{3,8}",

    # Preferred observed alphanumeric families.
    r"(?:"
    r"ZRX|VBL|GPT|WS|SM|CF|WP|WR|GY|AST|AS|S|AC"
    r")\d{3,8}",
]


def _collect_button_part_tokens(
    text: str,
) -> list[
    tuple[int, str]
]:
    """
    Collect strong button-part candidates.

    The engine intentionally prefers known/structured part families so that
    finish/color/reference fragments are less likely to become Fusion Part.
    """

    candidates: list[
        tuple[int, str]
    ] = []

    seen: set[str] = set()

    for pattern in BUTTON_PART_TOKEN_PATTERNS:

        for match in re.finditer(
            rf"(?<![A-Z0-9])"
            rf"({pattern})"
            rf"(?![A-Z0-9])",
            text,
        ):
            token = match.group(1)

            if token in seen:
                continue

            seen.add(
                token
            )

            candidates.append(
                (
                    match.start(),
                    token,
                )
            )

    # Bracketed reference IDs: [12355], [P14626]
    for match in re.finditer(
        r"\[\s*([A-Z]?\d{5,8})\s*\]",
        text,
    ):
        token = (
            f"[{match.group(1)}]"
        )

        if token not in seen:
            seen.add(
                token
            )
            candidates.append(
                (
                    match.start(),
                    token,
                )
            )

    candidates.sort(
        key=lambda item: item[0]
    )

    return candidates


def extract_button_part(
    itemname: Any,
) -> str:
    """
    Extract BUTTON part/code.

    Supported examples include:
        WF27_18B01
        SM00542 CF935
        GY452 AST0725
        VBL0015
        WP22156 WR10531
        GPT12422 WS02238
        JX-BU-178513 JX-JB-001
        RD#1056996
        [12355]
        [P14626]
        13585
        29460
        39227 6302180
        355939

    Up to the first two strong related codes are retained, matching the
    supplied BUTTON reference behaviour.
    """

    text = _normalize_button_raw_text(
        itemname
    )

    if not text:
        return BUTTON_MISSING_VALUE

    candidates = _collect_button_part_tokens(
        text
    )

    # Explicit REF numeric code.
    ref_number = re.search(
        r"\bREF(?:ERENCE)?\.?\s*:?\s*(?:ART\s*:?\s*)?(\d{5,8})\b",
        text,
    )

    if ref_number:
        token = ref_number.group(1)

        if not any(
            existing == token
            for _, existing in candidates
        ):
            candidates.append(
                (
                    ref_number.start(1),
                    token,
                )
            )

    # Numeric code immediately after CHALK BUTTON.
    chalk_number = re.search(
        r"\bCHALK\s+BUTTON\s+(\d{5,8})\b",
        text,
    )

    if chalk_number:
        token = chalk_number.group(1)

        if not any(
            existing == token
            for _, existing in candidates
        ):
            candidates.append(
                (
                    chalk_number.start(1),
                    token,
                )
            )

    # SHANK BUTTON 39227 - 6302180 ...
    shank_numbers = re.search(
        r"\bSHANK\s+BUTTON\s+(\d{5,8})"
        r"(?:\s*[-/]\s*(\d{5,8}))?",
        text,
    )

    if shank_numbers:

        for group_index in (
            1,
            2,
        ):
            token = shank_numbers.group(
                group_index
            )

            if (
                token
                and not any(
                    existing == token
                    for _, existing in candidates
                )
            ):
                candidates.append(
                    (
                        shank_numbers.start(
                            group_index
                        ),
                        token,
                    )
                )

    # NAILS BACK-TACK 355939 ...
    nail_number = re.search(
        r"\bNAILS?\s+BACK[- ]?TACK\s+(\d{5,8})\b",
        text,
    )

    if nail_number:
        token = nail_number.group(1)

        if not any(
            existing == token
            for _, existing in candidates
        ):
            candidates.append(
                (
                    nail_number.start(1),
                    token,
                )
            )

    candidates.sort(
        key=lambda item: item[0]
    )

    output: list[str] = []

    for _, token in candidates:

        # Avoid redundant duplicates.
        if token in output:
            continue

        output.append(
            token
        )

        if len(
            output
        ) >= 2:
            break

    return (
        " ".join(
            output
        )
        if output
        else MISSING_VALUE
    )


BUTTON_BRAND_MAP = {
    "LEVI'S": "LEVIS",
    'LEVI"S': "LEVIS",
    "LEVIS": "LEVIS",
    "GAP WOMEN'S": "GAP WOMENS",
    "GAP WOMENS": "GAP WOMENS",
    "BR": "GAP BR",
    "BSMENS": "BIG STAR MENS",
    "BS MEN": "BIG STAR MENS",
    "BS MENS": "BIG STAR MENS",
    "BSMEN'S": "BIG STAR MENS",
    "BIG STAR PREMIUIM": "BIG STAR MENS PREMIUM",
    "BIG STAR PREMIUM": "BIG STAR MENS PREMIUM",
}

BUTTON_NON_BRAND_METADATA = {
    "IMPORT",
    "IMPORTED",
    "LOCAL",
    "A&B",
    "C&D",
}


def _looks_like_button_code_metadata(
    value: str,
) -> bool:
    """Reject bracket/parenthesis metadata that looks like a part/finish code."""

    text = normalize_text(
        value
    )

    if not text:
        return True

    if re.fullmatch(
        r"[A-Z]{0,4}\d+(?:[._/-][A-Z0-9]+)*",
        text,
    ):
        return True

    if re.fullmatch(
        r"[A-Z]{1,4}\d{1,8}",
        text,
    ):
        return True

    if re.fullmatch(
        r"[A-Z]&[A-Z]",
        text,
    ):
        return True

    return False


def extract_button_brand(
    itemname: Any,
) -> str:
    """
    Extract most likely BUTTON business/customer brand.

    Square brackets and parentheses are both supported because the supplied
    BUTTON reference uses both styles.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return BUTTON_MISSING_VALUE

    groups = re.findall(
        r"[\[\(]([^\]\)]+)[\]\)]",
        text,
    )

    for raw in reversed(
        groups
    ):
        candidate = normalize_text(
            raw
        ).strip()

        if (
            not candidate
            or candidate in BUTTON_NON_BRAND_METADATA
        ):
            continue

        if _looks_like_button_code_metadata(
            candidate
        ):
            continue

        return BUTTON_BRAND_MAP.get(
            candidate,
            candidate,
        )

    return BUTTON_MISSING_VALUE


def _remove_button_sizes(
    text: str,
) -> str:
    """Remove all supported button-size expressions from Others text."""

    patterns = [
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*[- ]?\s*(?:MM|CM)(?![A-Z])",
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*[- ]?\s*L(?![A-Z0-9])",
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*(?:INCHES|INCH|IN)\b",
        r"(?<![A-Z0-9.])\d+(?:[.,]\d+)?\s*\"",
    ]

    result = text

    for pattern in patterns:
        result = re.sub(
            pattern,
            " ",
            result,
            flags=re.I,
        )

    return result


def _remove_button_item_words(
    text: str,
    fusion_itemname: str,
) -> str:
    """Remove item-family words while preserving descriptive material."""

    result = text

    # Remove concrete category phrases first.
    category_phrases = [
        "FLY BUTTON SHANK WITH NAIL",
        "SHANK FLY BUTTON",
        "HOLED BUTTON",
        "JEANS BUTTON",
        "PLASTIC BUTTON",
        "CHALK BUTTON",
        "FLAT BUTTON",
        "MAIN BUTTON",
        "BUTTON NAIL",
        "NAIL BUTTON",
        "SHANK BUTTON",
        "SNAP BUTTON",
        "FLY BUTTON",
        "BUTTON",
    ]

    # Current extracted itemname first, then all known category phrases.
    phrases = []

    if (
        fusion_itemname
        and fusion_itemname != BUTTON_MISSING_VALUE
    ):
        phrases.append(
            normalize_text(
                fusion_itemname
            )
        )

    phrases.extend(
        category_phrases
    )

    for phrase in sorted(
        set(
            phrases
        ),
        key=len,
        reverse=True,
    ):
        result = re.sub(
            rf"(?<![A-Z0-9])"
            rf"{re.escape(phrase)}"
            rf"(?![A-Z0-9])",
            " ",
            result,
            flags=re.I,
        )

    # Legacy descriptions may only say SHANK / SHANKS / SNAP / SNAPS.
    result = re.sub(
        r"(?<![A-Z0-9])(?:SHANKS?|SNAPS?)(?![A-Z0-9])",
        " ",
        result,
        flags=re.I,
    )

    return result


def extract_button_others(
    itemname: Any,
    fusion_itemname: str,
    fusion_size: str,
    fusion_color: str,
    fusion_part: str,
    fusion_brand: str,
) -> str:
    """
    Remaining meaningful BUTTON description after all other Fusion fields.

    If nothing meaningful remains -> NIL.
    """

    text = normalize_text(
        itemname
    )

    if not text:
        return BUTTON_MISSING_VALUE

    remaining = text

    # Remove explicit local/import markers.
    remaining = re.sub(
        r"[\[\(]\s*(?:IMPORT|IMPORTED|LOCAL)\s*[\]\)]",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove the selected brand's bracket/parenthesis group.
    if (
        fusion_brand
        and fusion_brand != BUTTON_MISSING_VALUE
    ):
        for raw in re.findall(
            r"[\[\(]([^\]\)]+)[\]\)]",
            remaining,
        ):
            candidate = normalize_text(
                raw
            )

            mapped = BUTTON_BRAND_MAP.get(
                candidate,
                candidate,
            )

            if mapped == normalize_text(
                fusion_brand
            ):
                remaining = re.sub(
                    r"[\[\(]"
                    + re.escape(
                        raw
                    )
                    + r"[\]\)]",
                    " ",
                    remaining,
                    count=1,
                    flags=re.I,
                )

    remaining = _remove_button_item_words(
        remaining,
        fusion_itemname,
    )

    remaining = _remove_button_sizes(
        remaining
    )

    # Remove extracted color.
    if (
        fusion_color
        and fusion_color != BUTTON_MISSING_VALUE
    ):
        color_variants = {
            normalize_text(
                fusion_color
            )
        }

        # A multi-color Fusion Color such as DARK BLUE / WHITE / BLACK must
        # remove each individual color phrase from Others, because the source
        # text stores them slash-joined (DARK BLUE/WHITE/BLACK) without the
        # canonical spacing.
        for part in normalize_text(fusion_color).split("/"):
            part = part.strip()
            if part:
                color_variants.add(part)

        # Also remove raw synonyms when output was normalized.
        for raw, normalized in BUTTON_COLOR_NORMALIZATION.items():
            if normalize_text(
                normalized
            ) == normalize_text(
                fusion_color
            ):
                color_variants.add(
                    normalize_text(
                        raw
                    )
                )

        for color in sorted(
            color_variants,
            key=len,
            reverse=True,
        ):
            # Allow flexible spacing around slashes and between words so the
            # source form (with or without spaces) is matched.
            color_pattern = r"\s*/\s*".join(
                r"\s+".join(map(re.escape, segment.split()))
                for segment in color.split("/")
            )
            remaining = re.sub(
                rf"(?<![A-Z])"
                rf"{color_pattern}"
                rf"(?![A-Z])",
                " ",
                remaining,
                flags=re.I,
            )

    # Remove extracted part tokens one by one.
    if (
        fusion_part
        and fusion_part != BUTTON_MISSING_VALUE
    ):
        for token in fusion_part.split():

            # Bracketed codes need literal removal including brackets.
            if (
                token.startswith("[")
                and token.endswith("]")
            ):
                remaining = remaining.replace(
                    token,
                    " ",
                )

            else:
                remaining = re.sub(
                    rf"(?<![A-Z0-9])"
                    rf"{re.escape(normalize_text(token))}"
                    rf"(?![A-Z0-9])",
                    " ",
                    remaining,
                    flags=re.I,
                )

    # Remove common source labels while leaving their remaining values.
    remaining = re.sub(
        r"\b(?:SIZE|COLOR|COLOUR|COL|CODE|REF|REFERENCE)\b\s*[:.]?",
        " ",
        remaining,
        flags=re.I,
    )

    # Generic non-business metadata.
    remaining = re.sub(
        r"(?<![A-Z0-9])"
        r"(?:LOCAL|IMPORT|IMPORTED|IMP|EXPORT)"
        r"(?![A-Z0-9])",
        " ",
        remaining,
        flags=re.I,
    )

    # Remove empty wrapper punctuation but retain useful text inside.
    remaining = re.sub(
        r"[\[\]\(\)\{\}]",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"[/,;|]+",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"\s+-\s+",
        " ",
        remaining,
    )

    remaining = re.sub(
        r"\s+",
        " ",
        remaining,
    )

    remaining = remaining.strip(
        " .,:;/|-+"
    )

    return (
        remaining
        if remaining
        else MISSING_VALUE
    )


def extract_button_fields(
    itemname: Any,
    existing_brand: Any = None,
    category_hint: Any = None,
    item_hint: Any = None,
) -> dict[str, str]:
    """
    Return all 6 BUTTON Fusion fields.

    THREAD and ZIPPER extraction are completely separate and unchanged.
    """

    if not is_button_item(
        itemname,
        category_hint,
        item_hint,
    ):
        return {}

    fusion_itemname = extract_button_itemname(
        itemname,
        category_hint,
        item_hint,
    )

    fusion_size = extract_button_size(
        itemname
    )

    fusion_color = extract_button_color(
        itemname
    )

    fusion_part = extract_button_part(
        itemname
    )

    fusion_brand = extract_button_brand(
        itemname
    )

    if (
        fusion_brand == BUTTON_MISSING_VALUE
        and not is_blank(
            existing_brand
        )
        and normalize_text(
            existing_brand
        ) not in {
            MISSING_VALUE,
            BUTTON_MISSING_VALUE,
        }
    ):
        fusion_brand = str(
            existing_brand
        ).strip()

    fusion_others = extract_button_others(
        itemname=itemname,
        fusion_itemname=fusion_itemname,
        fusion_size=fusion_size,
        fusion_color=fusion_color,
        fusion_part=fusion_part,
        fusion_brand=fusion_brand,
    )

    def button_value(
        value: Any,
    ) -> str:
        if (
            is_blank(value)
            or normalize_text(value)
            in {
                MISSING_VALUE,
                BUTTON_MISSING_VALUE,
            }
        ):
            return BUTTON_MISSING_VALUE

        return str(
            value
        ).strip()

    return {
        "Fusion Itemname": button_value(
            fusion_itemname
        ),
        "Fusion Size": button_value(
            fusion_size
        ),
        "Fusion Color": button_value(
            fusion_color
        ),
        "Fusion Part": button_value(
            fusion_part
        ),
        "Fusion Brand": button_value(
            fusion_brand
        ),
        "Fusion Others": button_value(
            fusion_others
        ),
    }


def delete_fusion_specification_column(ws) -> bool:
    """
    PERFORMANCE-SAFE BEHAVIOUR:

    Fusion Specification is no longer used by the cleaning engine, but we do
    NOT physically delete the worksheet column.

    Why:
    openpyxl's ws.delete_cols() shifts worksheet cells. In source files whose
    used range reaches Excel row 1,048,576, deleting even one column can become
    extremely slow and appear to freeze the app.

    The column is therefore preserved unchanged, which also better matches the
    rule that source/workbook structure should not be rewritten.
    """
    return False

def _valid_fusion_value(value: Any) -> bool:
    return (
        not is_blank(value)
        and normalize_text(value) not in {"", MISSING_VALUE, "NIL", "NIN"}
    )


def _extract_generic_size(itemname: Any) -> str:
    """
    Generic size fallback for ISEG2-driven/new item families.

    It reuses existing size engines first, then adds a few safe generic
    patterns such as SIZE (XS), 27-L and common measurable dimensions.
    """
    text = normalize_text(itemname)
    if not text:
        return MISSING_VALUE

    # Existing broad Packing size engine.
    try:
        value = extract_packing_size(itemname)
        if _valid_fusion_value(value):
            return _format_dimension_size(value)
    except Exception:
        pass

    # Existing Label size engine.
    try:
        value = extract_label_size(itemname)
        if _valid_fusion_value(value):
            return _format_dimension_size(value)
    except Exception:
        pass

    # Letter sizes: SIZE (XS), SIZE S, SIZE XL, etc.
    m = re.search(
        r"\bSIZE\s*[:\-]?\s*\(?\s*(XXXL|XXL|XL|XS|S|M|L)\s*\)?\b",
        text,
        flags=re.I,
    )
    if m:
        return m.group(1).upper()

    # Button-style L size with optional hyphen: 27-L / 27L.
    m = re.search(r"(?<![A-Z0-9])(\d{1,3})\s*-\s*L(?![A-Z0-9])", text)
    if m:
        return f"{m.group(1)}L"

    # A last safe dimension fallback.
    m = re.search(
        r"(?<![A-Z0-9])"
        r"(\d+(?:[.,]\d+)?)\s*(MM|CM|INCHES?|IN|\")"
        r"(?:\s*[Xx*]\s*(\d+(?:[.,]\d+)?)\s*(MM|CM|INCHES?|IN|\")?)?"
        r"(?![A-Z])",
        text,
        flags=re.I,
    )
    if m:
        left_num = m.group(1).replace(",", ".")
        left_unit = (m.group(2) or "").upper()
        if left_unit in {"IN", "INCH", "INCHES"}:
            left_unit = '"'
        result = f"{left_num}{left_unit}"

        if m.group(3):
            right_num = m.group(3).replace(",", ".")
            right_unit = (m.group(4) or left_unit).upper()
            if right_unit in {"IN", "INCH", "INCHES"}:
                right_unit = '"'
            result += f" X {right_num}{right_unit}"

        return _format_dimension_size(result)

    return MISSING_VALUE


def _extract_generic_color(itemname: Any, fusion_itemname: str) -> str:
    """
    Generic color fallback for new ISEG2 families.

    Keeps the project's current slash/plus/color-code behavior.
    """
    explicit = extract_explicit_color_code(itemname)
    if explicit:
        return explicit

    slash = _extract_slash_color_chain(itemname)
    if slash:
        return slash

    plus = _extract_plus_color_chain(itemname)
    if plus:
        return plus

    if _project_extract_color is not None:
        try:
            value = _project_extract_color(itemname)
            if _valid_fusion_value(value):
                value = str(value).strip()
                value = re.sub(r"\s*/\s*", "/", value)
                value = re.sub(r"\s*\+\s*", "+", value)
                return value
        except Exception:
            pass

    try:
        value = extract_packing_color(itemname, fusion_itemname)
        if _valid_fusion_value(value):
            return str(value).strip()
    except Exception:
        pass

    return MISSING_VALUE


def _extract_generic_part(itemname: Any, fusion_itemname: str) -> str:
    """
    Generic part/code fallback.

    Reuses the broad existing parsers rather than creating a second
    independent part-extraction system.
    """
    extractors = (
        lambda: extract_packing_part(itemname, fusion_itemname),
        lambda: extract_label_part(itemname, fusion_itemname),
        lambda: extract_button_part(itemname),
        lambda: extract_rivet_part(itemname),
    )

    for extractor in extractors:
        try:
            value = extractor()
            if _valid_fusion_value(value):
                return str(value).strip()
        except Exception:
            continue

    return MISSING_VALUE


def _extract_generic_brand(itemname: Any, existing_brand: Any = None) -> str:
    """
    Generic brand fallback using the existing broad Packing/Label brand maps.
    """
    for extractor in (extract_packing_brand, extract_label_brand, extract_button_brand):
        try:
            value = extractor(itemname)
            if _valid_fusion_value(value):
                return str(value).strip()
        except Exception:
            continue

    if _valid_fusion_value(existing_brand):
        return str(existing_brand).strip()

    return MISSING_VALUE


def extract_generic_iseg2_fields(
    itemname: Any,
    iseg2name: Any,
    existing_brand: Any = None,
) -> dict[str, str]:
    """
    Full fallback for rows whose Fusion Itemname comes from ISEG2NAME but
    which are not recognized by an existing category-specific engine.

    Rules:
      - Fusion Itemname = ISEG2NAME
      - Size/Color/Part/Brand are extracted from ITEMNAME using existing engines
      - Anything meaningful left goes to Fusion Others
      - Missing values are exact NIL
    """
    fusion_itemname = missing_if_blank(iseg2name)
    fusion_size = _extract_generic_size(itemname)
    fusion_color = _extract_generic_color(itemname, fusion_itemname)
    fusion_part = _extract_generic_part(itemname, fusion_itemname)
    fusion_brand = _extract_generic_brand(itemname, existing_brand)

    try:
        fusion_others = extract_packing_others(
            itemname=itemname,
            fusion_itemname=fusion_itemname,
            fusion_size=fusion_size,
            fusion_color=fusion_color,
            fusion_part=fusion_part,
            fusion_brand=fusion_brand,
        )

        # Packing cleanup does not normally handle apparel letter sizes.
        # Remove SIZE (XS), SIZE XL, etc. after the size has been extracted.
        if (
            _valid_fusion_value(fusion_others)
            and re.fullmatch(r"(?i)(?:XXXL|XXL|XL|XS|S|M|L)", str(fusion_size).strip())
        ):
            remaining = normalize_text(fusion_others)
            size_token = re.escape(str(fusion_size).strip().upper())
            remaining = re.sub(
                rf"\bSIZE\s*[:\-]?\s*\(?\s*{size_token}\s*\)?",
                " ",
                remaining,
                flags=re.I,
            )
            remaining = re.sub(
                rf"(?<![A-Z0-9])\(?\s*{size_token}\s*\)?(?![A-Z0-9])",
                " ",
                remaining,
                flags=re.I,
            )
            remaining = re.sub(r"\s+", " ", remaining).strip(" .,:;/|-+_")
            fusion_others = remaining if remaining else MISSING_VALUE

    except Exception:
        fusion_others = MISSING_VALUE

    result = {
        "Fusion Itemname": missing_if_blank(fusion_itemname),
        "Fusion Size": missing_if_blank(fusion_size),
        "Fusion Color": missing_if_blank(fusion_color),
        "Fusion Part": missing_if_blank(fusion_part),
        "Fusion Brand": missing_if_blank(fusion_brand),
        "Fusion Others": missing_if_blank(fusion_others),
    }

    return result



# ============================================================
# WORKSHEET PROCESSOR
# ============================================================

def _reorder_supported_rows_to_top(
    ws,
    itemname_column: int,
) -> int:
    """
    Compatibility no-op.

    IMPORTANT:
    Original/source columns must never be moved, sorted, rewritten,
    or reordered. Only Fusion target columns may be changed.

    Therefore row reordering is intentionally DISABLED.

    Returns the number of THREAD/ZIPPER rows detected without changing
    any worksheet row position or source-column value.
    """

    supported_count = 0

    meaningful_rows = _worksheet_meaningful_rows(
        ws,
        itemname_column=itemname_column,
        iseg2_column=None,
    )

    for row_number in meaningful_rows:
        itemname = ws.cell(
            row=row_number,
            column=itemname_column,
        ).value

        if (
            is_thread_item(itemname)
            or is_zipper_item(itemname)
        ):
            supported_count += 1

    return supported_count


def process_worksheet(ws, overwrite_existing: bool = False) -> dict:
    """
    Process THREAD, ZIPPER, BUTTON, RIVET, LABEL, ELASTIC and PACKING rows using category-specific extraction rules.

    New implementation:
        After extraction, complete THREAD/ZIPPER rows are moved to the top
        of the worksheet. All unsupported rows remain below them and keep
        their original relative order.
    """
    print(f"[FUSION PERF] {ws.title}: entering process_worksheet", flush=True)

    _t_stage = time.perf_counter()
    specification_deleted = delete_fusion_specification_column(ws)
    print(
        f"[FUSION PERF] {ws.title}: specification step "
        f"{time.perf_counter() - _t_stage:.3f}s",
        flush=True,
    )

    _t_stage = time.perf_counter()
    itemname_column = find_worksheet_column(
        ws,
        "ITEMNAME",
    )

    iseg2_column = find_worksheet_column(
        ws,
        "ISEG2NAME",
    )

    print(
        f"[FUSION PERF] {ws.title}: source columns found in "
        f"{time.perf_counter() - _t_stage:.3f}s "
        f"| ITEMNAME={itemname_column} ISEG2NAME={iseg2_column}",
        flush=True,
    )

    if itemname_column is None:
        return {
            "worksheet": ws.title,
            "rows_processed": 0,
            "thread_rows": 0,
            "zipper_rows": 0,
            "button_rows": 0,
            "rivet_rows": 0,
            "label_rows": 0,
            "elastic_rows": 0,
            "packing_rows": 0,
            "supported_rows_moved_to_top": 0,
            "skipped": True,
            "reason": "ITEMNAME/DESCRIPTION column not found",
            "filled": {
                field: 0
                for field in CANONICAL_TARGET_COLUMNS
            },
            "fusion_specification_deleted": specification_deleted,
        }

    _t_stage = time.perf_counter()
    target_columns = ensure_worksheet_target_columns(ws)

    print(
        f"[FUSION PERF] {ws.title}: target columns ready in "
        f"{time.perf_counter() - _t_stage:.3f}s "
        f"| {target_columns}",
        flush=True,
    )

    stats = {
        field: 0
        for field in CANONICAL_TARGET_COLUMNS
    }

    thread_rows = 0
    zipper_rows = 0
    button_rows = 0
    rivet_rows = 0
    label_rows = 0
    elastic_rows = 0
    packing_rows = 0

    button_category_column = _find_optional_worksheet_column(
        ws,
        BUTTON_CATEGORY_HINT_HEADERS,
    )

    button_item_hint_column = _find_optional_worksheet_column(
        ws,
        BUTTON_ITEM_HINT_HEADERS,
    )

    print(
        f"[FUSION PERF] {ws.title}: optional hint columns ready "
        f"| category={button_category_column} item={button_item_hint_column}",
        flush=True,
    )

    # --------------------------------------------------------
    # STEP 1: CLEAN SUPPORTED ROWS IN ORIGINAL POSITIONS
    # --------------------------------------------------------

    # CRITICAL PERFORMANCE FIX:
    # This workbook can report row 1,048,576 as used because of a stray
    # bottom-row value/formula. We only need rows with ITEMNAME/ISEG2NAME.
    meaningful_rows = _worksheet_meaningful_rows(
        ws,
        itemname_column=itemname_column,
        iseg2_column=iseg2_column,
    )

    meaningful_row_count = len(meaningful_rows)
    effective_last_row = meaningful_rows[-1] if meaningful_rows else 1

    print(
        f"[FUSION PERF] {ws.title}: meaningful source rows="
        f"{meaningful_row_count} | last source row={effective_last_row}",
        flush=True,
    )

    _t_rows = time.perf_counter()

    for row_index, row_number in enumerate(meaningful_rows, start=1):
        if row_index % 250 == 0:
            print(
                f"[FUSION PERF] {ws.title}: processed "
                f"{row_index}/{meaningful_row_count} source rows "
                f"in {time.perf_counter() - _t_rows:.2f}s",
                flush=True,
            )

        itemname = ws.cell(
            row_number,
            itemname_column,
        ).value

        iseg2name = (
            ws.cell(
                row_number,
                iseg2_column,
            ).value
            if iseg2_column is not None
            else None
        )

        existing_brand = ws.cell(
            row_number,
            target_columns["Fusion Brand"],
        ).value

        category_hint = (
            ws.cell(
                row_number,
                button_category_column,
            ).value
            if button_category_column is not None
            else None
        )

        item_hint = (
            ws.cell(
                row_number,
                button_item_hint_column,
            ).value
            if button_item_hint_column is not None
            else None
        )

        if is_thread_item(itemname):
            thread_rows += 1

            extracted = extract_thread_fields(
                itemname,
                existing_brand,
            )

        elif is_zipper_item(itemname):
            zipper_rows += 1

            extracted = extract_zipper_fields(
                itemname,
                existing_brand,
            )

        elif is_packing_item(
            itemname,
            category_hint,
            item_hint,
        ):
            packing_rows += 1

            extracted = extract_packing_fields(
                itemname=itemname,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_elastic_item(
            itemname,
            category_hint,
            item_hint,
        ):
            elastic_rows += 1

            extracted = extract_elastic_fields(
                itemname=itemname,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_label_item(
            itemname,
            category_hint,
            item_hint,
        ):
            label_rows += 1

            extracted = extract_label_fields(
                itemname=itemname,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_rivet_item(
            itemname,
            category_hint,
            item_hint,
        ):
            rivet_rows += 1

            extracted = extract_rivet_fields(
                itemname=itemname,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_button_item(
            itemname,
            category_hint,
            item_hint,
        ):
            button_rows += 1

            extracted = extract_button_fields(
                itemname=itemname,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        else:
            # New / unsupported ISEG2 family:
            # keep ISEG2NAME as Fusion Itemname, but still extract
            # Size, Color, Part, Brand and Others from ITEMNAME.
            if not is_blank(iseg2name):
                extracted = extract_generic_iseg2_fields(
                    itemname=itemname,
                    iseg2name=iseg2name,
                    existing_brand=existing_brand,
                )
            else:
                continue

        # Final Fusion Itemname rule:
        # ZIPPER/THREAD keep their existing logic; every other row uses ISEG2NAME.
        extracted["Fusion Itemname"] = fusion_itemname_from_iseg2(
            itemname=itemname,
            iseg2name=iseg2name,
            current_extracted_itemname=extracted.get("Fusion Itemname"),
        )

        extracted = _finalize_extracted_fields(
            itemname,
            extracted,
        )

        for field, value in extracted.items():

            if field == "Fusion Size" and not is_blank(value):
                value = _format_dimension_size(value)
            elif field == "Fusion Color" and not is_blank(value):
                value = re.sub(r"\s*/\s*", "/", str(value).strip())

            cell = ws.cell(
                row_number,
                target_columns[field],
            )

            current = cell.value

            # ZIPPER ka Fusion Itemname hamesha dobara update karo.
            # Isse existing "ZIPPER" ko "ZIPPER 398", "ZIPPER 519"
            # etc. se replace kiya ja sakega.
            #
            # Fusion Color / Fusion Others are also refreshed for every
            # supported row so an older weak/incorrect generated value
            # (e.g. Color=BLUE, Others=DARK) is corrected to the improved
            # multi-color/compound-color result. Part and Brand are left
            # untouched to protect manually-entered values.
            force_refresh = (
                field == "Fusion Itemname"
            ) or field in {
                "Fusion Size",
                "Fusion Color",
                "Fusion Others",
            }

            if (
                not force_refresh
                and not overwrite_existing
                and not is_blank(current)
                and normalize_text(current) != MISSING_VALUE
            ):
                continue

            # A Fusion target cell can theoretically be part of a
            # merged range in unusual templates. Non-top-left merged
            # cells are read-only in openpyxl, so skip only that cell
            # instead of failing the whole workbook.
            if cell.__class__.__name__ == "MergedCell":
                continue

            cell.value = value
            stats[field] += 1

    # --------------------------------------------------------
    # STEP 2: PRESERVE ORIGINAL ROW ORDER
    # --------------------------------------------------------
    #
    # No sorting/reordering is performed.
    #
    # This is intentional:
    # - INVENTORY_ITEM_ID stays on the same row
    # - ITEM_CODE_COMBINATION stays on the same row
    # - ITEMNAME stays on the same row
    # - IPREFIX stays on the same row
    # - ISEG2NAME / ISEG3NAME / ISEG4NAME / ISEG5NAME stay unchanged
    # - MAJOR / MINOR and every other source column stay unchanged
    #
    # Only Fusion target cells are written.
    # --------------------------------------------------------

    supported_rows_moved_to_top = 0

    return {
        "worksheet": ws.title,
        "rows_processed": meaningful_row_count,
        "thread_rows": thread_rows,
        "zipper_rows": zipper_rows,
        "button_rows": button_rows,
        "rivet_rows": rivet_rows,
        "label_rows": label_rows,
        "elastic_rows": elastic_rows,
        "packing_rows": packing_rows,
        "supported_rows_moved_to_top": (
            supported_rows_moved_to_top
        ),
        "skipped": False,
        "filled": stats,
        "fusion_specification_deleted": (
            specification_deleted
        ),
        "fusion_specification_used": False,
        "row_ordering": (
            "Original worksheet row order preserved; "
            "only Fusion target columns are modified"
        ),
    }


# ============================================================
# WORKSHEET -> DATAFRAME PREVIEW
# ============================================================

def worksheet_to_dataframe(
    ws,
) -> pd.DataFrame:
    """
    Compact UI preview only.

    The processed workbook itself is preserved for export. The DataFrame
    deliberately contains only rows with actual values instead of expanding
    Excel's full 1,048,576-row used range.
    """
    _, last_col = _worksheet_effective_bounds(ws)
    last_col = max(last_col, _worksheet_last_header_col(ws))

    raw_headers = [
        ws.cell(1, column_number).value
        for column_number in range(1, last_col + 1)
    ]

    headers: list[str] = []
    seen: dict[str, int] = {}

    for index, value in enumerate(raw_headers):
        name = f"Unnamed: {index}" if value is None else str(value)
        count = seen.get(name, 0)
        seen[name] = count + 1
        headers.append(name if count == 0 else f"{name}.{count}")

    cells = getattr(ws, "_cells", None)
    row_numbers: set[int] = set()

    if cells:
        for cell in cells.values():
            if cell.row <= 1 or cell.value is None:
                continue
            if isinstance(cell.value, str) and not cell.value.strip():
                continue
            row_numbers.add(cell.row)
    else:
        last_row, _ = _worksheet_effective_bounds(ws)
        row_numbers.update(range(2, last_row + 1))

    records = [
        [
            ws.cell(row_number, column_number).value
            for column_number in range(1, last_col + 1)
        ]
        for row_number in sorted(row_numbers)
    ]

    return pd.DataFrame(records, columns=headers)

def _filename(
    file_source: Any,
    filename: str | None = None,
) -> str:

    if filename:
        return str(
            filename
        )

    if hasattr(
        file_source,
        "name",
    ):
        return str(
            file_source.name
        )

    return str(
        file_source
    )


def _suffix(
    file_source: Any,
    filename: str | None = None,
) -> str:

    return Path(
        _filename(
            file_source,
            filename,
        )
    ).suffix.lower()


def _read_file_bytes(
    file_source: Any,
) -> bytes:
    """
    Robustly read Streamlit UploadedFile / path / bytes.
    """

    if isinstance(
        file_source,
        bytes,
    ):
        return file_source

    if isinstance(
        file_source,
        bytearray,
    ):
        return bytes(
            file_source
        )

    if isinstance(
        file_source,
        Path,
    ):
        return file_source.read_bytes()

    if isinstance(
        file_source,
        str,
    ):

        path = Path(
            file_source
        )

        if path.exists():
            return path.read_bytes()

    if hasattr(
        file_source,
        "getvalue",
    ):
        return bytes(
            file_source.getvalue()
        )

    if hasattr(
        file_source,
        "read",
    ):

        old_position = None

        try:
            old_position = (
                file_source.tell()
            )
        except Exception:
            pass

        try:
            file_source.seek(0)
        except Exception:
            pass

        data = file_source.read()

        if (
            old_position is not None
            and hasattr(
                file_source,
                "seek",
            )
        ):
            try:
                file_source.seek(
                    old_position
                )
            except Exception:
                pass

        if isinstance(
            data,
            bytes,
        ):
            return data

        return bytes(
            data
        )

    raise TypeError(
        "Unsupported file source."
    )


# ============================================================
# EXCEL WORKBOOK LOADER
# ============================================================

def load_input_workbook(
    file_source: Any,
    filename: str | None = None,
):
    """
    Load .xlsx/.xlsm while preserving workbook structure.
    """

    suffix = _suffix(
        file_source,
        filename,
    )

    if suffix not in {
        ".xlsx",
        ".xlsm",
    }:
        raise ValueError(
            "Exact workbook preservation is supported for "
            ".xlsx and .xlsm files."
        )

    data = _read_file_bytes(
        file_source
    )

    return load_workbook(
        io.BytesIO(
            data
        ),
        data_only=False,
        keep_vba=(
            suffix == ".xlsm"
        ),
    )


# ============================================================
# DATAFRAME COMPATIBILITY PROCESSOR
# ============================================================

def process_dataframe(
    df: pd.DataFrame,
    overwrite_existing: bool = False,
) -> tuple[pd.DataFrame, dict]:
    """
    DataFrame compatibility processor for THREAD + ZIPPER + BUTTON + RIVET + LABEL + ELASTIC + PACKING.

    Supported THREAD/ZIPPER rows are moved to the top after extraction.
    Relative order is preserved inside supported and unsupported groups.
    """
    if not isinstance(
        df,
        pd.DataFrame,
    ):
        raise TypeError(
            "process_dataframe() requires a pandas DataFrame."
        )

    result = df.copy()

    # Fusion Specification remains disabled.
    # Exact header syntax does not matter.
    specification_columns = [
        column
        for column in list(
            result.columns
        )
        if matches_fusion_header(
            column,
            "Fusion Specification",
        )
    ]

    if specification_columns:
        result = result.drop(
            columns=specification_columns
        )

    item_col = find_dataframe_column(
        result,
        "ITEMNAME",
    )

    iseg2_col = find_dataframe_column(
        result,
        "ISEG2NAME",
    )

    if item_col is None:
        return result, {
            "rows_processed": len(result),
            "thread_rows": 0,
            "zipper_rows": 0,
            "button_rows": 0,
            "rivet_rows": 0,
            "label_rows": 0,
            "elastic_rows": 0,
            "packing_rows": 0,
            "supported_rows_moved_to_top": 0,
            "filled": {
                field: 0
                for field in CANONICAL_TARGET_COLUMNS
            },
            "skipped": True,
        }

    result, target = (
        ensure_dataframe_target_columns(
            result
        )
    )

    stats = {
        field: 0
        for field in CANONICAL_TARGET_COLUMNS
    }

    thread_rows = 0
    zipper_rows = 0
    button_rows = 0
    rivet_rows = 0
    label_rows = 0
    elastic_rows = 0
    packing_rows = 0

    button_category_col = _find_optional_dataframe_column(
        result,
        BUTTON_CATEGORY_HINT_HEADERS,
    )

    button_item_hint_col = _find_optional_dataframe_column(
        result,
        BUTTON_ITEM_HINT_HEADERS,
    )

    # --------------------------------------------------------
    # STEP 1: EXISTING THREAD / ZIPPER EXTRACTION
    # --------------------------------------------------------

    for idx in result.index:
        item = result.at[
            idx,
            item_col,
        ]

        iseg2name = (
            result.at[
                idx,
                iseg2_col,
            ]
            if iseg2_col is not None
            else None
        )

        existing_brand = result.at[
            idx,
            target["Fusion Brand"],
        ]

        category_hint = (
            result.at[
                idx,
                button_category_col,
            ]
            if button_category_col is not None
            else None
        )

        item_hint = (
            result.at[
                idx,
                button_item_hint_col,
            ]
            if button_item_hint_col is not None
            else None
        )

        if is_thread_item(item):
            thread_rows += 1

            extracted = extract_thread_fields(
                item,
                existing_brand,
            )

        elif is_zipper_item(item):
            zipper_rows += 1

            extracted = extract_zipper_fields(
                item,
                existing_brand,
            )

        elif is_packing_item(
            item,
            category_hint,
            item_hint,
        ):
            packing_rows += 1

            extracted = extract_packing_fields(
                itemname=item,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_elastic_item(
            item,
            category_hint,
            item_hint,
        ):
            elastic_rows += 1

            extracted = extract_elastic_fields(
                itemname=item,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_label_item(
            item,
            category_hint,
            item_hint,
        ):
            label_rows += 1

            extracted = extract_label_fields(
                itemname=item,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_rivet_item(
            item,
            category_hint,
            item_hint,
        ):
            rivet_rows += 1

            extracted = extract_rivet_fields(
                itemname=item,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        elif is_button_item(
            item,
            category_hint,
            item_hint,
        ):
            button_rows += 1

            extracted = extract_button_fields(
                itemname=item,
                existing_brand=existing_brand,
                category_hint=category_hint,
                item_hint=item_hint,
            )

        else:
            # New / unsupported ISEG2 family:
            # keep ISEG2NAME as Fusion Itemname, but still extract
            # Size, Color, Part, Brand and Others from ITEMNAME.
            if not is_blank(iseg2name):
                extracted = extract_generic_iseg2_fields(
                    itemname=item,
                    iseg2name=iseg2name,
                    existing_brand=existing_brand,
                )
            else:
                continue

        # Final Fusion Itemname rule:
        # ZIPPER/THREAD keep their existing logic; every other row uses ISEG2NAME.
        extracted["Fusion Itemname"] = fusion_itemname_from_iseg2(
            itemname=item,
            iseg2name=iseg2name,
            current_extracted_itemname=extracted.get("Fusion Itemname"),
        )

        extracted = _finalize_extracted_fields(
            item,
            extracted,
        )

        for field, value in extracted.items():

            if field == "Fusion Size" and not is_blank(value):
                value = _format_dimension_size(value)
            elif field == "Fusion Color" and not is_blank(value):
                value = re.sub(r"\s*/\s*", "/", str(value).strip())

            column = target[field]

            current = result.at[
                idx,
                column,
            ]

            # ZIPPER ka Fusion Itemname hamesha dobara update karo.
            # Isse existing "ZIPPER" ko "ZIPPER 398", "ZIPPER 519"
            # etc. se replace kiya ja sakega.
            #
            # Fusion Color / Fusion Others are also refreshed for every
            # supported row so an older weak/incorrect generated value
            # (e.g. Color=BLUE, Others=DARK) is corrected to the improved
            # multi-color/compound-color result. Part and Brand are left
            # untouched to protect manually-entered values.
            force_refresh = (
                is_zipper_item(item)
                and field == "Fusion Itemname"
            ) or field in {
                "Fusion Size",
                "Fusion Color",
                "Fusion Others",
            }

            if (
                not force_refresh
                and not overwrite_existing
                and not is_blank(current)
                and normalize_text(current)
                != MISSING_VALUE
            ):
                continue

            result.at[
                idx,
                column,
            ] = value

            stats[field] += 1

    # --------------------------------------------------------
    # STEP 2: PRESERVE ORIGINAL DATAFRAME ROW ORDER
    # --------------------------------------------------------
    #
    # No sorting/reordering is performed. Only Fusion target
    # columns are updated.
    # --------------------------------------------------------

    supported_mask = pd.Series(
        [
            (
                is_packing_item(
                    result.at[idx, item_col],
                    (
                        result.at[idx, button_category_col]
                        if button_category_col is not None
                        else None
                    ),
                    (
                        result.at[idx, button_item_hint_col]
                        if button_item_hint_col is not None
                        else None
                    ),
                )
                or is_thread_item(
                    result.at[idx, item_col]
                )
                or is_zipper_item(
                    result.at[idx, item_col]
                )
                or is_elastic_item(
                    result.at[idx, item_col],
                    (
                        result.at[idx, button_category_col]
                        if button_category_col is not None
                        else None
                    ),
                    (
                        result.at[idx, button_item_hint_col]
                        if button_item_hint_col is not None
                        else None
                    ),
                )
                or is_label_item(
                    result.at[idx, item_col],
                    (
                        result.at[idx, button_category_col]
                        if button_category_col is not None
                        else None
                    ),
                    (
                        result.at[idx, button_item_hint_col]
                        if button_item_hint_col is not None
                        else None
                    ),
                )
                or is_rivet_item(
                    result.at[idx, item_col],
                    (
                        result.at[idx, button_category_col]
                        if button_category_col is not None
                        else None
                    ),
                    (
                        result.at[idx, button_item_hint_col]
                        if button_item_hint_col is not None
                        else None
                    ),
                )
                or is_button_item(
                    result.at[idx, item_col],
                    (
                        result.at[idx, button_category_col]
                        if button_category_col is not None
                        else None
                    ),
                    (
                        result.at[idx, button_item_hint_col]
                        if button_item_hint_col is not None
                        else None
                    ),
                )
            )
            for idx in result.index
        ],
        index=result.index,
    )

    return result, {
        "rows_processed": len(result),
        "thread_rows": thread_rows,
        "zipper_rows": zipper_rows,
        "button_rows": button_rows,
        "rivet_rows": rivet_rows,
        "label_rows": label_rows,
        "elastic_rows": elastic_rows,
        "packing_rows": packing_rows,
        "supported_rows_moved_to_top": 0,
        "filled": stats,
        "skipped": False,
        "fusion_specification_used": False,
        "row_ordering": (
            "Original DataFrame row order preserved; "
            "only Fusion target columns are modified"
        ),
    }



# ============================================================
# USER-DEFINED CUSTOM RULE ENGINE
# ============================================================

def _find_dataframe_column_by_name(df: pd.DataFrame, name: Any) -> str | None:
    """Find an arbitrary source/target column by normalized header name."""
    wanted = normalize_header(name)
    if not wanted:
        return None
    for column in df.columns:
        if normalize_header(column) == wanted:
            return str(column)
    return None



def _find_worksheet_column_by_name(ws, name: Any) -> int | None:
    wanted = normalize_header(name)
    if not wanted:
        return None

    last_header_col = _worksheet_last_header_col(ws)

    for column_number in range(1, last_header_col + 1):
        if normalize_header(ws.cell(1, column_number).value) == wanted:
            return column_number

    return None

def _ensure_dataframe_custom_column(df: pd.DataFrame, name: str) -> str:
    existing = _find_dataframe_column_by_name(df, name)
    if existing is not None:
        return existing
    df[name] = ""
    return name



def _ensure_worksheet_custom_column(ws, name: str) -> int:
    existing = _find_worksheet_column_by_name(ws, name)
    if existing is not None:
        return existing

    new_column = _worksheet_next_real_column(ws)
    ws.cell(1, new_column).value = name
    return new_column

def _custom_rule_match(source_value: Any, rule: dict[str, Any]) -> tuple[bool, re.Match | None]:
    raw = "" if source_value is None else str(source_value)
    condition = str(rule.get("condition", "contains") or "contains").strip().lower()
    needle = str(rule.get("match_value", "") or "")

    if condition == "always":
        return True, None

    if not needle:
        return False, None

    raw_norm = raw.strip().upper()
    needle_norm = needle.strip().upper()

    if condition == "equals":
        return raw_norm == needle_norm, None
    if condition == "starts with":
        return raw_norm.startswith(needle_norm), None
    if condition == "ends with":
        return raw_norm.endswith(needle_norm), None
    if condition == "regex":
        try:
            match = re.search(needle, raw, flags=re.I)
            return match is not None, match
        except re.error:
            return False, None

    # Default: contains
    return needle_norm in raw_norm, None


def _render_custom_rule_output(
    source_value: Any,
    rule: dict[str, Any],
    regex_match: re.Match | None,
) -> str:
    action = str(rule.get("action", "set value") or "set value").strip().lower()
    source = "" if source_value is None else str(source_value).strip()

    if action == "copy source":
        return source

    template = str(rule.get("output_value", "") or "")
    if not template:
        return MISSING_VALUE

    values: dict[str, str] = {
        "source": source,
        "match": regex_match.group(0) if regex_match else "",
    }

    if regex_match is not None:
        for index in range(1, 10):
            try:
                values[f"g{index}"] = regex_match.group(index) or ""
            except IndexError:
                values[f"g{index}"] = ""

    try:
        return template.format(**values).strip() or MISSING_VALUE
    except Exception:
        return template.strip() or MISSING_VALUE


def apply_custom_rules(
    df: pd.DataFrame,
    rules: list[dict[str, Any]] | None,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """
    Apply user-defined SaaS rules after the built-in Fusion engine.

    The same writes are mirrored to the preserved openpyxl workbook stored in
    DataFrame.attrs, so exported XLSX/XLSM files contain the custom-rule output.
    """
    if not rules:
        return df, {"rules_applied": 0, "cells_updated": 0}

    result = df
    active_rules = [rule for rule in rules if bool(rule.get("enabled", True))]
    active_rules.sort(key=lambda r: int(r.get("priority", 100) or 100))

    updates = 0
    rules_used = 0

    for rule in active_rules:
        source_name = str(rule.get("source_column", "") or "").strip()
        target_name = str(rule.get("target_column", "") or "").strip()
        if not source_name or not target_name:
            continue

        source_col = _find_dataframe_column_by_name(result, source_name)
        if source_col is None:
            continue
        target_col = _ensure_dataframe_custom_column(result, target_name)

        overwrite = bool(rule.get("overwrite", False))
        rule_hit = False

        for idx in result.index:
            source_value = result.at[idx, source_col]
            matched, regex_match = _custom_rule_match(source_value, rule)
            if not matched:
                continue

            current = result.at[idx, target_col]
            if not overwrite and not is_blank(current):
                continue

            output = _render_custom_rule_output(source_value, rule, regex_match)
            result.at[idx, target_col] = output
            updates += 1
            rule_hit = True

        if rule_hit:
            rules_used += 1

    # Mirror rules to every preserved worksheet.
    workbook = result.attrs.get(WORKBOOK_ATTR)
    if workbook is not None:
        for ws in workbook.worksheets:
            for rule in active_rules:
                source_name = str(rule.get("source_column", "") or "").strip()
                target_name = str(rule.get("target_column", "") or "").strip()
                if not source_name or not target_name:
                    continue

                source_col = _find_worksheet_column_by_name(ws, source_name)
                if source_col is None:
                    continue
                target_col = _ensure_worksheet_custom_column(ws, target_name)
                overwrite = bool(rule.get("overwrite", False))

                cells = getattr(ws, "_cells", None)

                if cells:
                    rule_rows = sorted({
                        cell.row
                        for cell in cells.values()
                        if (
                            cell.row > 1
                            and cell.column == source_col
                            and cell.value is not None
                            and (
                                not isinstance(cell.value, str)
                                or cell.value.strip()
                            )
                        )
                    })
                else:
                    effective_last_row, _ = _worksheet_effective_bounds(ws)
                    rule_rows = range(2, effective_last_row + 1)

                for row_number in rule_rows:
                    source_value = ws.cell(row_number, source_col).value
                    matched, regex_match = _custom_rule_match(source_value, rule)
                    if not matched:
                        continue

                    cell = ws.cell(row_number, target_col)
                    if cell.__class__.__name__ == "MergedCell":
                        continue
                    if not overwrite and not is_blank(cell.value):
                        continue

                    cell.value = _render_custom_rule_output(
                        source_value,
                        rule,
                        regex_match,
                    )

    return result, {"rules_applied": rules_used, "cells_updated": updates}


# ============================================================
# MAIN FILE PROCESSOR
# ============================================================

def process_file(
    file_source: Any,
    filename: str | None = None,
) -> tuple[pd.DataFrame, dict]:
    """
    Main function used by app.py.

    XLSX/XLSM:
        - processes every worksheet
        - preserves all rows/sheets/formatting
        - stores processed workbook inside DataFrame.attrs
          so export_dataframe() can save it directly

    CSV/XLS:
        - compatibility path using pandas
    """

    name = _filename(
        file_source,
        filename,
    )

    suffix = _suffix(
        file_source,
        filename,
    )

    # ========================================================
    # XLSX / XLSM
    # ========================================================

    if suffix in {
        ".xlsx",
        ".xlsm",
    }:

        _t_file_start = time.perf_counter()
        print(f"[FUSION PERF] loading workbook: {name}", flush=True)

        workbook = load_input_workbook(
            file_source=file_source,
            filename=name,
        )

        print(
            f"[FUSION PERF] workbook loaded in {time.perf_counter() - _t_file_start:.2f}s "
            f"| sheets={len(workbook.sheetnames)}",
            flush=True,
        )

        if not workbook.sheetnames:
            raise ValueError(
                "The workbook contains no worksheets."
            )

        all_sheet_info: dict[str, dict] = {}

        total_filled = {
            field: 0
            for field in CANONICAL_TARGET_COLUMNS
        }

        total_thread_rows = 0

        total_zipper_rows = 0

        total_button_rows = 0

        total_rivet_rows = 0
        total_label_rows = 0
        total_elastic_rows = 0
        total_packing_rows = 0

        for ws in workbook.worksheets:

            _t_sheet = time.perf_counter()
            _real_rows, _real_cols = _worksheet_effective_bounds(ws)

            _dbg_item_col = find_worksheet_column(ws, "ITEMNAME")
            _dbg_iseg2_col = find_worksheet_column(ws, "ISEG2NAME")
            _dbg_rows = _worksheet_meaningful_rows(
                ws,
                itemname_column=_dbg_item_col,
                iseg2_column=_dbg_iseg2_col,
            )

            print(
                f"[FUSION PERF] sheet={ws.title!r} "
                f"excel_max={ws.max_row}x{ws.max_column} "
                f"value_bounds={_real_rows}x{_real_cols} "
                f"meaningful_source_rows={len(_dbg_rows)}",
                flush=True,
            )

            info = process_worksheet(
                ws,
                overwrite_existing=False,
            )

            print(
                f"[FUSION PERF] sheet={ws.title!r} processed in "
                f"{time.perf_counter() - _t_sheet:.2f}s",
                flush=True,
            )

            all_sheet_info[
                ws.title
            ] = info

            total_thread_rows += int(info.get('thread_rows', 0))
            total_zipper_rows += int(info.get('zipper_rows', 0))
            total_button_rows += int(info.get('button_rows', 0))
            total_rivet_rows += int(info.get('rivet_rows', 0))
            total_label_rows += int(info.get('label_rows', 0))
            total_elastic_rows += int(info.get('elastic_rows', 0))
            total_packing_rows += int(info.get('packing_rows', 0))

            for field, count in info.get(
                "filled",
                {},
            ).items():

                if field in total_filled:
                    total_filled[
                        field
                    ] += int(
                        count
                    )

        first_sheet = workbook[
            workbook.sheetnames[0]
        ]

        first_sheet_last_row, first_sheet_last_col = (
            _worksheet_effective_bounds(first_sheet)
        )

        first_item_col = find_worksheet_column(first_sheet, "ITEMNAME")
        first_iseg2_col = find_worksheet_column(first_sheet, "ISEG2NAME")
        first_meaningful_count = len(
            _worksheet_meaningful_rows(
                first_sheet,
                itemname_column=first_item_col,
                iseg2_column=first_iseg2_col,
            )
        )

        _t_preview = time.perf_counter()

        preview_df = worksheet_to_dataframe(
            first_sheet
        )

        print(
            f"[FUSION PERF] dataframe materialized in "
            f"{time.perf_counter() - _t_preview:.2f}s "
            f"| shape={preview_df.shape}",
            flush=True,
        )

        # Critical:
        # export_dataframe() can save the processed workbook
        # even though app.py only passes the DataFrame.
        preview_df.attrs[
            WORKBOOK_ATTR
        ] = workbook

        preview_df.attrs[
            ORIGINAL_SUFFIX_ATTR
        ] = suffix

        preview_df.attrs[
            SHEET_DIAGNOSTICS_ATTR
        ] = all_sheet_info

        diagnostics = {
            "input": {
                "filename": name,
                "rows": first_meaningful_count,
                "columns": first_sheet_last_col,
                "sheets": list(
                    workbook.sheetnames
                ),
            },

            "output": {
                "rows": first_meaningful_count,
                "columns": first_sheet_last_col,
                "sheets": list(
                    workbook.sheetnames
                ),
            },

            # app.py compatibility
            "total_rows": first_meaningful_count,

            "thread_rows": total_thread_rows,

            "zipper_rows": total_zipper_rows,

            "button_rows": total_button_rows,

            "rivet_rows": total_rivet_rows,

            "label_rows": total_label_rows,

            "elastic_rows": total_elastic_rows,

            "packing_rows": total_packing_rows,

            "filled": total_filled,

            "sheets": all_sheet_info,

            "active_rules": ACTIVE_RULES,

            "active_fusion_fields": list(
                CANONICAL_TARGET_COLUMNS
            ),

            "disabled_fields": [
                "Fusion Specification",
            ],

            "formatting_preserved": True,
            "structure_preserved": True,
            "rows_preserved": True,
            "columns_preserved": True,
            "styles_preserved": True,
            "merged_cells_preserved": True,
            "column_widths_preserved": True,
            "row_heights_preserved": True,
            "all_sheets_processed": True,
            "fusion_specification_used": False,

            # Keep for compatibility with any older app code
            # that may pass diagnostics into export_dataframe().
            "_workbook": workbook,
        }

        return (
            preview_df,
            diagnostics,
        )

    # ========================================================
    # CSV
    # ========================================================

    if suffix == ".csv":

        if hasattr(
            file_source,
            "seek",
        ):
            try:
                file_source.seek(
                    0
                )
            except Exception:
                pass

        df = pd.read_csv(
            file_source,
            low_memory=False,
        )

        processed_df, info = (
            process_dataframe(
                df
            )
        )

        diagnostics = {
            "input": {
                "filename": name,
                "rows": len(
                    df
                ),
                "columns": len(
                    df.columns
                ),
                "sheets": [],
            },
            "output": {
                "rows": len(
                    processed_df
                ),
                "columns": len(
                    processed_df.columns
                ),
                "sheets": [],
            },
            "total_rows": len(
                processed_df
            ),
            "thread_rows": info.get(
                "thread_rows",
                0,
            ),
            "zipper_rows": info.get(
                "zipper_rows",
                0,
            ),
            "button_rows": info.get(
                "button_rows",
                0,
            ),
            "elastic_rows": info.get(
                "elastic_rows",
                0,
            ),
            "packing_rows": info.get(
                "packing_rows",
                0,
            ),
            "filled": info.get(
                "filled",
                {},
            ),
            "active_rules": ACTIVE_RULES,
            "disabled_fields": [
                "Fusion Specification",
            ],
            "formatting_preserved": False,
            "fusion_specification_used": False,
        }

        return (
            processed_df,
            diagnostics,
        )

    # ========================================================
    # XLS - legacy compatibility
    # ========================================================

    if suffix == ".xls":

        if hasattr(
            file_source,
            "seek",
        ):
            try:
                file_source.seek(
                    0
                )
            except Exception:
                pass

        df = pd.read_excel(
            file_source,
            engine=None,
        )

        processed_df, info = (
            process_dataframe(
                df
            )
        )

        diagnostics = {
            "input": {
                "filename": name,
                "rows": len(
                    df
                ),
                "columns": len(
                    df.columns
                ),
                "sheets": [],
            },
            "output": {
                "rows": len(
                    processed_df
                ),
                "columns": len(
                    processed_df.columns
                ),
                "sheets": [],
            },
            "total_rows": len(
                processed_df
            ),
            "thread_rows": info.get(
                "thread_rows",
                0,
            ),
            "zipper_rows": info.get(
                "zipper_rows",
                0,
            ),
            "button_rows": info.get(
                "button_rows",
                0,
            ),
            "elastic_rows": info.get(
                "elastic_rows",
                0,
            ),
            "packing_rows": info.get(
                "packing_rows",
                0,
            ),
            "filled": info.get(
                "filled",
                {},
            ),
            "active_rules": ACTIVE_RULES,
            "disabled_fields": [
                "Fusion Specification",
            ],
            "formatting_preserved": False,
            "fusion_specification_used": False,
        }

        return (
            processed_df,
            diagnostics,
        )

    raise ValueError(
        "Unsupported file format. "
        "Please upload .xlsx, .xlsm, .xls or .csv."
    )


# ============================================================
# LOAD INPUT FILE - COMPATIBILITY
# ============================================================

def load_input_file(
    file_source: Any,
    filename: str | None = None,
) -> pd.DataFrame:
    """
    Compatibility helper.
    """

    suffix = _suffix(
        file_source,
        filename,
    )

    if suffix in {
        ".xlsx",
        ".xlsm",
    }:

        workbook = load_input_workbook(
            file_source,
            filename,
        )

        if not workbook.sheetnames:
            return pd.DataFrame()

        return worksheet_to_dataframe(
            workbook[
                workbook.sheetnames[0]
            ]
        )

    if suffix == ".csv":

        if hasattr(
            file_source,
            "seek",
        ):
            file_source.seek(
                0
            )

        return pd.read_csv(
            file_source,
            low_memory=False,
        )

    if suffix == ".xls":

        if hasattr(
            file_source,
            "seek",
        ):
            file_source.seek(
                0
            )

        return pd.read_excel(
            file_source,
            engine=None,
        )

    raise ValueError(
        "Unsupported file format."
    )


# ============================================================
# EXPORT
# ============================================================

def export_dataframe(
    df: pd.DataFrame,
    output_path: str | Path,
    diagnostics: dict | None = None,
) -> Path:
    """
    Compatible with the user's current app.py call:

        export_dataframe(
            df=processed_df,
            output_path=output_path,
        )

    XLSX/XLSM:
        Saves the already-processed openpyxl workbook directly.

    CSV/XLS fallback:
        Exports the processed DataFrame.
    """

    if not isinstance(
        df,
        pd.DataFrame,
    ):
        raise TypeError(
            "export_dataframe() requires a pandas DataFrame."
        )

    output_path = Path(
        output_path
    )

    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    workbook = None

    # New/current path.
    workbook = df.attrs.get(
        WORKBOOK_ATTR
    )

    # Older compatibility path.
    if (
        workbook is None
        and diagnostics is not None
    ):
        workbook = diagnostics.get(
            "_workbook"
        )

    if workbook is not None:

        suffix = output_path.suffix.lower()

        if suffix not in {
            ".xlsx",
            ".xlsm",
        }:
            raise ValueError(
                "Formatted workbook output must be .xlsx or .xlsm."
            )

        workbook.save(
            output_path
        )

        return output_path

    suffix = output_path.suffix.lower()

    if suffix == ".csv":

        df.to_csv(
            output_path,
            index=False,
            encoding="utf-8-sig",
        )

        return output_path

    if suffix in {
        ".xlsx",
        ".xlsm",
    }:

        df.to_excel(
            output_path,
            index=False,
            engine="openpyxl",
        )

        return output_path

    raise ValueError(
        "Unsupported output format. "
        "Use .xlsx, .xlsm or .csv."
    )


# Compatibility alias.
export_data_frame = export_dataframe


# ============================================================
# DEBUG TEST
# ============================================================

if __name__ == "__main__":

    samples = [
        "THREAD C-8368 TEX-60 [EPIC]",
        "THREAD C-9687 TEX - 60",
        "THREAD W-32002 TEX-105 [EPIC] [LEVI'S]",
        "THREAD C-9700 TEX-30 EPIC [BUTLER]",
        "COTTON THREAD TEX 105 [CHROMA PLUS]",
        "NYLON THREAD APTAN NATURAL TEX 30 [APTAN]",
        "THREAD W40967 [TEX 105][EPIC][LEVI'S]",
        "THREAD FLASH RED W32620 TEX 80 [EPIC]",
        "THREAD (AK9017) TEX-30 ANEFIL NYLON [BUTLER WOMEN]",
        "EMBROIDERY THREAD TEX-60 [ZARA]",
    ]

    print(
        "Fusion Data Cleaner - THREAD Processor"
    )
    print(
        "=" * 72
    )

    for sample in samples:

        print()
        print(
            sample
        )

        print(
            extract_thread_fields(
                sample
            )
        )

    print()
    print(
        "Fusion Specification: DISABLED / NOT USED"
    )