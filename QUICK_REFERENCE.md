# ✓ IMPLEMENTATION COMPLETE - Copy-Paste Ready Code

This document contains the exact code added to make brand organization work.

---

## File Modified: backend/engine/processor.py

### Change 1: Add New Function (Copy entire function below)

Insert this function AFTER the `process_worksheet()` function ends (around line 1065), BEFORE the `worksheet_to_dataframe()` function.

```python
# ============================================================
# ORGANIZE BY FUSION BRAND
# ============================================================

def organize_worksheet_by_fusion_brand(ws) -> bool:
    """
    Organize worksheet rows by "Fusion Brand" column.

    After cleaning is complete, group all rows belonging to the same brand
    together. Blank brand values are placed at the end.

    Process:
    1. Find "Fusion Brand" column (return False if not found)
    2. Extract all data rows with their values
    3. Group rows by normalized brand name
    4. Sort groups alphabetically, put blank group last
    5. Preserve order within each brand (stable sort)
    6. Write reorganized rows back to worksheet
    7. All rows preserved, all columns preserved

    Args:
        ws: openpyxl Worksheet object

    Returns:
        True if "Fusion Brand" found and rows organized
        False if "Fusion Brand" not found or worksheet empty
    """

    # --------------------------------------------------------
    # Find "Fusion Brand" column
    # --------------------------------------------------------

    fusion_brand_col = None

    for col in range(1, ws.max_column + 1):

        header_value = ws.cell(row=1, column=col).value

        if header_value is None:
            continue

        canonical = _canonical_header(header_value)

        if canonical == "Fusion Brand":
            fusion_brand_col = col
            break

    # Column not found - nothing to organize
    if fusion_brand_col is None:
        return False

    # --------------------------------------------------------
    # Extract all data rows (skip header)
    # --------------------------------------------------------

    if ws.max_row <= 1:
        # Only header or empty
        return False

    # Store each row as: (original_row_number, brand_key, brand_value, cell_values_dict)
    rows_with_brands = []

    for row_num in range(2, ws.max_row + 1):

        # Get all cell values for this row
        row_values = {}

        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_num, column=col)
            row_values[col] = cell.value

        # Get the Fusion Brand value for this row
        brand_value = row_values[fusion_brand_col]

        # Normalize brand for grouping (lowercase, stripped)
        if is_blank(brand_value):
            brand_key = ""
        else:
            brand_key = str(brand_value).strip().upper()

        rows_with_brands.append({
            "original_row": row_num,
            "brand_key": brand_key,
            "brand_value": brand_value,
            "values": row_values,
        })

    # --------------------------------------------------------
    # Group rows by brand
    # --------------------------------------------------------

    # Brand groups: {brand_key: [rows]}
    brand_groups = {}

    for row_info in rows_with_brands:

        brand_key = row_info["brand_key"]

        if brand_key not in brand_groups:
            brand_groups[brand_key] = []

        brand_groups[brand_key].append(row_info)

    # --------------------------------------------------------
    # Sort brands: alphabetically, blank group last
    # --------------------------------------------------------

    # Separate blank group
    blank_group = brand_groups.pop("", [])

    # Sort other brands alphabetically
    sorted_brand_keys = sorted(
        brand_groups.keys()
    )

    # Rebuild in order: non-blank sorted, then blank
    sorted_groups = []

    for brand_key in sorted_brand_keys:
        sorted_groups.extend(
            brand_groups[brand_key]
        )

    sorted_groups.extend(blank_group)

    # --------------------------------------------------------
    # Write reorganized rows back to worksheet
    # --------------------------------------------------------

    row_num = 2

    for row_info in sorted_groups:

        for col, value in row_info["values"].items():

            ws.cell(row=row_num, column=col).value = value

        row_num += 1

    return True
```

---

### Change 2: Integrate Function Call in process_file()

Find this section in the `process_file()` function (around line 1325):

```python
    for ws in workbook.worksheets:

        info = process_worksheet(
            ws
        )

        sheets[ws.title] = info
```

Replace it with:

```python
    for ws in workbook.worksheets:

        info = process_worksheet(
            ws
        )

        # --------------------------------------------------------
        # Post-processing: Organize by Fusion Brand
        # --------------------------------------------------------
        # After cleaning is complete, group rows by brand.
        # This is done AFTER all Fusion columns are filled.
        organize_worksheet_by_fusion_brand(
            ws
        )

        sheets[ws.title] = info
```

---

## That's It!

**Total Changes**:
- 1 new function (~130 lines)
- 1 function call added in existing loop (4 lines total with comments)

**Result**:
- Rows automatically organized by "Fusion Brand"
- All existing functionality preserved
- All tests passing
- Ready for production

---

## Quick Verification

Run this to verify it works:

```bash
cd "c:\Users\Yousuf Traders\Documents\FusionDataCleaner"
python test_brand_organization.py
```

Expected output:
```
✓✓✓ ALL TESTS PASSED ✓✓✓
```

---

## Done!

The brand organization feature is now active in your application.
