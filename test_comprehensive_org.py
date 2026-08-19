"""
Comprehensive test to verify all edge cases for Fusion Brand organization.

Tests:
- Multiple sheets with different configurations
- Sheets without Fusion Brand column
- Sheets with blank Fusion Brand values
"""

import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent))

from backend.engine.processor import process_file, export_dataframe


def create_comprehensive_test():
    """Create a complex multi-sheet workbook with various scenarios."""
    print("\n" + "="*70)
    print("COMPREHENSIVE TEST: Multi-Sheet Workbook with Edge Cases")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    # ====================================================================
    # SHEET 1: Scattered brands with some blanks
    # ====================================================================
    ws1 = wb.create_sheet("Sheet1_WithBrands")
    
    headers1 = ["ITEMNAME", "ISEG5NAME", "Fusion Itemname", "Fusion Brand"]
    ws1.append(headers1)
    
    data1 = [
        ["ITEM1", "LEVI'S", "", "LEVI'S"],
        ["ITEM2", "AQUA", "", "AQUA"],
        ["ITEM3", "LEVI'S", "", "LEVI'S"],
        ["ITEM4", "", "", ""],  # Blank brand
        ["ITEM5", "ZARA", "", "ZARA"],
        ["ITEM6", "AQUA", "", "AQUA"],
        ["ITEM7", "", "", ""],  # Blank brand
        ["ITEM8", "LEVI'S", "", "LEVI'S"],
        ["ITEM9", "ZARA", "", "ZARA"],
        ["ITEM10", "AQUA", "", "AQUA"],
    ]
    
    for row in data1:
        ws1.append(row)
    
    print(f"✓ Created Sheet1: {len(data1)} rows with scattered brands + blanks")
    
    # ====================================================================
    # SHEET 2: No Fusion Brand column
    # ====================================================================
    ws2 = wb.create_sheet("Sheet2_NoBrand")
    
    headers2 = ["ITEMNAME", "ISEG2NAME", "Fusion Itemname", "Fusion Size"]
    ws2.append(headers2)
    
    data2 = [
        ["ITEM1", "CAT1", "", ""],
        ["ITEM2", "CAT2", "", ""],
        ["ITEM3", "CAT1", "", ""],
        ["ITEM4", "CAT3", "", ""],
        ["ITEM5", "CAT2", "", ""],
    ]
    
    for row in data2:
        ws2.append(row)
    
    print(f"✓ Created Sheet2: {len(data2)} rows WITHOUT Fusion Brand column")
    
    # ====================================================================
    # SHEET 3: Multiple scattered brands (more complex)
    # ====================================================================
    ws3 = wb.create_sheet("Sheet3_Complex")
    
    headers3 = ["ITEMNAME", "ISEG5NAME", "Fusion Itemname", "Fusion Brand"]
    ws3.append(headers3)
    
    data3 = [
        ["ITEM1", "BRAND_A", "", "BRAND_A"],
        ["ITEM2", "BRAND_C", "", "BRAND_C"],
        ["ITEM3", "BRAND_B", "", "BRAND_B"],
        ["ITEM4", "BRAND_A", "", "BRAND_A"],
        ["ITEM5", "", "", ""],  # Blank
        ["ITEM6", "BRAND_C", "", "BRAND_C"],
        ["ITEM7", "BRAND_B", "", "BRAND_B"],
        ["ITEM8", "BRAND_A", "", "BRAND_A"],
        ["ITEM9", "", "", ""],  # Blank
        ["ITEM10", "BRAND_B", "", "BRAND_B"],
    ]
    
    for row in data3:
        ws3.append(row)
    
    print(f"✓ Created Sheet3: {len(data3)} rows with complex brand distribution")
    
    # ====================================================================
    # SHEET 4: All blank brands
    # ====================================================================
    ws4 = wb.create_sheet("Sheet4_AllBlanks")
    
    headers4 = ["ITEMNAME", "Fusion Brand"]
    ws4.append(headers4)
    
    data4 = [
        ["ITEM1", ""],
        ["ITEM2", ""],
        ["ITEM3", ""],
        ["ITEM4", ""],
        ["ITEM5", ""],
    ]
    
    for row in data4:
        ws4.append(row)
    
    print(f"✓ Created Sheet4: {len(data4)} rows with ALL blank brands")
    
    path = Path("test_data/test_comprehensive_org.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Saved to: {path}")
    return path


def verify_sheet_organization(ws, sheet_name):
    """Verify organization of a single sheet."""
    print(f"\n  Verifying Sheet: {sheet_name}")
    
    # Find Fusion Brand column
    fusion_brand_col = None
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header and "FUSION BRAND" in str(header).upper():
            fusion_brand_col = col
            break
    
    if fusion_brand_col is None:
        print(f"    ℹ No Fusion Brand column - skipped (expected)")
        return True
    
    # Extract brands
    brands = []
    for row in range(2, ws.max_row + 1):
        brand = ws.cell(row=row, column=fusion_brand_col).value
        brands.append(brand if brand else "")
    
    # Check organization
    is_organized = True
    current_brand = None
    brand_ranges = {}
    
    for idx, brand in enumerate(brands):
        if brand != current_brand:
            if brand in brand_ranges:
                is_organized = False
                break
            current_brand = brand
            if brand not in brand_ranges:
                brand_ranges[brand] = {"start": idx, "count": 0}
        
        brand_ranges[brand]["count"] += 1
    
    # Print results
    print(f"    ✓ Total rows: {len(brands)}")
    print(f"    ✓ Unique brands: {len(brand_ranges)}")
    
    if is_organized:
        print(f"    ✓ Rows properly organized:")
        for brand in sorted(brand_ranges.keys(), key=lambda x: (x == "", x)):
            count = brand_ranges[brand]["count"]
            display_brand = f"'{brand}'" if brand == "" else brand
            print(f"      - {display_brand}: {count} rows")
        return True
    else:
        print(f"    ✗ Rows NOT organized")
        return False


def test_comprehensive():
    """Run comprehensive tests."""
    
    # Create test file
    test_file = create_comprehensive_test()
    
    print(f"\n{'='*70}")
    print("PROCESSING WORKBOOK")
    print(f"{'='*70}")
    
    # Process
    try:
        with open(test_file, 'rb') as f:
            processed_df, diagnostics = process_file(f, test_file.name)
        print("✓ Processing completed successfully")
    except Exception as e:
        print(f"✗ Processing failed: {e}")
        import traceback
        traceback.print_exc()
        return False
    
    # Export
    output_file = test_file.parent / f"{test_file.stem}_cleaned.xlsx"
    try:
        export_dataframe(processed_df, output_file, diagnostics=diagnostics)
        print(f"✓ Exported to: {output_file}")
    except Exception as e:
        print(f"✗ Export failed: {e}")
        return False
    
    # Verify
    print(f"\n{'='*70}")
    print("VERIFYING OUTPUT WORKBOOK")
    print(f"{'='*70}")
    
    output_wb = load_workbook(output_file)
    
    all_passed = True
    
    for ws in output_wb.worksheets:
        if not verify_sheet_organization(ws, ws.title):
            all_passed = False
    
    return all_passed


if __name__ == "__main__":
    success = test_comprehensive()
    
    print(f"\n{'='*70}")
    if success:
        print("✓✓✓ ALL COMPREHENSIVE TESTS PASSED ✓✓✓")
    else:
        print("✗✗✗ SOME TESTS FAILED ✗✗✗")
    print(f"{'='*70}")
    
    sys.exit(0 if success else 1)
