"""
Test Fusion Brand Organization Feature

Comprehensive tests to verify that rows are organized by "Fusion Brand"
after cleaning, while preserving all data and existing functionality.
"""

import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook
import pandas as pd

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent))

from backend.engine.processor import process_file, export_dataframe


def create_test_scattered_brands():
    """Create a worksheet where brands are randomly scattered."""
    print("\n" + "="*70)
    print("TEST 1: Scattered Brands (Randomized Order)")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    ws = wb.create_sheet("Data")
    ws.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    
    # Intentionally scatter brands throughout
    test_data = [
        ["ZIPPER 692", "ITEM1", "LOCAL1", "LEVI'S", "", "", "", "", ""],
        ["BUTTON 123", "ITEM2", "LOCAL2", "AQUA", "", "", "", "", ""],
        ["THREAD RED", "ITEM3", "LOCAL3", "ZARA", "", "", "", "", ""],
        ["PATCH GOLD", "ITEM4", "LOCAL4", "LEVI'S", "", "", "", "", ""],
        ["LABEL WHITE", "ITEM5", "LOCAL5", "WILD FABLES", "", "", "", "", ""],
        ["CARE LABEL", "ITEM6", "LOCAL6", "AQUA", "", "", "", "", ""],
        ["BUTTON SILVER", "ITEM7", "LOCAL7", "LEVI'S", "", "", "", "", ""],
        ["ZIPPER BLUE", "ITEM8", "LOCAL8", "ZARA", "", "", "", "", ""],
        ["THREAD GOLD", "ITEM9", "LOCAL9", "AQUA", "", "", "", "", ""],
        ["PATCH BLACK", "ITEM10", "LOCAL10", "LEVI'S", "", "", "", "", ""],
    ]
    
    for row in test_data:
        ws.append(row)
    
    path = Path("test_data/test_scattered_brands.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Brands scattered: LEVI'S at rows 2,5,8,11 → AQUA at rows 3,6,10 → ZARA at rows 4,9 → WILD FABLES at row 6")
    
    return path


def create_test_already_clean():
    """Create a worksheet that's already clean but with scattered brands."""
    print("\n" + "="*70)
    print("TEST 2: Already Clean Data (Scattered Brands)")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    ws = wb.create_sheet("Inventory")
    ws.append(["ITEMNAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Brand", "Fusion Local/IMP", "ISEG3NAME"])
    
    # Already has Fusion data filled, but brands are scattered
    test_data = [
        ["ZIPPER 692", "ZIPPER", "692", "BLACK", "LEVI'S", "LOCAL", "L1"],
        ["BUTTON 123", "BUTTON", "123", "WHITE", "AQUA", "IMP", "L2"],
        ["THREAD 50", "THREAD", "50", "RED", "LEVI'S", "LOCAL", "L3"],
        ["PATCH 5", "PATCH", "5", "GOLD", "ZARA", "IMP", "L4"],
        ["ZIPPER 100", "ZIPPER", "100", "BLUE", "AQUA", "LOCAL", "L5"],
        ["BUTTON 50", "BUTTON", "50", "SILVER", "LEVI'S", "IMP", "L6"],
        ["THREAD 100", "THREAD", "100", "GREEN", "ZARA", "LOCAL", "L7"],
        ["PATCH 10", "PATCH", "10", "COPPER", "AQUA", "IMP", "L8"],
    ]
    
    for row in test_data:
        ws.append(row)
    
    path = Path("test_data/test_already_clean.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Data already clean with Fusion columns filled")
    print(f"  - Brands scattered: LEVI'S, AQUA, ZARA")
    
    return path


def create_test_with_blanks():
    """Create a worksheet with some blank Fusion Brand values."""
    print("\n" + "="*70)
    print("TEST 3: With Blank Fusion Brand Values")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    ws = wb.create_sheet("Data")
    ws.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    
    test_data = [
        ["ZIPPER 692", "ITEM1", "LOCAL1", "LEVI'S", "", "", "", "", ""],
        ["BUTTON 123", "ITEM2", "LOCAL2", "", "", "", "", "", ""],  # Blank brand
        ["THREAD RED", "ITEM3", "LOCAL3", "ZARA", "", "", "", "", ""],
        ["PATCH GOLD", "ITEM4", "LOCAL4", "LEVI'S", "", "", "", "", ""],
        ["LABEL WHITE", "ITEM5", "LOCAL5", "", "", "", "", "", ""],  # Blank brand
        ["CARE LABEL", "ITEM6", "LOCAL6", "LEVI'S", "", "", "", "", ""],
        ["BUTTON SILVER", "ITEM7", "LOCAL7", "", "", "", "", "", ""],  # Blank brand
    ]
    
    for row in test_data:
        ws.append(row)
    
    path = Path("test_data/test_with_blanks.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Contains blank Fusion Brand values at rows 3, 5, 7")
    print(f"  - These should appear at the end after organization")
    
    return path


def create_test_no_fusion_brand():
    """Create a worksheet without Fusion Brand column."""
    print("\n" + "="*70)
    print("TEST 4: Without Fusion Brand Column")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    ws = wb.create_sheet("Data")
    ws.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP"])
    
    test_data = [
        ["ZIPPER 692", "ITEM1", "LOCAL1", "", "", "", ""],
        ["BUTTON 123", "ITEM2", "LOCAL2", "", "", "", ""],
        ["THREAD RED", "ITEM3", "LOCAL3", "", "", "", ""],
        ["PATCH GOLD", "ITEM4", "LOCAL4", "", "", "", ""],
    ]
    
    for row in test_data:
        ws.append(row)
    
    path = Path("test_data/test_no_fusion_brand.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Does NOT contain Fusion Brand column")
    print(f"  - Should process normally without organization")
    
    return path


def create_test_multisheet():
    """Create a multi-sheet workbook with different brand distributions."""
    print("\n" + "="*70)
    print("TEST 5: Multi-Sheet Workbook")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    # Sheet 1: With Fusion Brand, scattered
    ws1 = wb.create_sheet("Sheet1")
    ws1.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    
    for idx, (item, brand) in enumerate([
        ("ZIPPER 692", "LEVI'S"),
        ("BUTTON 123", "AQUA"),
        ("THREAD RED", "LEVI'S"),
        ("PATCH GOLD", "ZARA"),
        ("LABEL WHITE", "AQUA"),
    ]):
        ws1.append([item, f"ITEM{idx+1}", f"LOCAL{idx+1}", brand, "", "", "", "", ""])
    
    # Sheet 2: Without Fusion Brand
    ws2 = wb.create_sheet("Sheet2")
    ws2.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "Fusion Itemname", "Fusion Size"])
    
    for idx, item in enumerate(["ZIPPER 100", "BUTTON 50", "THREAD 100"]):
        ws2.append([item, f"ITEM{idx+1}", f"LOCAL{idx+1}", "", ""])
    
    # Sheet 3: With Fusion Brand, already organized
    ws3 = wb.create_sheet("Sheet3")
    ws3.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    
    for idx, (item, brand) in enumerate([
        ("ZIPPER 692", "ZARA"),
        ("BUTTON 123", "ZARA"),
        ("THREAD RED", "LEVI'S"),
        ("PATCH GOLD", "LEVI'S"),
        ("LABEL WHITE", "AQUA"),
    ]):
        ws3.append([item, f"ITEM{idx+1}", f"LOCAL{idx+1}", brand, "", "", "", "", ""])
    
    path = Path("test_data/test_multisheet.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Sheet1: With Fusion Brand (scattered)")
    print(f"  - Sheet2: Without Fusion Brand")
    print(f"  - Sheet3: With Fusion Brand (multiple brands)")
    
    return path


def verify_organization(output_wb, expected_brand_order=None, test_name=""):
    """Verify that rows are properly organized by Fusion Brand."""
    
    all_passed = True
    
    for ws in output_wb.worksheets:
        
        print(f"\nVerifying worksheet: {ws.title}")
        
        # Find Fusion Brand column
        fusion_brand_col = None
        for col in range(1, ws.max_column + 1):
            header = ws.cell(row=1, column=col).value
            if header and str(header).strip().upper() == "FUSION BRAND":
                fusion_brand_col = col
                break
        
        if fusion_brand_col is None:
            print(f"  ✓ No Fusion Brand column - rows unchanged (expected)")
            continue
        
        # Extract brands from all rows
        brands = []
        rows_per_brand = {}
        
        for row in range(2, ws.max_row + 1):
            brand_value = ws.cell(row=row, column=fusion_brand_col).value
            brand_key = str(brand_value).strip().upper() if brand_value else ""
            brands.append(brand_key)
            
            if brand_key not in rows_per_brand:
                rows_per_brand[brand_key] = []
            rows_per_brand[brand_key].append(row)
        
        # Verify organization: all rows of same brand should be together
        organized = True
        current_brand = None
        brand_regions = {}
        
        for brand in brands:
            if brand != current_brand:
                if brand in brand_regions:
                    # Brand appears again - not organized!
                    organized = False
                    break
                current_brand = brand
                if brand not in brand_regions:
                    brand_regions[brand] = 0
            brand_regions[brand] += 1
        
        if organized:
            print(f"  ✓ Rows properly grouped by brand")
        else:
            print(f"  ✗ Rows NOT properly organized - brands are scattered")
            all_passed = False
        
        # Verify blanks are at the end
        if "" in rows_per_brand:
            blank_rows = rows_per_brand[""]
            last_non_blank_row = max([row for brand in rows_per_brand if brand != "" for row in rows_per_brand[brand]], default=1)
            first_blank_row = min(blank_rows)
            
            if first_blank_row > last_non_blank_row:
                print(f"  ✓ Blank brands placed at end (rows {blank_rows})")
            else:
                print(f"  ✗ Blank brands NOT at end - found at rows {blank_rows}")
                all_passed = False
        
        print(f"  - Unique brands: {len([b for b in rows_per_brand if b != ''])}")
        print(f"  - Blank brand rows: {len(rows_per_brand.get('', []))}")
        for brand in sorted([b for b in rows_per_brand if b != '']):
            print(f"    - {brand}: {len(rows_per_brand[brand])} rows")
    
    return all_passed


def test_processing(test_file, test_name):
    """Process a test file and verify organization."""
    print(f"\nProcessing: {test_name}")
    print("-" * 70)
    
    try:
        # Load original to get row counts
        original_wb = load_workbook(test_file)
        original_row_counts = {ws.title: ws.max_row for ws in original_wb.worksheets}
        
        print(f"Original row counts:")
        for sheet_name in original_wb.sheetnames:
            print(f"  - {sheet_name}: {original_row_counts[sheet_name]} rows")
        
        # Process the file
        print(f"\nProcessing file...")
        with open(test_file, 'rb') as f:
            processed_df, diagnostics = process_file(f, test_file.name)
        
        print(f"✓ Processing completed")
        
        # Export the file
        output_file = test_file.parent / f"{test_file.stem}_cleaned.xlsx"
        export_dataframe(processed_df, output_file, diagnostics=diagnostics)
        print(f"✓ Exported to: {output_file}")
        
        # Load and verify output
        output_wb = load_workbook(output_file)
        output_row_counts = {ws.title: ws.max_row for ws in output_wb.worksheets}
        
        print(f"\nOutput row counts:")
        for sheet_name in output_wb.sheetnames:
            print(f"  - {sheet_name}: {output_row_counts[sheet_name]} rows")
        
        # Verify row preservation
        rows_match = True
        for sheet_name in original_row_counts:
            if original_row_counts[sheet_name] == output_row_counts[sheet_name]:
                print(f"✓ {sheet_name}: Rows preserved ({original_row_counts[sheet_name]})")
            else:
                print(f"✗ {sheet_name}: Row count changed! ({original_row_counts[sheet_name]} → {output_row_counts[sheet_name]})")
                rows_match = False
        
        if not rows_match:
            return False
        
        # Verify organization
        org_passed = verify_organization(output_wb, test_name=test_name)
        
        if org_passed:
            print(f"\n✓✓✓ TEST PASSED ✓✓✓\n")
        else:
            print(f"\n✗ Organization verification failed\n")
        
        return org_passed
        
    except Exception as e:
        print(f"\n✗✗✗ TEST FAILED ✗✗✗")
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    print("\n" + "="*70)
    print("FUSION BRAND ORGANIZATION TEST SUITE")
    print("="*70)
    
    results = {}
    
    # Test 1: Scattered brands
    path1 = create_test_scattered_brands()
    results["Test 1: Scattered Brands"] = test_processing(path1, "Scattered brands")
    
    # Test 2: Already clean
    path2 = create_test_already_clean()
    results["Test 2: Already Clean"] = test_processing(path2, "Already clean data")
    
    # Test 3: With blanks
    path3 = create_test_with_blanks()
    results["Test 3: With Blanks"] = test_processing(path3, "Blank brand values")
    
    # Test 4: No Fusion Brand
    path4 = create_test_no_fusion_brand()
    results["Test 4: No Fusion Brand"] = test_processing(path4, "No Fusion Brand column")
    
    # Test 5: Multi-sheet
    path5 = create_test_multisheet()
    results["Test 5: Multi-Sheet"] = test_processing(path5, "Multi-sheet workbook")
    
    # Summary
    print("\n" + "="*70)
    print("TEST SUMMARY")
    print("="*70)
    for test_name, passed in results.items():
        status = "✓ PASSED" if passed else "✗ FAILED"
        print(f"{test_name}: {status}")
    
    all_passed = all(results.values())
    print("="*70)
    if all_passed:
        print("✓✓✓ ALL TESTS PASSED ✓✓✓")
    else:
        print("✗✗✗ SOME TESTS FAILED ✗✗✗")
    
    sys.exit(0 if all_passed else 1)
