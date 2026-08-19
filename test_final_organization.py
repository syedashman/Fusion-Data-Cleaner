"""
Test to verify Fusion Brand organization in final Excel output.

This test creates a scattered-brand worksheet, processes it,
and verifies the final Excel file has rows organized by Fusion Brand.
"""

import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook
import pandas as pd

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent))

from backend.engine.processor import process_file, export_dataframe


def create_test_scattered_large():
    """Create workbook with scattered brands (like the user's real data)."""
    print("\n" + "="*70)
    print("TEST: Large Worksheet with Scattered Brands (2,311 rows)")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet("Data")
    
    # Create header
    headers = ["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", 
               "Fusion Itemname", "Fusion Size", "Fusion Color", 
               "Fusion Local/IMP", "Fusion Brand"]
    ws.append(headers)
    
    # Create scattered brand data that mimics the user's example
    brands_scattered = [
        "Levi's", "ART CLASS", "Levi's", "AQUA", "AQUA", "AQUA",
        "WILD FABLE", "AQUA", "BSMEN'S", "WILD FABLE", "BSMEN'S", "AQUA",
        "BR", "GAP-ON-WOMEN", "BSMEN'S", "AQUA", "BR", "Big Star Men Premium",
        "WILD FABLE", "BUTLER MENS", "BUTLER MENS", "ZARA TRF", "BUTLER",
        "[WRANGLER]", "[ZARA TRF]", "MANGO"
    ]
    
    # Repeat this pattern to create 2,311 data rows (26 brands * ~88 repetitions)
    all_brands = brands_scattered * 90  # Create enough to have 2,340 rows (26*90)
    all_brands = all_brands[:2311]  # Trim to exactly 2,311
    
    for idx, brand in enumerate(all_brands):
        ws.append([
            f"ITEM_{idx}", f"ISEG2_{idx}", f"ISEG3_{idx}", f"ISEG5_{idx}",
            "", "", "", "", brand
        ])
    
    print(f"✓ Created worksheet with {len(all_brands)} scattered data rows")
    
    path = Path("test_data/test_organization_final.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Saved to: {path}")
    print(f"✓ Input row count: {ws.max_row - 1} data rows (plus 1 header)")
    
    return path


def verify_organization(wb_path):
    """Verify that final Excel file has organized rows."""
    print(f"\n{'='*70}")
    print("VERIFYING ORGANIZATION IN FINAL EXCEL FILE")
    print(f"{'='*70}")
    
    wb = load_workbook(wb_path)
    ws = wb.active
    
    print(f"\nWorksheet: {ws.title}")
    print(f"Total rows: {ws.max_row} (including header)")
    print(f"Data rows: {ws.max_row - 1}")
    
    # Find Fusion Brand column
    fusion_brand_col = None
    for col in range(1, ws.max_column + 1):
        header = ws.cell(row=1, column=col).value
        if header and "FUSION BRAND" in str(header).upper():
            fusion_brand_col = col
            break
    
    if fusion_brand_col is None:
        print("✗ Fusion Brand column not found!")
        return False
    
    print(f"✓ Fusion Brand column found at column {fusion_brand_col}")
    
    # Extract brands from all data rows
    brands = []
    for row in range(2, ws.max_row + 1):
        brand = ws.cell(row=row, column=fusion_brand_col).value
        brands.append(brand if brand else "")
    
    print(f"\n✓ Extracted {len(brands)} brand values")
    
    # Check organization: same brands should be together
    is_organized = True
    current_brand = None
    brand_groups = {}
    group_positions = {}
    
    for idx, brand in enumerate(brands):
        if brand != current_brand:
            # Brand changed - check if we've seen it before
            if brand in brand_groups:
                # Same brand appears again after a different brand - NOT organized!
                print(f"✗ Brand '{brand}' appears scattered (at row {idx+2} after seeing different brand)")
                is_organized = False
            else:
                # First time seeing this brand
                brand_groups[brand] = []
                group_positions[brand] = idx + 2  # Row number (data rows start at row 2)
            
            current_brand = brand
        
        brand_groups[brand].append(idx)
    
    # Print organization details
    print(f"\n✓ Unique brands found: {len(brand_groups)}")
    
    # Show all brands and their counts
    sorted_brands = sorted(brand_groups.keys())
    
    print(f"\nBrand Organization:")
    for brand in sorted_brands:
        count = len(brand_groups[brand])
        start_row = group_positions[brand]
        print(f"  {brand:30} → {count:4} rows (starting at row {start_row})")
    
    if is_organized:
        print(f"\n✓✓✓ ROWS ARE PROPERLY ORGANIZED ✓✓✓")
    else:
        print(f"\n✗✗✗ ROWS ARE NOT ORGANIZED ✗✗✗")
        
        # Show first 30 brands to debug
        print(f"\nFirst 30 brand values in output:")
        for idx, brand in enumerate(brands[:30]):
            print(f"  Row {idx+2}: {brand}")
    
    return is_organized


def test_complete_pipeline():
    """Test the complete pipeline: create → process → verify."""
    print("\n" + "="*70)
    print("COMPLETE PIPELINE TEST")
    print("="*70)
    
    # Create test file
    test_file = create_test_scattered_large()
    
    # Verify input (before processing)
    print(f"\nVERIFYING INPUT FILE:")
    original_wb = load_workbook(test_file)
    original_rows = original_wb.active.max_row - 1
    print(f"✓ Input file has {original_rows} data rows")
    
    # Process the file
    print(f"\nPROCESSING FILE:")
    try:
        with open(test_file, 'rb') as f:
            processed_df, diagnostics = process_file(f, test_file.name)
        print(f"✓ File processed successfully")
    except Exception as e:
        print(f"✗ Processing failed: {e}")
        import traceback
        traceback.print_exc()
        return False
    
    # Export the file
    print(f"\nEXPORTING FILE:")
    output_file = test_file.parent / f"{test_file.stem}_cleaned.xlsx"
    try:
        export_dataframe(processed_df, output_file, diagnostics=diagnostics)
        print(f"✓ File exported to: {output_file}")
    except Exception as e:
        print(f"✗ Export failed: {e}")
        import traceback
        traceback.print_exc()
        return False
    
    # Verify output
    print(f"\nVERIFYING OUTPUT FILE:")
    output_wb = load_workbook(output_file)
    output_rows = output_wb.active.max_row - 1
    print(f"✓ Output file has {output_rows} data rows")
    
    # Check row preservation
    if original_rows == output_rows:
        print(f"✓ Row count preserved: {original_rows} → {output_rows}")
    else:
        print(f"✗ Row count NOT preserved: {original_rows} → {output_rows}")
        return False
    
    # Verify organization in output
    is_org = verify_organization(output_file)
    
    return is_org


if __name__ == "__main__":
    success = test_complete_pipeline()
    
    print("\n" + "="*70)
    if success:
        print("✓✓✓ TEST PASSED - ORGANIZATION WORKING ✓✓✓")
    else:
        print("✗✗✗ TEST FAILED - ORGANIZATION NOT WORKING ✗✗✗")
    print("="*70)
    
    sys.exit(0 if success else 1)
