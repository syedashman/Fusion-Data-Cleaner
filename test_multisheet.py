"""
Test Multi-Sheet Excel Processing

This script verifies that the Fusion Data Cleaner correctly processes
Excel workbooks containing multiple worksheets with different column layouts.
"""

import sys
from pathlib import Path
from openpyxl import Workbook, load_workbook
import pandas as pd

# Add backend to path
sys.path.insert(0, str(Path(__file__).parent))

from backend.engine.processor import process_file, export_dataframe


def create_test_workbook_basic():
    """Create a simple 2-sheet workbook with same columns."""
    print("\n" + "="*70)
    print("TEST 1: Basic Multi-Sheet (Same Columns)")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    # Sheet 1
    ws1 = wb.create_sheet("Sheet1")
    ws1.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    ws1.append(["ZIPPER 692", "ITEM1", "LOCAL", "BRAND1", "", "", "", "", ""])
    ws1.append(["BUTTON 123", "ITEM2", "IMP", "BRAND2", "", "", "", "", ""])
    
    # Sheet 2 with same columns
    ws2 = wb.create_sheet("Arsalan")
    ws2.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    ws2.append(["THREAD RED 50", "THREAD", "LOCAL", "BRAND3", "", "", "", "", ""])
    ws2.append(["PATCH GOLD", "PATCH", "IMP", "BRAND4", "", "", "", "", ""])
    
    path = Path("test_data/test_basic_multisheet.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Sheets: {wb.sheetnames}")
    print(f"  - Sheet1 rows: {ws1.max_row}")
    print(f"  - Arsalan rows: {ws2.max_row}")
    
    return path


def create_test_workbook_different_columns():
    """Create a multi-sheet workbook with different column sets."""
    print("\n" + "="*70)
    print("TEST 2: Multi-Sheet with Different Columns")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    # Sheet 1: Has all columns
    ws1 = wb.create_sheet("Sheet1")
    ws1.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    ws1.append(["ZIPPER 692", "ITEM1", "LOCAL", "BRAND1", "", "", "", "", ""])
    ws1.append(["BUTTON 123", "ITEM2", "IMP", "BRAND2", "", "", "", "", ""])
    ws1.append(["THREAD RED", "THREAD", "LOCAL", "BRAND3", "", "", "", "", ""])
    
    # Sheet 2: Missing ISEG3NAME and ISEG5NAME
    ws2 = wb.create_sheet("Shariq")
    ws2.append(["ITEMNAME", "ISEG2NAME", "Fusion Itemname", "Fusion Size", "Fusion Color"])
    ws2.append(["PATCH GOLD 50", "PATCH", "", "", ""])
    ws2.append(["LABEL WHITE", "LABEL", "", "", ""])
    ws2.append(["CARE LABEL", "CARE", "", "", ""])
    
    # Sheet 3: Missing ITEMNAME (only ISEG columns)
    ws3 = wb.create_sheet("RIAZ")
    ws3.append(["ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Local/IMP", "Fusion Brand"])
    ws3.append(["ITEM1", "LOCAL1", "BRAND1", "", "", ""])
    ws3.append(["ITEM2", "LOCAL2", "BRAND2", "", "", ""])
    
    # Sheet 4: Only partial Fusion columns
    ws4 = wb.create_sheet("Shoaib")
    ws4.append(["ITEMNAME", "Fusion Itemname", "Fusion Color"])
    ws4.append(["BUTTON SILVER", "", ""])
    ws4.append(["ZIPPER BLUE", "", ""])
    ws4.append(["THREAD GOLD", "", ""])
    ws4.append(["PATCH BLACK", "", ""])
    
    path = Path("test_data/test_different_columns.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Sheets: {wb.sheetnames}")
    print(f"  - Sheet1 (all cols): rows={ws1.max_row}, cols={ws1.max_column}")
    print(f"  - Shariq (no ISEG3/5): rows={ws2.max_row}, cols={ws2.max_column}")
    print(f"  - RIAZ (no ITEMNAME): rows={ws3.max_row}, cols={ws3.max_column}")
    print(f"  - Shoaib (partial): rows={ws4.max_row}, cols={ws4.max_column}")
    
    return path


def create_test_workbook_large_sheet():
    """Create a workbook with a large number of rows in one sheet."""
    print("\n" + "="*70)
    print("TEST 3: Large Sheet with Multiple Tabs (2,311+ rows)")
    print("="*70)
    
    wb = Workbook()
    wb.remove(wb.active)
    
    # Sheet 1: Normal
    ws1 = wb.create_sheet("Data")
    ws1.append(["ITEMNAME", "ISEG2NAME", "ISEG3NAME", "ISEG5NAME", "Fusion Itemname", "Fusion Size", "Fusion Color", "Fusion Local/IMP", "Fusion Brand"])
    for i in range(1, 2312):  # 2311 rows
        ws1.append([f"ITEM_{i} RED", f"CAT_{i}", f"LOCAL_{i}", f"BRAND_{i}", "", "", "", "", ""])
    
    # Sheet 2: Smaller
    ws2 = wb.create_sheet("Summary")
    ws2.append(["ITEMNAME", "Fusion Itemname", "Fusion Size"])
    for i in range(1, 26):  # 25 rows
        ws2.append([f"ITEM_{i} BLUE", "", ""])
    
    path = Path("test_data/test_large_sheet.xlsx")
    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    
    print(f"✓ Created test workbook: {path}")
    print(f"  - Sheets: {wb.sheetnames}")
    print(f"  - Data sheet rows: {ws1.max_row} (2,312 with header)")
    print(f"  - Summary sheet rows: {ws2.max_row} (26 with header)")
    
    return path


def test_processing(test_file, test_name):
    """Process a test file and verify results."""
    print(f"\nProcessing: {test_name}")
    print("-" * 70)
    
    try:
        # Load original workbook to verify structure
        original_wb = load_workbook(test_file)
        original_sheets = original_wb.sheetnames
        original_row_counts = {ws.title: ws.max_row for ws in original_wb.worksheets}
        original_col_counts = {ws.title: ws.max_column for ws in original_wb.worksheets}
        
        print(f"Original workbook:")
        print(f"  - Sheets: {original_sheets}")
        for sheet_name in original_sheets:
            print(f"  - {sheet_name}: {original_row_counts[sheet_name]} rows, {original_col_counts[sheet_name]} columns")
        
        # Process the file
        print(f"\nProcessing file...")
        with open(test_file, 'rb') as f:
            processed_df, diagnostics = process_file(f, test_file.name)
        
        print(f"✓ Processing completed successfully")
        
        # Export the file
        output_file = test_file.parent / f"{test_file.stem}_cleaned.xlsx"
        export_dataframe(processed_df, output_file, diagnostics=diagnostics)
        print(f"✓ Exported to: {output_file}")
        
        # Verify output
        output_wb = load_workbook(output_file)
        output_sheets = output_wb.sheetnames
        output_row_counts = {ws.title: ws.max_row for ws in output_wb.worksheets}
        output_col_counts = {ws.title: ws.max_column for ws in output_wb.worksheets}
        
        print(f"\nOutput workbook:")
        print(f"  - Sheets: {output_sheets}")
        for sheet_name in output_sheets:
            print(f"  - {sheet_name}: {output_row_counts[sheet_name]} rows, {output_col_counts[sheet_name]} columns")
        
        # Verify all sheets are preserved
        if output_sheets == original_sheets:
            print(f"✓ All sheet names preserved: {original_sheets}")
        else:
            print(f"✗ ERROR: Sheet names changed!")
            print(f"  Original: {original_sheets}")
            print(f"  Output: {output_sheets}")
            return False
        
        # Verify row counts are preserved
        all_rows_match = True
        for sheet_name in original_sheets:
            original_rows = original_row_counts[sheet_name]
            output_rows = output_row_counts[sheet_name]
            if original_rows == output_rows:
                print(f"✓ {sheet_name}: Row count preserved ({original_rows} rows)")
            else:
                print(f"✗ {sheet_name}: Row count CHANGED! ({original_rows} → {output_rows})")
                all_rows_match = False
        
        if not all_rows_match:
            return False
        
        # Verify column counts are preserved
        all_cols_match = True
        for sheet_name in original_sheets:
            original_cols = original_col_counts[sheet_name]
            output_cols = output_col_counts[sheet_name]
            if original_cols == output_cols:
                print(f"✓ {sheet_name}: Column count preserved ({original_cols} columns)")
            else:
                print(f"✗ {sheet_name}: Column count CHANGED! ({original_cols} → {output_cols})")
                all_cols_match = False
        
        if not all_cols_match:
            return False
        
        # Print diagnostics
        print(f"\nDiagnostics:")
        print(f"  - Sheets processed: {len(diagnostics['sheets'])}")
        print(f"  - Total cells filled: {sum(diagnostics['filled'].values())}")
        print(f"  - Fill statistics:")
        for field, count in diagnostics['filled'].items():
            print(f"    - {field}: {count}")
        
        print(f"\n✓✓✓ TEST PASSED ✓✓✓\n")
        return True
        
    except Exception as e:
        print(f"\n✗✗✗ TEST FAILED ✗✗✗")
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return False


if __name__ == "__main__":
    print("\n" + "="*70)
    print("MULTI-SHEET EXCEL PROCESSING TEST SUITE")
    print("="*70)
    
    results = {}
    
    # Test 1: Basic multi-sheet
    path1 = create_test_workbook_basic()
    results["Test 1: Basic Multi-Sheet"] = test_processing(path1, "Basic multi-sheet")
    
    # Test 2: Different columns
    path2 = create_test_workbook_different_columns()
    results["Test 2: Different Columns"] = test_processing(path2, "Different columns per sheet")
    
    # Test 3: Large sheet
    path3 = create_test_workbook_large_sheet()
    results["Test 3: Large Sheet (2,311+ rows)"] = test_processing(path3, "Large sheet with multiple tabs")
    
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
