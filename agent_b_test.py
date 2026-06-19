import os
import sys
import traceback
import pandas as pd

try:
    from abbott_mismatch_checker import perform_comparison

    master_path = r"c:\projects\DOCS\Abbott Item Mismatch Checker\22092025 Material Sheet of ADD.xlsx"
    item_path = r"c:\projects\DOCS\Abbott Item Mismatch Checker\add Import Item Report 02-JUN-2026_03_41_PM.xlsx"
    ext_path = r"c:\projects\DOCS\Abbott Item Mismatch Checker\Commercial Invoice_S2601798505_extract.csv"

    print(f"Running Agent B test loop...")
    result = perform_comparison(master_path, item_path, ext_path, status_callback=lambda x: print("Status:", x))
    
    df = result['df']
    print(f"\n--- SUCCESS ---")
    print(f"Total Rows returned: {len(df)}")
    print(f"Mismatches preview:\n{df.head(10)}")

except Exception as e:
    print(f"\n--- ERROR CAUGHT BY AGENT B ---")
    traceback.print_exc()
