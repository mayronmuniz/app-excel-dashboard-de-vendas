
import pandas as pd
import os

file_path = r'c:\Users\Mayron Muniz\Documents\App-Excel-Dashboard-de-Vendas\dashboard_xbox_finalizado.xlsx'

try:
    xl = pd.ExcelFile(file_path)
    print(f"Sheet names: {xl.sheet_names}")
    
    # Preview data from the first sheet or a likely data sheet
    for sheet in xl.sheet_names:
        if 'base' in sheet.lower() or 'dados' in sheet.lower():
            print(f"\nPreview of sheet '{sheet}':")
            df = pd.read_excel(file_path, sheet_name=sheet, nrows=5)
            print(df.to_string())
except Exception as e:
    print(f"Error reading excel file: {e}")
