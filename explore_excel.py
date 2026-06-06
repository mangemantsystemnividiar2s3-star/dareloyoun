
import pandas as pd

file_path = r'c:\Users\Admin\Desktop\تحليل الايراد\تقرير مجمع جديد2.xlsx'

print("Reading Excel file...")
excel_file = pd.ExcelFile(file_path)
print("Sheet names:", excel_file.sheet_names)

for sheet in excel_file.sheet_names:
    print(f"\n--- Sheet: {sheet} ---")
    df = pd.read_excel(excel_file, sheet_name=sheet)
    print("Shape:", df.shape)
    print("Columns:", df.columns.tolist())
    print(df.head())

