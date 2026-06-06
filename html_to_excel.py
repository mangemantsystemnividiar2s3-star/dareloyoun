
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Data from the HTML file
months = ['يناير', 'فبراير', 'مارس', 'ابريل', 'مايو']
departments = [
    'عمليات',
    'عيادات',
    'فحوصات',
    'معمل',
    'ليزر',
    'اقامة',
    'كافتريا',
    'جفاف',
    'ليزك'
]
client_types = ['مستشفيات', 'خاص', 'تعاقدات']

operations2025 = [
    [336, 336, 264, 542, 547],
    [2370, 2536, 1621, 2512, 2882],
    [581, 683, 402, 654, 705],
    [149, 162, 125, 233, 217],
    [99, 85, 58, 90, 109],
    [95, 99, 69, 139, 100],
    [0, 0, 0, 0, 0],
    [1, 1, 0, 0, 1],
    [80, 31, 39, 103, 49]
]

operations2026 = [
    [531, 395, 297, 499, 378],
    [2615, 2276, 1696, 2869, 2327],
    [740, 579, 393, 781, 565],
    [213, 148, 106, 245, 188],
    [79, 78, 48, 92, 56],
    [61, 37, 20, 62, 47],
    [0, 0, 0, 0, 0],
    [2, 5, 5, 1, 5],
    [95, 48, 46, 44, 63]
]

revenue2025 = [
    [4418640.69, 5263898.48, 3354125.97, 6862487.62, 7536762.67],
    [415608.5, 445424, 272143.5, 469659.5, 519791],
    [430245.25, 519812.6, 281106.35, 475746.35, 529603.6],
    [122285.62, 142733.52, 101656.09, 202800.63, 191557.76],
    [137179, 11588.5, 79662.5, 122715, 162135.5],
    [47072, 93255, 36950, 81654, 59895],
    [29757, 31125, 5880, 34983, 41528],
    [3850, 3850, 0, 0, 3850],
    [355778.48, 135871, 221281.7, 598636.47, 575219.5]
]

revenue2026 = [
    [7379661.17, 5534646.08, 4919750.37, 7537661.51, 5636385.4],
    [502756.5, 425586, 330010, 603465, 457875],
    [556585.4, 438193.3, 295386.85, 608081.4, 462595],
    [155930.8, 92868.55, 80332.8, 171159.62, 159874.85],
    [135951.5, 142600.5, 84801.5, 143521, 86108.5],
    [32725, 20910, 10755, 33310, 24500],
    [34940, 20459, 9970, 48280, 42060],
    [7700, 13800, 14600, 1125, 15905],
    [442228.2, 216096, 311749, 351249.74, 501683]
]

client_type_revenue2025 = [12500000, 8500000, 4200000]
client_type_revenue2026 = [15800000, 9200000, 5100000]

# Create a workbook
wb = Workbook()
wb.remove(wb.active)  # Remove default sheet

# Styles
header_fill = PatternFill(start_color="1e293b", end_color="1e293b", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF", size=11)
cell_alignment = Alignment(horizontal="center", vertical="center")
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 1. Sheet: الملخص الكلّي
ws = wb.create_sheet("الملخص الكلّي")

total_ops2025 = sum(sum(dept) for dept in operations2025)
total_ops2026 = sum(sum(dept) for dept in operations2026)
total_rev2025 = sum(sum(dept) for dept in revenue2025)
total_rev2026 = sum(sum(dept) for dept in revenue2026)

summary_data = [
    ['المؤشر', '2025', '2026'],
    ['إجمالي العمليات', total_ops2025, total_ops2026],
    ['إجمالي الإيرادات (ج.م)', total_rev2025, total_rev2026],
    ['النمو في العمليات (%)', '-', ((total_ops2026 - total_ops2025) / total_ops2025 * 100)],
    ['النمو في الإيرادات (%)', '-', ((total_rev2026 - total_rev2025) / total_rev2025 * 100)],
    ['متوسط المبلغ للعملية (ج.م)', total_rev2025 / total_ops2025, total_rev2026 / total_ops2026]
]

for row_idx, row in enumerate(summary_data, 1):
    for col_idx, cell_val in enumerate(row, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
        if row_idx == 1:
            cell.fill = header_fill
            cell.font = header_font
        cell.alignment = cell_alignment
        cell.border = border

# 2. Sheet: العمليات الشهرية
ws = wb.create_sheet("العمليات الشهرية")
monthly_ops2025 = [sum(dept[i] for dept in operations2025) for i in range(5)]
monthly_ops2026 = [sum(dept[i] for dept in operations2026) for i in range(5)]
monthly_rev2025 = [sum(dept[i] for dept in revenue2025) for i in range(5)]
monthly_rev2026 = [sum(dept[i] for dept in revenue2026) for i in range(5)]

monthly_data = [
    ['الشهر', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)']
]
for i in range(5):
    monthly_data.append([
        months[i],
        monthly_ops2025[i],
        monthly_rev2025[i],
        monthly_ops2026[i],
        monthly_rev2026[i]
    ])

for row_idx, row in enumerate(monthly_data, 1):
    for col_idx, cell_val in enumerate(row, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
        if row_idx == 1:
            cell.fill = header_fill
            cell.font = header_font
        cell.alignment = cell_alignment
        cell.border = border

# 3. Sheet: العمليات حسب القسم
ws = wb.create_sheet("التحليل حسب القسم")

dept_ops2025 = [sum(dept) for dept in operations2025]
dept_ops2026 = [sum(dept) for dept in operations2026]
dept_rev2025 = [sum(dept) for dept in revenue2025]
dept_rev2026 = [sum(dept) for dept in revenue2026]

dept_data = [
    ['القسم', 'العمليات 2025', 'الإيرادات 2025 (ج.م)', 'العمليات 2026', 'الإيرادات 2026 (ج.م)']
]
for i in range(len(departments)):
    dept_data.append([
        departments[i],
        dept_ops2025[i],
        dept_rev2025[i],
        dept_ops2026[i],
        dept_rev2026[i]
    ])

for row_idx, row in enumerate(dept_data, 1):
    for col_idx, cell_val in enumerate(row, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
        if row_idx == 1:
            cell.fill = header_fill
            cell.font = header_font
        cell.alignment = cell_alignment
        cell.border = border

# 4. Sheet: الجهات التعامل
ws = wb.create_sheet("الجهات التعامل")

client_data = [
    ['نوع الجهة', 'الإيرادات 2025 (ج.م)', 'الإيرادات 2026 (ج.م)']
]
for i in range(len(client_types)):
    client_data.append([
        client_types[i],
        client_type_revenue2025[i],
        client_type_revenue2026[i]
    ])

for row_idx, row in enumerate(client_data, 1):
    for col_idx, cell_val in enumerate(row, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=cell_val)
        if row_idx == 1:
            cell.fill = header_fill
            cell.font = header_font
        cell.alignment = cell_alignment
        cell.border = border

# 5. Sheet: جدول تفصيلي كامل
ws = wb.create_sheet("جدول تفصيلي كامل")

# Create multi-level header
ws.merge_cells('A1:A2')
ws['A1'] = 'الخدمة'
ws['A1'].fill = header_fill
ws['A1'].font = header_font
ws['A1'].alignment = cell_alignment
ws['A1'].border = border

current_col = 2
for year in ['2025', '2026']:
    for month in months:
        ws.merge_cells(start_row=1, start_column=current_col, end_row=1, end_column=current_col+1)
        ws.cell(row=1, column=current_col, value=f'{month} {year}')
        ws.cell(row=1, column=current_col).fill = header_fill
        ws.cell(row=1, column=current_col).font = header_font
        ws.cell(row=1, column=current_col).alignment = cell_alignment
        ws.cell(row=1, column=current_col).border = border
        
        ws.cell(row=2, column=current_col, value='العمليات')
        ws.cell(row=2, column=current_col).fill = header_fill
        ws.cell(row=2, column=current_col).font = header_font
        ws.cell(row=2, column=current_col).alignment = cell_alignment
        ws.cell(row=2, column=current_col).border = border
        
        ws.cell(row=2, column=current_col+1, value='الإيرادات')
        ws.cell(row=2, column=current_col+1).fill = header_fill
        ws.cell(row=2, column=current_col+1).font = header_font
        ws.cell(row=2, column=current_col+1).alignment = cell_alignment
        ws.cell(row=2, column=current_col+1).border = border
        
        current_col += 2

# Fill department data
row_idx = 3
for dept_idx, dept in enumerate(departments):
    ws.cell(row=row_idx, column=1, value=dept)
    ws.cell(row=row_idx, column=1).alignment = cell_alignment
    ws.cell(row=row_idx, column=1).border = border
    
    current_col = 2
    # 2025 data
    for month_idx in range(5):
        ws.cell(row=row_idx, column=current_col, value=operations2025[dept_idx][month_idx])
        ws.cell(row=row_idx, column=current_col).alignment = cell_alignment
        ws.cell(row=row_idx, column=current_col).border = border
        
        ws.cell(row=row_idx, column=current_col+1, value=revenue2025[dept_idx][month_idx])
        ws.cell(row=row_idx, column=current_col+1).alignment = cell_alignment
        ws.cell(row=row_idx, column=current_col+1).border = border
        current_col += 2
    # 2026 data
    for month_idx in range(5):
        ws.cell(row=row_idx, column=current_col, value=operations2026[dept_idx][month_idx])
        ws.cell(row=row_idx, column=current_col).alignment = cell_alignment
        ws.cell(row=row_idx, column=current_col).border = border
        
        ws.cell(row=row_idx, column=current_col+1, value=revenue2026[dept_idx][month_idx])
        ws.cell(row=row_idx, column=current_col+1).alignment = cell_alignment
        ws.cell(row=row_idx, column=current_col+1).border = border
        current_col += 2
    row_idx += 1

# Fill totals row
ws.cell(row=row_idx, column=1, value='الإجمالي')
ws.cell(row=row_idx, column=1).font = Font(bold=True)
ws.cell(row=row_idx, column=1).fill = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
ws.cell(row=row_idx, column=1).font = Font(bold=True, color="FFFFFF")
ws.cell(row=row_idx, column=1).alignment = cell_alignment
ws.cell(row=row_idx, column=1).border = border

current_col = 2
# 2025 totals
for month_idx in range(5):
    total_ops = sum(dept[month_idx] for dept in operations2025)
    total_rev = sum(dept[month_idx] for dept in revenue2025)
    
    ws.cell(row=row_idx, column=current_col, value=total_ops)
    ws.cell(row=row_idx, column=current_col).font = Font(bold=True)
    ws.cell(row=row_idx, column=current_col).fill = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
    ws.cell(row=row_idx, column=current_col).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=row_idx, column=current_col).alignment = cell_alignment
    ws.cell(row=row_idx, column=current_col).border = border
    
    ws.cell(row=row_idx, column=current_col+1, value=total_rev)
    ws.cell(row=row_idx, column=current_col+1).font = Font(bold=True)
    ws.cell(row=row_idx, column=current_col+1).fill = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
    ws.cell(row=row_idx, column=current_col+1).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=row_idx, column=current_col+1).alignment = cell_alignment
    ws.cell(row=row_idx, column=current_col+1).border = border
    current_col += 2
# 2026 totals
for month_idx in range(5):
    total_ops = sum(dept[month_idx] for dept in operations2026)
    total_rev = sum(dept[month_idx] for dept in revenue2026)
    
    ws.cell(row=row_idx, column=current_col, value=total_ops)
    ws.cell(row=row_idx, column=current_col).font = Font(bold=True)
    ws.cell(row=row_idx, column=current_col).fill = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
    ws.cell(row=row_idx, column=current_col).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=row_idx, column=current_col).alignment = cell_alignment
    ws.cell(row=row_idx, column=current_col).border = border
    
    ws.cell(row=row_idx, column=current_col+1, value=total_rev)
    ws.cell(row=row_idx, column=current_col+1).font = Font(bold=True)
    ws.cell(row=row_idx, column=current_col+1).fill = PatternFill(start_color="0f172a", end_color="0f172a", fill_type="solid")
    ws.cell(row=row_idx, column=current_col+1).font = Font(bold=True, color="FFFFFF")
    ws.cell(row=row_idx, column=current_col+1).alignment = cell_alignment
    ws.cell(row=row_idx, column=current_col+1).border = border
    current_col += 2

# Auto-fit columns
for sheet in wb.worksheets:
    for column in sheet.columns:
        max_length = 0
        column = [cell for cell in column]
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2) * 2
        sheet.column_dimensions[column[0].column_letter].width = adjusted_width

# Save the workbook
file_path = r'c:\Users\Admin\Desktop\تقرير تحليل ايراد\جديد\dashboard_complete.xlsx'
wb.save(file_path)
print(f"Excel file created successfully at {file_path}")
