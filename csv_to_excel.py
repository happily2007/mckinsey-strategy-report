import csv
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

# 读取 CSV 数据
csv_path = r'd:\study\file_statistics.csv'
output_path = r'd:\study\文件统计报告.xlsx'

data = []
with open(csv_path, 'r', encoding='utf-8') as f:
    reader = csv.reader(f)
    header = next(reader)
    for row in reader:
        data.append(row)

# 创建工作簿
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "文件类型统计"

# 标题行样式
header_font = Font(name='微软雅黑', bold=True, size=12, color='FFFFFF')
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_alignment = Alignment(horizontal='center', vertical='center')
thin_border = Border(
    left=Side(style='thin', color='000000'),
    right=Side(style='thin', color='000000'),
    top=Side(style='thin', color='000000'),
    bottom=Side(style='thin', color='000000')
)

# 写入表头
ws.append(['排名', header[0], header[1]])
for col in range(1, 4):
    cell = ws.cell(row=1, column=col)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_alignment
    cell.border = thin_border

# 交替行填充
even_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')

# 写入数据
total = 0
for i, row_data in enumerate(data, start=1):
    ext = row_data[0]
    count = int(row_data[1])
    total += count
    ws.append([i, ext if ext else '(无扩展名)', count])
    
    for col in range(1, 4):
        cell = ws.cell(row=i+1, column=col)
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        if i % 2 == 0:
            cell.fill = even_fill

# 添加合计行
ws.append(['', '合计', total])
summary_row = len(data) + 2
for col in range(1, 4):
    cell = ws.cell(row=summary_row, column=col)
    cell.border = thin_border
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal='center', vertical='center')

# 调整列宽
ws.column_dimensions['A'].width = 10
ws.column_dimensions['B'].width = 18
ws.column_dimensions['C'].width = 15

# 冻结首行
ws.freeze_panes = 'A2'

# 保存文件
wb.save(output_path)
print(f"Excel 文件已保存: {output_path}")
print(f"共统计 {len(data)} 种文件类型，总计 {total} 个文件")
