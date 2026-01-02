import openpyxl
from openpyxl.utils import get_column_letter
from collections import defaultdict
from copy import copy, deepcopy
import tkinter as tk
from tkinter import filedialog
import os
import sys

# 获取当前执行文件的目录（如果是EXE，则为EXE所在目录；如果是脚本，则为脚本目录）
if getattr(sys, 'frozen', False):
    exe_dir = os.path.dirname(sys.executable)
else:
    exe_dir = os.path.dirname(os.path.abspath(__file__))

# 创建 'rename' 子文件夹（如果不存在）
rename_dir = os.path.join(exe_dir, 'rename')
os.makedirs(rename_dir, exist_ok=True)

# 让用户选择输入文件
root = tk.Tk()
root.withdraw()  # 隐藏主窗口
input_file = filedialog.askopenfilename(
    title="Select Input Excel File",
    filetypes=[("Excel files", "*.xlsx *.xls")]
)

if not input_file:
    print("No file selected. Exiting.")
    exit()

# 加载原工作簿
wb = openpyxl.load_workbook(input_file, data_only=False)

# 获取所有原 sheet names
original_sheet_names = wb.sheetnames

# 收集所有唯一的 Site ID 和它们出现的 sheet 和行 (包括行号以复制样式)
site_data = defaultdict(lambda: defaultdict(list))

for sheet_name in original_sheet_names:
    ws = wb[sheet_name]
    # 数据行从第3行开始 (1-based index)
    for row_idx in range(3, ws.max_row + 1):
        site_id_cell = ws.cell(row=row_idx, column=1)  # A 列
        site_id = site_id_cell.value
        if site_id and site_id != '#N/A':  # 忽略空值和无效值如 '#N/A'
            site_data[site_id][sheet_name].append(row_idx)

# 现在，为每个 Site ID 创建一个新 Excel 文件
for site_id, sheet_dict in site_data.items():
    output_file = os.path.join(rename_dir, f'{site_id}.xlsx')  # 输出到 'rename' 子文件夹
    new_wb = openpyxl.Workbook()
    
    for sheet_name in original_sheet_names:
        original_ws = wb[sheet_name]
        new_ws = new_wb.create_sheet(title=sheet_name)
        
        # 复制标题行：前两行，包括样式
        for row_idx in range(1, 3):
            for col_idx in range(1, original_ws.max_column + 1):
                source_cell = original_ws.cell(row=row_idx, column=col_idx)
                target_cell = new_ws.cell(row=row_idx, column=col_idx)
                target_cell.value = source_cell.value
                if source_cell.has_style:
                    target_cell.font = copy(source_cell.font)
                    target_cell.border = copy(source_cell.border)
                    target_cell.fill = copy(source_cell.fill)
                    target_cell.number_format = source_cell.number_format
                    target_cell.protection = copy(source_cell.protection)
                    target_cell.alignment = copy(source_cell.alignment)
        
        # 复制标题行的合并单元格（包括可能跨越多列的第一行）
        for merged in sorted(original_ws.merged_cells.ranges):
            if merged.min_row <= 2 and merged.max_row <= 2:
                new_ws.merge_cells(str(merged))
        
        # 复制条件格式规则（以保留可能的填充色规则）
        new_ws.conditional_formatting = deepcopy(original_ws.conditional_formatting)
        
        # 复制数据行，包括样式和合并单元格
        target_row = 3  # 从第3行开始添加数据
        if sheet_name in sheet_dict:
            row_indices = sheet_dict[sheet_name]
            for orig_row_idx in row_indices:
                for col_idx in range(1, original_ws.max_column + 1):
                    source_cell = original_ws.cell(row=orig_row_idx, column=col_idx)
                    target_cell = new_ws.cell(row=target_row, column=col_idx)
                    target_cell.value = source_cell.value
                    if source_cell.has_style:
                        target_cell.font = copy(source_cell.font)
                        target_cell.border = copy(source_cell.border)
                        target_cell.fill = copy(source_cell.fill)
                        target_cell.number_format = source_cell.number_format
                        target_cell.protection = copy(source_cell.protection)
                        target_cell.alignment = copy(source_cell.alignment)
                
                # 复制数据行的合并单元格（如果有）
                for merged in sorted(original_ws.merged_cells.ranges):
                    if merged.min_row == orig_row_idx and merged.max_row == orig_row_idx:
                        # 调整行号到 target_row
                        new_min_row = target_row
                        new_max_row = target_row
                        new_min_col = merged.min_col
                        new_max_col = merged.max_col
                        new_range = f"{get_column_letter(new_min_col)}{new_min_row}:{get_column_letter(new_max_col)}{new_max_row}"
                        new_ws.merge_cells(new_range)
                
                target_row += 1
        
        # 复制列宽
        for col_idx in range(1, original_ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            if col_letter in original_ws.column_dimensions:
                new_ws.column_dimensions[col_letter].width = original_ws.column_dimensions[col_letter].width
        
        # 复制行高（针对所有行，包括标题和数据）
        for row_idx in range(1, 3 + 1):  # 至少复制标题行高
            if row_idx in original_ws.row_dimensions:
                new_ws.row_dimensions[row_idx].height = original_ws.row_dimensions[row_idx].height
        # 对于数据行，如果有，复制原行高到新位置
        target_row = 3
        if sheet_name in sheet_dict:
            for orig_row_idx in row_indices:
                if orig_row_idx in original_ws.row_dimensions:
                    new_ws.row_dimensions[target_row].height = original_ws.row_dimensions[orig_row_idx].height
                target_row += 1
    
    # 移除默认的 'Sheet'
    if 'Sheet' in new_wb.sheetnames:
        del new_wb['Sheet']
    
    new_wb.save(output_file)
    print(f'Created file: {output_file}')