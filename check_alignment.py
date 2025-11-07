#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
检查单元格垂直对齐设置
"""

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL

output_file = 'doc/test_nested_output.docx'

print("检查单元格垂直对齐设置")
print("=" * 60)

doc = Document(output_file)

# 检查第一个表格的第一行第一个嵌套表格
if len(doc.tables) > 0:
    main_table = doc.tables[0]
    first_row = main_table.rows[0]
    
    if len(first_row.cells) > 0:
        cell = first_row.cells[0]
        if len(cell.tables) > 0:
            nested_table = cell.tables[0]
            print(f"\n嵌套表格: {len(nested_table.rows)} 行, {len(nested_table.rows[0].cells)} 列")
            
            # 检查第二列（数据列）的垂直对齐
            for row_idx in range(len(nested_table.rows)):
                row = nested_table.rows[row_idx]
                if len(row.cells) >= 2:
                    data_cell = row.cells[1]
                    label = row.cells[0].text.strip()
                    value = data_cell.text.strip()
                    alignment = data_cell.vertical_alignment
                    
                    alignment_str = "CENTER" if alignment == WD_ALIGN_VERTICAL.CENTER else (
                        "TOP" if alignment == WD_ALIGN_VERTICAL.TOP else (
                        "BOTTOM" if alignment == WD_ALIGN_VERTICAL.BOTTOM else "None"
                    ))
                    
                    print(f"  {label}: '{value}' - 垂直对齐: {alignment_str}")

print("\n" + "=" * 60)

