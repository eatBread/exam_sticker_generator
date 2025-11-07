#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
验证嵌套表格填充结果
"""

from docx import Document

output_file = 'doc/test_output.docx'

print("验证嵌套表格填充结果")
print("=" * 60)

doc = Document(output_file)

# 检查第一个表格的第一行
if len(doc.tables) > 0:
    main_table = doc.tables[0]
    first_row = main_table.rows[0]
    
    target_cells = [0, 2, 4, 6]  # 列索引：1、3、5、7
    
    print(f"\n检查第一个表格第一行的嵌套表格:")
    for cell_idx in target_cells:
        if cell_idx < len(first_row.cells):
            cell = first_row.cells[cell_idx]
            if len(cell.tables) > 0:
                nested = cell.tables[0]
                print(f"\n  单元格 {cell_idx + 1}:")
                for row_idx in range(len(nested.rows)):
                    row = nested.rows[row_idx]
                    if len(row.cells) >= 2:
                        label = row.cells[0].text.strip()
                        value = row.cells[1].text.strip()
                        print(f"    {label}: {value}")
            else:
                print(f"\n  单元格 {cell_idx + 1}: 没有嵌套表格")
        else:
            print(f"\n  单元格 {cell_idx + 1}: 不存在")

print("\n" + "=" * 60)

