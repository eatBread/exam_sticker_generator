#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试嵌套表格填充
"""

from exam_info_processor import read_excel_data, fill_nested_table
from docx import Document
import io

# 读取Excel数据
excel_file = 'doc/test.xls'
word_template = 'doc/mod.docx'
output_file = 'doc/output_zhuotie.docx'

print("=" * 60)
print("测试嵌套表格填充功能")
print("=" * 60)

# 1. 读取Excel数据
print(f"\n1. 读取Excel文件: {excel_file}")
excel_data, error = read_excel_data(excel_file)
if error:
    print(f"错误: {error}")
    exit(1)

print(f"成功读取 {len(excel_data)} 条记录")
excel_keys = list(excel_data.keys())
print(f"前4条考号: {excel_keys[:4]}")

# 2. 打开Word文档
print(f"\n2. 处理Word模板: {word_template}")
doc = Document(word_template)

# 3. 找到第一个大表格（表格1）
if len(doc.tables) == 0:
    print("错误: 文档中没有表格")
    exit(1)

main_table = doc.tables[0]
print(f"找到主表格: {len(main_table.rows)} 行, {len(main_table.rows[0].cells)} 列")

# 4. 处理第一行的4个小表格（单元格1、3、5、7）
first_row = main_table.rows[0]
target_cells = [0, 2, 4, 6]  # 列索引：1、3、5、7（从0开始）

updated_count = 0

for idx, cell_idx in enumerate(target_cells):
    if cell_idx >= len(first_row.cells):
        continue
    
    cell = first_row.cells[cell_idx]
    nested_tables = cell.tables
    
    if len(nested_tables) == 0:
        print(f"\n单元格 {cell_idx + 1}: 没有嵌套表格")
        continue
    
    nested_table = nested_tables[0]
    print(f"\n单元格 {cell_idx + 1}: 找到嵌套表格 ({len(nested_table.rows)} 行, {len(nested_table.rows[0].cells)} 列)")
    
    # 获取Excel数据（前4条）
    if idx >= len(excel_keys):
        print(f"  没有更多Excel数据")
        continue
    
    exam_id = excel_keys[idx]
    data = excel_data[exam_id]
    print(f"  填充数据: {exam_id} -> {data}")
    
    # 使用fill_nested_table函数填充（包含垂直对齐设置）
    if fill_nested_table(nested_table, exam_id, data):
        updated_count += 1
        print(f"  ✓ 成功填充")

# 5. 保存文档
print(f"\n3. 保存文档...")
doc.save(output_file)
print(f"输出文件: {output_file}")
print(f"成功填充 {updated_count} 个小表格")

# 6. 验证
print(f"\n4. 验证输出文件:")
doc_check = Document(output_file)
main_table_check = doc_check.tables[0]
first_row_check = main_table_check.rows[0]

for cell_idx in target_cells:
    if cell_idx < len(first_row_check.cells):
        cell = first_row_check.cells[cell_idx]
        if len(cell.tables) > 0:
            nested = cell.tables[0]
            print(f"\n  单元格 {cell_idx + 1}:")
            for row_idx in range(len(nested.rows)):
                row = nested.rows[row_idx]
                if len(row.cells) >= 2:
                    label = row.cells[0].text.strip()
                    value = row.cells[1].text.strip()
                    print(f"    {label}: {value}")

print("\n" + "=" * 60)

