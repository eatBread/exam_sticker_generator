#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试填充功能
"""

from exam_info_processor import read_excel_data, update_word_document
import os

# 测试文件
excel_file = 'doc/test.xls'
word_template = 'doc/mod.docx'
output_file = 'doc/test_output.docx'

print("=" * 60)
print("测试考场信息填充功能")
print("=" * 60)

# 1. 读取Excel数据
print(f"\n1. 读取Excel文件: {excel_file}")
excel_data, error = read_excel_data(excel_file)
if error:
    print(f"错误: {error}")
    exit(1)

print(f"成功读取 {len(excel_data)} 条记录")
print(f"前3条记录:")
for i, (key, value) in enumerate(list(excel_data.items())[:3]):
    print(f"  {key}: {value}")

# 2. 处理Word文档
print(f"\n2. 处理Word模板: {word_template}")
success, result, output_stream = update_word_document(
    word_template,
    excel_data,
    output_stream=None
)

if success:
    print(f"处理成功！")
    print(f"更新统计: {result}")
    
    # 保存到文件
    with open(output_file, 'wb') as f:
        f.write(output_stream.read())
    print(f"\n输出文件已保存: {output_file}")
    
    # 验证输出文件
    from docx import Document
    doc = Document(output_file)
    print(f"\n验证输出文件:")
    print(f"  表格数量: {len(doc.tables)}")
    
    # 检查第一个表格的前几行
    if len(doc.tables) > 0:
        table = doc.tables[0]
        print(f"  第一个表格: {len(table.rows)} 行, {len(table.rows[0].cells) if table.rows else 0} 列")
        print(f"  前3行内容:")
        for row_idx in range(min(3, len(table.rows))):
            row = table.rows[row_idx]
            row_text = []
            for cell in row.cells:
                cell_text = cell.text.strip()
                row_text.append(cell_text if cell_text else "(空)")
            print(f"    第{row_idx+1}行: {' | '.join(row_text)}")
else:
    print(f"处理失败: {result}")

print("\n" + "=" * 60)

