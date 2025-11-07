#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
使用考场安排表-八年级.xls填充mod.docx
"""

from exam_info_processor import read_excel_data, update_word_document

# 文件路径
excel_file = 'doc/考场安排表-八年级.xls'
word_template = 'doc/mod.docx'
output_file = 'doc/output_zhuotie.docx'

print("=" * 60)
print("使用考场安排表-八年级.xls填充mod.docx")
print("=" * 60)

# 1. 读取Excel数据
print(f"\n1. 读取Excel文件: {excel_file}")
excel_data, error = read_excel_data(excel_file)
if error:
    print(f"错误: {error}")
    exit(1)

print(f"成功读取 {len(excel_data)} 条记录")
print(f"前5条考号: {list(excel_data.keys())[:5]}")

# 2. 处理Word文档
print(f"\n2. 处理Word模板: {word_template}")
success, result, output_stream = update_word_document(
    word_template,
    excel_data,
    output_stream=None
)

if success:
    print(f"\n处理成功！")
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
    
    # 检查第一个表格第一行的嵌套表格
    if len(doc.tables) > 0:
        main_table = doc.tables[0]
        first_row = main_table.rows[0]
        target_cells = [0, 2, 4, 6]  # 列索引：1、3、5、7
        
        print(f"\n  第一个表格第一行的嵌套表格:")
        for cell_idx in target_cells:
            if cell_idx < len(first_row.cells):
                cell = first_row.cells[cell_idx]
                if len(cell.tables) > 0:
                    nested = cell.tables[0]
                    print(f"\n    单元格 {cell_idx + 1}:")
                    for row_idx in range(min(4, len(nested.rows))):
                        row = nested.rows[row_idx]
                        if len(row.cells) >= 2:
                            label = row.cells[0].text.strip()
                            value = row.cells[1].text.strip()
                            print(f"      {label}: {value}")
else:
    print(f"\n处理失败: {result}")

print("\n" + "=" * 60)

