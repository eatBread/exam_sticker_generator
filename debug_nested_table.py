#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调试嵌套表格结构
"""

from docx import Document

def debug_nested_tables(word_path):
    """调试Word文档中的嵌套表格结构"""
    doc = Document(word_path)
    
    print(f"文档中有 {len(doc.tables)} 个表格\n")
    print("=" * 80)
    
    # 检查每个表格
    for table_idx, table in enumerate(doc.tables):
        print(f"\n表格 {table_idx + 1}:")
        print(f"  行数: {len(table.rows)}")
        if len(table.rows) > 0:
            print(f"  列数: {len(table.rows[0].cells)}")
        
        # 检查第一行
        if len(table.rows) > 0:
            first_row = table.rows[0]
            print(f"\n  第一行 ({len(first_row.cells)} 个单元格):")
            
            for cell_idx, cell in enumerate(first_row.cells):
                cell_text = cell.text.strip()
                # 检查单元格内是否有嵌套表格
                nested_tables = cell.tables
                print(f"\n    单元格 {cell_idx + 1} (列 {cell_idx + 1}):")
                print(f"      文本内容: '{cell_text}'")
                print(f"      嵌套表格数: {len(nested_tables)}")
                
                # 如果有嵌套表格，查看其结构
                for nested_idx, nested_table in enumerate(nested_tables):
                    print(f"\n      嵌套表格 {nested_idx + 1}:")
                    print(f"        行数: {len(nested_table.rows)}")
                    if len(nested_table.rows) > 0:
                        print(f"        列数: {len(nested_table.rows[0].cells)}")
                    
                    # 打印嵌套表格的内容
                    for row_idx in range(len(nested_table.rows)):
                        row = nested_table.rows[row_idx]
                        row_data = []
                        for col_idx, nested_cell in enumerate(row.cells):
                            nested_text = nested_cell.text.strip()
                            row_data.append(f"列{col_idx+1}:'{nested_text}'")
                        print(f"        第{row_idx+1}行: {' | '.join(row_data)}")
        
        print("-" * 80)

if __name__ == '__main__':
    word_file = 'doc/mod.docx'
    debug_nested_tables(word_file)

