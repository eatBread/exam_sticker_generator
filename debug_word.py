#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调试Word文档结构
"""

from docx import Document
import sys

def debug_word_structure(word_path):
    """调试Word文档的表格结构"""
    doc = Document(word_path)
    
    print(f"文档中有 {len(doc.tables)} 个表格\n")
    print("=" * 60)
    
    for table_idx, table in enumerate(doc.tables):
        print(f"\n表格 {table_idx + 1}:")
        print(f"  行数: {len(table.rows)}")
        if len(table.rows) > 0:
            print(f"  列数: {len(table.rows[0].cells)}")
        
        # 打印所有行的内容
        for row_idx in range(len(table.rows)):
            row = table.rows[row_idx]
            print(f"\n  第 {row_idx + 1} 行:")
            for col_idx, cell in enumerate(row.cells):
                # 获取单元格的所有文本（包括段落）
                cell_text = cell.text.strip()
                # 获取段落数量
                para_count = len(cell.paragraphs)
                # 获取所有段落的文本
                all_text = ' | '.join([p.text.strip() for p in cell.paragraphs if p.text.strip()])
                
                if cell_text or all_text:
                    print(f"    列 {col_idx + 1}: '{cell_text}' (段落数: {para_count})")
                    if all_text and all_text != cell_text:
                        print(f"              段落内容: '{all_text}'")
                else:
                    # 检查是否有运行文本
                    runs_text = ' | '.join([r.text.strip() for r in cell.paragraphs[0].runs if r.text.strip()])
                    if runs_text:
                        print(f"    列 {col_idx + 1}: 运行文本 '{runs_text}'")
                    else:
                        print(f"    列 {col_idx + 1}: (空)")
        
        print("-" * 60)

if __name__ == '__main__':
    word_file = 'doc/华颖（桌贴）docx.docx'
    if len(sys.argv) > 1:
        word_file = sys.argv[1]
    
    print(f"正在分析: {word_file}\n")
    debug_word_structure(word_file)

