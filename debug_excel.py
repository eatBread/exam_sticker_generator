#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调试Excel文件结构
"""

import pandas as pd
import sys

def debug_excel_structure(excel_path):
    """调试Excel文件结构"""
    df = pd.read_excel(excel_path)
    
    print(f"Excel文件: {excel_path}")
    print(f"总行数: {len(df)}")
    print(f"列名: {df.columns.tolist()}\n")
    print("前5行数据:")
    print(df.head().to_string())
    print("\n" + "=" * 60)

if __name__ == '__main__':
    excel_file = 'doc/考场安排表-七年级.xls'
    if len(sys.argv) > 1:
        excel_file = sys.argv[1]
    
    debug_excel_structure(excel_file)

