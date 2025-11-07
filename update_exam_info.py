#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
将Excel中的考场信息更新到Word文档中
"""

import pandas as pd
from docx import Document
from docx.shared import Pt
import os
import sys

def read_excel_data(excel_path):
    """
    读取Excel文件中的考场信息
    返回一个字典，key为考号，value为包含姓名、班级、考场号、座位号的字典
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(excel_path)
        
        # 打印列名以便调试
        print(f"Excel列名: {df.columns.tolist()}")
        
        # 尝试匹配列名（支持不同的列名变体）
        exam_id_col = None
        name_col = None
        class_col = None
        room_col = None
        seat_col = None
        
        for col in df.columns:
            col_lower = str(col).lower()
            if '考号' in col or 'exam' in col_lower or 'id' in col_lower:
                exam_id_col = col
            elif '姓名' in col or 'name' in col_lower:
                name_col = col
            elif '班级' in col or 'class' in col_lower:
                class_col = col
            elif '考场' in col or 'room' in col_lower:
                room_col = col
            elif '座位' in col or 'seat' in col_lower:
                seat_col = col
        
        if not exam_id_col:
            raise ValueError("找不到考号列，请检查Excel文件")
        if not name_col:
            raise ValueError("找不到姓名列，请检查Excel文件")
        if not room_col:
            raise ValueError("找不到考场号列，请检查Excel文件")
        if not seat_col:
            raise ValueError("找不到座位号列，请检查Excel文件")
        
        # 构建字典
        data_dict = {}
        for _, row in df.iterrows():
            exam_id = str(row[exam_id_col]).strip()
            if exam_id and exam_id != 'nan':
                data_dict[exam_id] = {
                    'name': str(row[name_col]).strip() if pd.notna(row[name_col]) else '',
                    'class': str(row[class_col]).strip() if class_col and pd.notna(row[class_col]) else '',
                    'room': str(row[room_col]).strip() if pd.notna(row[room_col]) else '',
                    'seat': str(row[seat_col]).strip() if pd.notna(row[seat_col]) else ''
                }
        
        print(f"成功读取 {len(data_dict)} 条记录")
        return data_dict
    
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        raise

def find_column_indices(header_row):
    """
    根据表头行找到各列的索引
    返回一个字典，包含：exam_id_idx, name_idx, room_idx, seat_idx
    """
    indices = {
        'exam_id_idx': None,
        'name_idx': None,
        'room_idx': None,
        'seat_idx': None
    }
    
    for idx, cell in enumerate(header_row.cells):
        cell_text = cell.text.strip()
        if '考号' in cell_text:
            indices['exam_id_idx'] = idx
        elif '姓名' in cell_text:
            indices['name_idx'] = idx
        elif '考场' in cell_text:
            indices['room_idx'] = idx
        elif '座位' in cell_text:
            indices['seat_idx'] = idx
    
    return indices

def update_word_document(word_path, excel_data, output_path=None):
    """
    更新Word文档中的表格信息
    """
    try:
        # 打开Word文档
        doc = Document(word_path)
        
        updated_count = 0
        not_found_count = 0
        total_tables = len(doc.tables)
        
        print(f"找到 {total_tables} 个表格")
        
        # 遍历所有表格
        for table_idx, table in enumerate(doc.tables):
            if len(table.rows) == 0:
                continue
            
            # 尝试识别表头（通常是第一行）
            header_row = table.rows[0]
            column_indices = find_column_indices(header_row)
            
            # 如果第一行不是表头，尝试通过内容判断
            if column_indices['exam_id_idx'] is None:
                # 检查第一行是否包含表头关键词
                first_row_text = ' '.join([cell.text.strip() for cell in header_row.cells])
                if '考号' not in first_row_text and '姓名' not in first_row_text:
                    # 第一行可能是数据，尝试从数据中推断列位置
                    # 假设标准顺序：考号、姓名、考场、座位
                    if len(header_row.cells) >= 4:
                        column_indices = {
                            'exam_id_idx': 0,
                            'name_idx': 1,
                            'room_idx': 2,
                            'seat_idx': 3
                        }
                    else:
                        print(f"警告: 表格 {table_idx + 1} 无法识别列结构，跳过")
                        continue
                else:
                    # 重新查找（可能表头格式不同）
                    column_indices = find_column_indices(header_row)
            
            # 验证必要的列是否存在
            if column_indices['exam_id_idx'] is None:
                print(f"警告: 表格 {table_idx + 1} 找不到考号列，跳过")
                continue
            
            print(f"表格 {table_idx + 1} 列结构: 考号={column_indices['exam_id_idx']}, "
                  f"姓名={column_indices['name_idx']}, 考场={column_indices['room_idx']}, "
                  f"座位={column_indices['seat_idx']}")
            
            # 遍历数据行（跳过表头）
            start_row = 1 if column_indices['name_idx'] is not None else 0
            
            for row_idx in range(start_row, len(table.rows)):
                row = table.rows[row_idx]
                cells = row.cells
                
                # 获取考号
                if column_indices['exam_id_idx'] < len(cells):
                    exam_id = cells[column_indices['exam_id_idx']].text.strip()
                    
                    # 尝试匹配考号（支持部分匹配）
                    matched_data = None
                    matched_id = None
                    
                    # 精确匹配
                    if exam_id in excel_data:
                        matched_data = excel_data[exam_id]
                        matched_id = exam_id
                    else:
                        # 尝试模糊匹配（去除空格、特殊字符等）
                        exam_id_clean = exam_id.replace(' ', '').replace('-', '').replace('_', '')
                        for key in excel_data.keys():
                            key_clean = key.replace(' ', '').replace('-', '').replace('_', '')
                            if exam_id_clean == key_clean:
                                matched_data = excel_data[key]
                                matched_id = key
                                break
                    
                    # 如果找到匹配的数据，更新表格
                    if matched_data:
                        # 更新姓名
                        if column_indices['name_idx'] is not None and column_indices['name_idx'] < len(cells):
                            # 清空单元格并设置新文本
                            cell = cells[column_indices['name_idx']]
                            cell.text = matched_data['name']
                        
                        # 更新考场
                        if column_indices['room_idx'] is not None and column_indices['room_idx'] < len(cells):
                            cell = cells[column_indices['room_idx']]
                            cell.text = matched_data['room']
                        
                        # 更新座位
                        if column_indices['seat_idx'] is not None and column_indices['seat_idx'] < len(cells):
                            cell = cells[column_indices['seat_idx']]
                            cell.text = matched_data['seat']
                        
                        updated_count += 1
                    elif exam_id and exam_id != '':
                        not_found_count += 1
                        if not_found_count <= 5:  # 只显示前5个警告
                            print(f"警告: 考号 '{exam_id}' 在Excel中未找到匹配")
        
        # 如果更新了数据，保存文档
        if output_path is None:
            output_path = word_path.replace('.docx', '_updated.docx')
        
        doc.save(output_path)
        print(f"\n更新完成！")
        print(f"成功更新: {updated_count} 条记录")
        if not_found_count > 0:
            print(f"未找到匹配: {not_found_count} 条记录")
        print(f"输出文件: {output_path}")
        
        return output_path
    
    except Exception as e:
        print(f"更新Word文档时出错: {e}")
        import traceback
        traceback.print_exc()
        raise

def main():
    # 设置文件路径
    doc_folder = "doc"
    word_file = os.path.join(doc_folder, "华颖（桌贴）docx.docx")
    
    # 让用户选择Excel文件
    excel_files = [
        os.path.join(doc_folder, "考场安排表-七年级.xls"),
        os.path.join(doc_folder, "考场安排表-八年级.xls")
    ]
    
    print("请选择要使用的Excel文件:")
    for i, f in enumerate(excel_files, 1):
        print(f"{i}. {os.path.basename(f)}")
    
    choice = input("请输入序号 (1 或 2): ").strip()
    
    try:
        excel_index = int(choice) - 1
        if excel_index < 0 or excel_index >= len(excel_files):
            raise ValueError("无效的选择")
        excel_file = excel_files[excel_index]
    except (ValueError, IndexError):
        print("无效的选择，使用第一个文件")
        excel_file = excel_files[0]
    
    # 检查文件是否存在
    if not os.path.exists(word_file):
        print(f"错误: Word文件不存在: {word_file}")
        return
    
    if not os.path.exists(excel_file):
        print(f"错误: Excel文件不存在: {excel_file}")
        return
    
    # 读取Excel数据
    print(f"\n正在读取Excel文件: {excel_file}")
    excel_data = read_excel_data(excel_file)
    
    # 更新Word文档
    print(f"\n正在更新Word文档: {word_file}")
    output_file = update_word_document(word_file, excel_data)
    
    print(f"\n完成！输出文件: {output_file}")

if __name__ == "__main__":
    main()

