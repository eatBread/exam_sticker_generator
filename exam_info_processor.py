#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
考场信息处理核心模块
"""

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
import os
import io


def read_excel_data(excel_file):
    """
    读取Excel文件中的考场信息
    参数: excel_file - 文件对象或文件路径
    返回: 字典，key为考号，value为包含姓名、班级、考场号、座位号的字典
    """
    try:
        # 如果是文件对象，需要保存到临时位置或直接读取
        if hasattr(excel_file, 'read'):
            # 是文件对象，需要保存到临时位置
            import tempfile
            # 获取文件扩展名
            filename = getattr(excel_file, 'filename', '')
            suffix = '.xlsx' if filename.lower().endswith('.xlsx') else '.xls'
            
            # 重置文件指针
            excel_file.seek(0)
            
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                tmp.write(excel_file.read())
                tmp_path = tmp.name
            
            df = pd.read_excel(tmp_path)
            os.unlink(tmp_path)  # 删除临时文件
        else:
            # 是文件路径
            df = pd.read_excel(excel_file)
        
        # 尝试匹配列名（支持不同的列名变体）
        exam_id_col = None
        name_col = None
        class_col = None
        room_col = None
        seat_col = None
        
        for col in df.columns:
            col_str = str(col)
            
            # 考号列匹配：包含"考号"
            if exam_id_col is None and '考号' in col_str:
                exam_id_col = col
            # 姓名列匹配：包含"姓名"
            elif name_col is None and '姓名' in col_str:
                name_col = col
            # 班级列匹配（可选）
            elif class_col is None and '班级' in col_str:
                class_col = col
            # 考场列匹配：包含"考场"或"试室"
            elif room_col is None and ('考场' in col_str or '试室' in col_str):
                room_col = col
            # 座位列匹配：包含"座位"
            elif seat_col is None and '座位' in col_str:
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
        
        return data_dict, None
    
    except Exception as e:
        return None, str(e)


def find_column_indices(header_row, table=None, row_idx=0):
    """
    根据表头行找到各列的索引
    如果表头为空，尝试从表格结构推断
    返回一个字典，包含：exam_id_idx, name_idx, room_idx, seat_idx
    """
    indices = {
        'exam_id_idx': None,
        'name_idx': None,
        'room_idx': None,
        'seat_idx': None
    }
    
    # 首先尝试从表头文本识别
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
    
    # 如果表头为空，尝试从表格结构推断
    # 常见的布局可能是：考号、姓名、考场、座位（顺序可能不同）
    if indices['exam_id_idx'] is None and table is not None:
        # 检查表格是否有数据行可以推断
        # 或者根据列数推断常见布局
        num_cols = len(header_row.cells)
        
        # 如果表格有4列或更多，尝试常见布局
        if num_cols >= 4:
            # 尝试多种常见布局模式
            # 模式1: 考号(0), 姓名(1), 考场(2), 座位(3)
            # 模式2: 考号(0), 姓名(1), 座位(2), 考场(3)
            # 模式3: 姓名(0), 考号(1), 考场(2), 座位(3)
            
            # 检查是否有数据行可以帮助推断
            if len(table.rows) > row_idx + 1:
                # 检查第二行是否有数据
                data_row = table.rows[row_idx + 1]
                # 如果第二行有数据，可以根据数据特征推断
                # 考号通常是数字，姓名是中文，考场可能是数字或文字，座位是数字
                pass
            
            # 默认使用模式1（最常见的布局）
            indices = {
                'exam_id_idx': 0,
                'name_idx': 1,
                'room_idx': 2,
                'seat_idx': 3
            }
    
    return indices


def fill_nested_table(nested_table, exam_id, data):
    """
    填充嵌套表格
    参数:
        nested_table: 嵌套的小表格对象
        exam_id: 考号
        data: 包含姓名、考场、座位的数据字典
    返回:
        是否成功填充
    """
    try:
        # 嵌套表格结构：第一列是标签，第二列是数据
        # 第1行：考号，第2行：姓名，第3行：考场，第4行：座位
        if len(nested_table.rows) < 4:
            return False
        
        # 填充考号（第1行，第2列）
        if len(nested_table.rows[0].cells) >= 2:
            cell = nested_table.rows[0].cells[1]
            cell.text = str(exam_id)
            # 设置垂直居中对齐
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        # 填充姓名（第2行，第2列）
        if len(nested_table.rows[1].cells) >= 2:
            cell = nested_table.rows[1].cells[1]
            cell.text = data['name']
            # 设置垂直居中对齐
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        # 填充考场（第3行，第2列）
        if len(nested_table.rows[2].cells) >= 2:
            cell = nested_table.rows[2].cells[1]
            cell.text = data['room']
            # 设置垂直居中对齐
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        # 填充座位（第4行，第2列）
        if len(nested_table.rows[3].cells) >= 2:
            cell = nested_table.rows[3].cells[1]
            cell.text = data['seat']
            # 设置垂直居中对齐
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        return True
    except Exception as e:
        return False


def update_word_document(word_template_path, excel_data, output_stream=None):
    """
    更新Word文档中的表格信息（支持嵌套表格）
    参数:
        word_template_path: Word模板文件路径
        excel_data: Excel数据字典
        output_stream: 输出流（如果为None，则返回字节流）
    返回:
        (成功标志, 结果信息, 输出字节流或文件路径)
    """
    try:
        # 打开Word模板文档
        doc = Document(word_template_path)
        
        updated_count = 0
        not_found_count = 0
        total_tables = len(doc.tables)
        
        # 获取所有Excel数据的考号列表，用于跨表格顺序填充
        excel_keys = list(excel_data.keys())
        global_excel_index = 0  # 全局Excel数据索引
        
        # 遍历所有表格
        for table_idx, table in enumerate(doc.tables):
            if len(table.rows) == 0:
                continue
            
            # 检查是否是嵌套表格结构（第一行单元格中有嵌套表格）
            first_row = table.rows[0]
            has_nested_tables = False
            
            # 检查第一行的单元格是否有嵌套表格
            for cell in first_row.cells:
                if len(cell.tables) > 0:
                    has_nested_tables = True
                    break
            
            # 如果是嵌套表格结构，使用嵌套表格处理逻辑
            if has_nested_tables:
                # 遍历所有行
                for row_idx in range(len(table.rows)):
                    row = table.rows[row_idx]
                    
                    # 遍历行中的单元格，查找嵌套表格
                    for cell_idx, cell in enumerate(row.cells):
                        nested_tables = cell.tables
                        
                        if len(nested_tables) > 0:
                            nested_table = nested_tables[0]
                            
                            # 检查嵌套表格是否有考号标签
                            if len(nested_table.rows) >= 4:
                                # 检查第一列第一行是否是"考号"
                                first_cell_text = nested_table.rows[0].cells[0].text.strip() if len(nested_table.rows[0].cells) > 0 else ''
                                
                                if '考号' in first_cell_text:
                                    # 这是一个需要填充的嵌套表格
                                    # 检查第二列第一行是否已有考号（用于匹配）
                                    exam_id_in_table = ''
                                    if len(nested_table.rows[0].cells) >= 2:
                                        exam_id_in_table = nested_table.rows[0].cells[1].text.strip()
                                    
                                    matched_data = None
                                    matched_id = None
                                    
                                    # 如果嵌套表格中已有考号，尝试匹配
                                    if exam_id_in_table:
                                        if exam_id_in_table in excel_data:
                                            matched_data = excel_data[exam_id_in_table]
                                            matched_id = exam_id_in_table
                                        else:
                                            # 尝试模糊匹配
                                            exam_id_clean = exam_id_in_table.replace(' ', '').replace('-', '').replace('_', '')
                                            for key in excel_data.keys():
                                                key_clean = key.replace(' ', '').replace('-', '').replace('_', '')
                                                if exam_id_clean == key_clean:
                                                    matched_data = excel_data[key]
                                                    matched_id = key
                                                    break
                                    else:
                                        # 如果嵌套表格是空的，按顺序填充
                                        if global_excel_index < len(excel_keys):
                                            matched_id = excel_keys[global_excel_index]
                                            matched_data = excel_data[matched_id]
                                            global_excel_index += 1
                                    
                                    # 填充嵌套表格
                                    if matched_data:
                                        if fill_nested_table(nested_table, matched_id, matched_data):
                                            updated_count += 1
                                    elif exam_id_in_table:
                                        not_found_count += 1
                
                # 处理完嵌套表格后，继续下一个大表格
                continue
            
            # 如果不是嵌套表格，使用原来的扁平表格处理逻辑
            # 尝试识别表头（通常是第一行）
            header_row = table.rows[0]
            column_indices = find_column_indices(header_row, table, 0)
            
            # 如果第一行不是表头，尝试通过内容判断
            if column_indices['exam_id_idx'] is None:
                # 检查第一行是否包含表头关键词
                first_row_text = ' '.join([cell.text.strip() for cell in header_row.cells])
                if '考号' not in first_row_text and '姓名' not in first_row_text:
                    # 第一行可能是数据，尝试从数据中推断列位置
                    # 或者使用默认布局
                    if len(header_row.cells) >= 4:
                        # 尝试从数据行推断（如果第一行有数据）
                        # 否则使用默认布局
                        column_indices = {
                            'exam_id_idx': 0,
                            'name_idx': 1,
                            'room_idx': 2,
                            'seat_idx': 3
                        }
                    else:
                        continue
                else:
                    # 重新查找（可能表头格式不同）
                    column_indices = find_column_indices(header_row, table, 0)
            
            # 验证必要的列是否存在
            if column_indices['exam_id_idx'] is None:
                # 如果无法识别列，尝试从表格结构推断
                num_cols = len(header_row.cells)
                
                # 如果表格有4列或更多，使用默认布局
                if num_cols >= 4:
                    # 尝试多种可能的布局模式
                    # 模式1: 前4列是 考号、姓名、考场、座位
                    column_indices = {
                        'exam_id_idx': 0,
                        'name_idx': 1,
                        'room_idx': 2,
                        'seat_idx': 3
                    }
                elif num_cols >= 3:
                    # 如果只有3列，尝试：考号、姓名、考场（或座位）
                    column_indices = {
                        'exam_id_idx': 0,
                        'name_idx': 1,
                        'room_idx': 2,
                        'seat_idx': None
                    }
                else:
                    continue
            
            # 遍历数据行（跳过表头，如果表头存在）
            # 如果第一行是空的，从第一行开始填充
            start_row = 1 if (column_indices['name_idx'] is not None and 
                            header_row.cells[column_indices['name_idx']].text.strip() == '姓名') else 0
            
            # 使用全局索引来跨表格顺序填充
            excel_index = global_excel_index
            
            for row_idx in range(start_row, len(table.rows)):
                row = table.rows[row_idx]
                cells = row.cells
                
                # 如果表格是空的，按顺序从Excel中取数据填充
                # 首先检查当前行是否有考号
                exam_id = ''
                if column_indices['exam_id_idx'] < len(cells):
                    exam_id = cells[column_indices['exam_id_idx']].text.strip()
                
                matched_data = None
                matched_id = None
                
                # 如果当前行有考号，尝试匹配
                if exam_id:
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
                else:
                    # 如果当前行没有考号，按顺序填充
                    if excel_index < len(excel_keys):
                        matched_id = excel_keys[excel_index]
                        matched_data = excel_data[matched_id]
                        excel_index += 1
                
                # 如果找到匹配的数据，更新表格
                if matched_data:
                    # 更新考号（如果单元格是空的）
                    if column_indices['exam_id_idx'] < len(cells):
                        cell = cells[column_indices['exam_id_idx']]
                        if not cell.text.strip() or exam_id == '':
                            cell.text = matched_id
                    
                    # 更新姓名
                    if column_indices['name_idx'] is not None and column_indices['name_idx'] < len(cells):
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
                    global_excel_index = excel_index  # 更新全局索引
                elif exam_id and exam_id != '':
                    not_found_count += 1
        
        # 保存文档
        if output_stream is None:
            # 返回字节流
            output_stream = io.BytesIO()
            doc.save(output_stream)
            output_stream.seek(0)
            return True, {
                'updated_count': updated_count,
                'not_found_count': not_found_count,
                'total_tables': total_tables
            }, output_stream
        else:
            # 保存到指定流
            doc.save(output_stream)
            return True, {
                'updated_count': updated_count,
                'not_found_count': not_found_count,
                'total_tables': total_tables
            }, output_stream
    
    except Exception as e:
        import traceback
        error_msg = f"更新Word文档时出错: {str(e)}\n{traceback.format_exc()}"
        return False, error_msg, None

