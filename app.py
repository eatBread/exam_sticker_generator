#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
考场信息更新Web应用
"""

from flask import Flask, render_template, request, send_file, jsonify, flash
from werkzeug.utils import secure_filename
import os
import io
from exam_info_processor import read_excel_data, update_word_document

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-here'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# 允许的文件扩展名
ALLOWED_EXCEL_EXTENSIONS = {'xls', 'xlsx'}
ALLOWED_WORD_EXTENSIONS = {'docx'}


def allowed_file(filename, allowed_extensions):
    """检查文件扩展名是否允许"""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in allowed_extensions


@app.route('/')
def index():
    """主页"""
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    """处理文件上传和生成Word文档"""
    try:
        # 检查是否有文件上传
        if 'excel_file' not in request.files:
            return jsonify({'success': False, 'error': '请选择Excel文件'}), 400
        
        if 'word_template' not in request.files:
            return jsonify({'success': False, 'error': '请选择Word模板文件'}), 400
        
        excel_file = request.files['excel_file']
        word_template = request.files['word_template']
        
        # 检查文件名
        if excel_file.filename == '':
            return jsonify({'success': False, 'error': 'Excel文件名为空'}), 400
        
        if word_template.filename == '':
            return jsonify({'success': False, 'error': 'Word模板文件名为空'}), 400
        
        # 检查文件扩展名
        if not allowed_file(excel_file.filename, ALLOWED_EXCEL_EXTENSIONS):
            return jsonify({'success': False, 'error': 'Excel文件格式不支持，请上传.xls或.xlsx文件'}), 400
        
        if not allowed_file(word_template.filename, ALLOWED_WORD_EXTENSIONS):
            return jsonify({'success': False, 'error': 'Word文件格式不支持，请上传.docx文件'}), 400
        
        # 读取Excel数据
        excel_data, error = read_excel_data(excel_file)
        if error:
            return jsonify({'success': False, 'error': f'读取Excel文件失败: {error}'}), 400
        
        if not excel_data or len(excel_data) == 0:
            return jsonify({'success': False, 'error': 'Excel文件中没有有效数据'}), 400
        
        # 保存Word模板到临时文件
        import tempfile
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_template:
            word_template.save(tmp_template.name)
            template_path = tmp_template.name
        
        try:
            # 处理Word文档
            success, result, output_stream = update_word_document(
                template_path, 
                excel_data, 
                output_stream=None
            )
            
            if not success:
                return jsonify({'success': False, 'error': result}), 400
            
            # 生成输出文件名
            output_filename = "output_zhuotie.docx"
            
            # 返回文件
            output_stream.seek(0)
            return send_file(
                output_stream,
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                as_attachment=True,
                download_name=output_filename
            )
        
        finally:
            # 清理临时文件
            try:
                os.unlink(template_path)
            except:
                pass
    
    except Exception as e:
        import traceback
        error_msg = f"处理文件时出错: {str(e)}\n{traceback.format_exc()}"
        return jsonify({'success': False, 'error': error_msg}), 500


@app.route('/health')
def health():
    """健康检查"""
    return jsonify({'status': 'ok'})


if __name__ == '__main__':
    # 开发环境运行
    app.run(debug=True, host='0.0.0.0', port=5001)

