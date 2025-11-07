# 考场信息更新工具

这是一个Web应用，可以通过浏览器上传Excel文件和Word模板，自动将Excel中的考场信息填充到Word文档的表格中。

## 功能说明

- 🌐 **Web界面**：通过浏览器上传文件，无需命令行操作
- 📊 **Excel读取**：自动识别Excel中的考号、姓名、班级、考场号、座位号
- 📄 **Word模板**：使用Word文档作为模板，保持原有格式
- 🔄 **自动匹配**：根据考号自动匹配并填充信息
- 📥 **即时下载**：处理完成后自动下载生成的Word文档

## 安装依赖

首先创建并激活虚拟环境（推荐）：

```bash
# 创建虚拟环境
python3 -m venv venv

# 激活虚拟环境
# macOS/Linux:
source venv/bin/activate
# Windows:
# venv\Scripts\activate

# 安装依赖
pip install -r requirements.txt
```

或者手动安装：

```bash
pip install pandas openpyxl python-docx xlrd Flask Werkzeug
```

## 使用方法

### 1. 激活虚拟环境（如果使用虚拟环境）

```bash
source venv/bin/activate
```

### 2. 启动Web服务器

```bash
python app.py
```

服务器将在 `http://localhost:5000` 启动

### 2. 打开浏览器

访问 `http://localhost:5000`，您会看到一个美观的上传界面

### 3. 上传文件

- **Excel文件**：选择包含考场信息的Excel文件（.xls 或 .xlsx）
  - 必须包含以下列：考号、姓名、班级、考场号、座位号
- **Word模板**：选择Word模板文件（.docx）
  - 模板中应包含表格，表格中需要有考号列用于匹配

### 4. 生成文档

点击"生成Word文档"按钮，系统会：
- 读取Excel数据
- 识别Word表格结构
- 根据考号匹配并填充信息
- 自动下载生成的Word文档

## 文件说明

- `app.py` - Flask Web应用主文件
- `exam_info_processor.py` - 核心处理逻辑模块
- `templates/index.html` - Web界面
- `update_exam_info.py` - 命令行版本（可选使用）

## 注意事项

- Excel文件必须包含：考号、姓名、班级、考场号、座位号这五列
- Word模板中的表格需要包含考号列用于匹配
- 如果考号在Excel中找不到匹配，该行将不会被更新
- 系统会自动识别表格结构，支持不同的表格格式
- 原文件不会被修改，每次都会生成新的Word文档

## 开发模式

默认运行在开发模式（debug=True），生产环境请修改 `app.py` 中的配置：

```python
app.run(debug=False, host='0.0.0.0', port=5000)
```

## 部署说明

### GitHub Pages 限制

**注意**：GitHub Pages 只能托管静态网站（HTML/CSS/JS），无法运行 Python/Flask 后端。这个工具需要 Python 后端来处理文件上传和 Word 文档生成，因此**不能直接部署到 GitHub Pages**。

### 推荐的部署方案

#### 1. Vercel（推荐）
Vercel 支持 Python 运行时，可以部署 Flask 应用：

1. 在项目根目录创建 `vercel.json`：
```json
{
  "version": 2,
  "builds": [
    {
      "src": "app.py",
      "use": "@vercel/python"
    }
  ],
  "routes": [
    {
      "src": "/(.*)",
      "dest": "app.py"
    }
  ]
}
```

2. 安装 Vercel CLI：`npm i -g vercel`
3. 运行：`vercel` 并按照提示操作

#### 2. Netlify
Netlify 也支持 Python 函数：

1. 创建 `netlify.toml`：
```toml
[build]
  command = "pip install -r requirements.txt"
  functions = "netlify/functions"

[[redirects]]
  from = "/*"
  to = "/.netlify/functions/app"
  status = 200
```

2. 将 Flask 应用包装为 Netlify 函数

#### 3. Railway / Render
这些平台原生支持 Python 应用，可以直接部署 Flask 应用。

#### 4. 本地运行
在本地或服务器上运行：

```bash
python app.py
```

## 命令行版本

如果您更喜欢使用命令行，也可以使用 `update_exam_info.py`：

```bash
python update_exam_info.py
```

