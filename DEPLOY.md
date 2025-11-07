# 部署指南

## GitHub Pages 限制

**重要提示**：GitHub Pages **只能托管静态网站**（HTML/CSS/JavaScript），无法运行 Python/Flask 后端。这个工具需要 Python 后端来处理文件上传和 Word 文档生成，因此**不能直接部署到 GitHub Pages**。

## 推荐的部署方案

### 方案1：Vercel（最简单，推荐）

Vercel 支持 Python 运行时，可以免费部署 Flask 应用。

#### 步骤：

1. **在 GitHub 上创建仓库并推送代码**
   ```bash
   git remote add origin https://github.com/你的用户名/仓库名.git
   git branch -M main
   git push -u origin main
   ```

2. **在 Vercel 部署**
   - 访问 [vercel.com](https://vercel.com)
   - 使用 GitHub 账号登录
   - 点击 "New Project"
   - 导入你的 GitHub 仓库
   - Vercel 会自动检测到 `vercel.json` 配置
   - 点击 "Deploy"

3. **完成！** 几分钟后，你的应用就可以在线访问了。

### 方案2：Netlify

Netlify 也支持 Python 函数，但需要更多配置。

### 方案3：Railway / Render

这些平台原生支持 Python 应用：
- [Railway](https://railway.app) - 提供免费额度
- [Render](https://render.com) - 提供免费额度

### 方案4：本地/服务器运行

在本地或自己的服务器上运行：

```bash
# 安装依赖
pip install -r requirements.txt

# 运行应用
python app.py
```

## 代码已准备就绪

项目已包含：
- ✅ `.gitignore` - Git 忽略文件配置
- ✅ `vercel.json` - Vercel 部署配置
- ✅ `requirements.txt` - Python 依赖
- ✅ `README.md` - 完整的使用说明

## 上传到 GitHub

```bash
# 1. 在 GitHub 上创建新仓库（不要初始化 README）

# 2. 添加远程仓库
git remote add origin https://github.com/你的用户名/仓库名.git

# 3. 推送代码
git branch -M main
git push -u origin main
```

## 后续更新

```bash
git add .
git commit -m "更新说明"
git push
```

