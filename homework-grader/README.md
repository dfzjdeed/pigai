# 📝 智能作业批改系统

基于 Coze 大模型的智能作业批改应用，支持多种课程、多种 AI 模型的作业自动批改。

**[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://share.streamlit.io)**

## ✨ 功能特性

- 📚 **多课程支持**：语文、数学、英语、物理、化学、历史、政治、通用
- 🤖 **多模型选择**：支持多个 Coze Bot 智能体（通用批改、快速响应、英语专批、语文专批）
- 📁 **文件上传**：支持 .txt / .docx / .pdf / .md 格式自动文本提取
- ⚡ **流式输出**：实时逐字显示批改结果
- 📦 **完整输出**：等待完成后一次性展示全部结果
- 📜 **批改历史**：会话内自动保存批改记录
- 📋 **结果下载**：一键下载批改结果为 Markdown 文件

## 🚀 快速部署到 Streamlit Community Cloud

### 1. 准备 GitHub 仓库

```bash
git init
git add .
git commit -m "智能作业批改系统 Streamlit 版本"
```

将代码推送到 GitHub 仓库。

### 2. 在 Coze 平台创建 Bot

1. 访问 [https://www.coze.cn](https://www.coze.cn) 注册并登录
2. 创建 Bot 智能体（至少 1 个）
3. 在 Bot 设置页面获取 `bot_id`
4. 在 API Keys 页面获取 `api_key`

### 3. 部署到 Community Cloud

1. 访问 [https://streamlit.io/cloud](https://streamlit.io/cloud) 并使用 GitHub 登录
2. 点击 **"New app"**
3. 选择配置：
   - **Repository**：选择你的 `homework-grader` 仓库
   - **Branch**：选择分支（如 `main`）
   - **Main file path**：填写 `streamlit_app.py`
4. 点击 **"Advanced settings" → "Secrets"**，粘贴以下配置并替换为你的值：

```toml
[coze]
api_key = "pat_xxx_替换为你的API_Key"

[coze.bots]
bot_1_id = "7649321605574869001"
bot_2_id = ""
bot_3_id = ""
bot_4_id = ""
```

5. 点击 **"Deploy"** 开始部署

部署成功后，你会获得一个类似 `https://xxx-homework-grader.streamlit.app` 的链接，分享给他人即可使用。

## 🖥️ 本地开发

```bash
# 安装依赖
pip install -r requirements.txt

# 配置密钥（复制模板并填入你的值）
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
# 编辑 .streamlit/secrets.toml 填入你的 Coze API Key 和 Bot ID

# 运行
streamlit run streamlit_app.py
```

访问 `http://localhost:8501` 即可使用。

## 📋 使用流程

1. 选择要批改的**课程**
2. 选择用于批改的**AI 模型**
3. 选择**批改方式**（流式/完整）
4. 上传文件或粘贴作业内容
5. 点击**开始批改**
6. 查看批改结果，可下载或回看历史

## 📁 项目结构

```
homework-grader/
├── streamlit_app.py          # 主应用文件
├── requirements.txt          # Python 依赖
├── .streamlit/
│   ├── config.toml           # Streamlit 主题配置
│   └── secrets.toml          # 本地开发密钥（不提交到 Git）
├── .gitignore
└── README.md
```

## ⚠️ 注意事项

1. 请确保 API Key 安全，不要提交到公开仓库
2. 批改结果仅供参考，建议教师复核
3. 上传文件过大时解析可能需要较长时间
4. 批改历史仅在当前会话有效，关闭页面后丢失

## 📄 License

MIT License
