"""智能作业批改系统 — Streamlit 版本"""

import json
import re
import io
import sys
from io import BytesIO
from datetime import datetime

import chardet
import requests
import streamlit as st
from docx import Document
import PyPDF2

# Fix Windows console encoding
if sys.platform == "win32":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ======================== 配置 ========================

# 从 st.secrets 读取配置
def get_coze_api_key():
    if "coze" in st.secrets and "api_key" in st.secrets["coze"]:
        return st.secrets["coze"]["api_key"]
    return ""

def get_models():
    """从 secrets 构建模型列表"""
    models = {}
    if "coze" in st.secrets and "bots" in st.secrets.get("coze", {}):
        bots = st.secrets["coze"]["bots"]
        bot_names = {
            "bot_1_id": "通用批改",
            "bot_2_id": "快速响应",
            "bot_3_id": "英语专批",
            "bot_4_id": "语文专批",
            "bot_5_id": "数学专批",
        }
        bot_descs = {
            "bot_1_id": "适用于大多数学科的通用批改",
            "bot_2_id": "响应速度快，适合简单作业",
            "bot_3_id": "擅长英语语法与表达评价",
            "bot_4_id": "擅长语文阅读理解与作文批改",
            "bot_5_id": "擅长数学计算与逻辑推理",
        }
        for key, bot_id in bots.items():
            if bot_id and isinstance(bot_id, str) and bot_id.strip():
                models[bot_id] = {
                    "name": bot_names.get(key, key),
                    "description": bot_descs.get(key, "Coze Bot"),
                }
    return models

# 课程预设模板
COURSE_TEMPLATES = {
    "语文": {
        "description": "语文作业批改",
        "prompt_template": """你是一位经验丰富的语文教师。请对以下学生作业进行批改。

【课程】：语文
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **字词检查**：指出错别字、用词不当等问题
3. **语法检查**：指出语法错误、病句等问题
4. **内容评价**：对作业内容的逻辑性、完整性进行评价
5. **评分**：给出百分制评分
6. **改进建议**：具体的改进建议

请用鼓励性的语言，既指出问题也肯定优点。""",
    },
    "数学": {
        "description": "数学作业批改",
        "prompt_template": """你是一位经验丰富的数学教师。请对以下学生作业进行批改。

【课程】：数学
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **逐题批改**：对每道题进行判断（正确/错误），并给出详细解析
3. **错误分析**：分析错误原因（计算错误、概念不清、方法不当等）
4. **评分**：给出百分制评分
5. **改进建议**：针对性的改进建议

注意：请仔细验算每道题的计算过程。""",
    },
    "英语": {
        "description": "英语作业批改",
        "prompt_template": """You are an experienced English teacher. Please grade the following student homework.

【课程】：英语
【作业内容】：
{homework}

请按以下格式输出批改结果（用中文解释）：
1. **总体评价**：简要评价作业整体情况
2. **语法检查**：指出语法错误并给出正确用法
3. **拼写检查**：指出拼写错误
4. **表达评价**：对表达的准确性和地道性进行评价
5. **评分**：给出百分制评分
6. **改进建议**：具体的改进建议

请用鼓励性的语言，既指出问题也肯定优点。""",
    },
    "物理": {
        "description": "物理作业批改",
        "prompt_template": """你是一位经验丰富的物理教师。请对以下学生作业进行批改。

【课程】：物理
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **概念检查**：检查物理概念理解是否正确
3. **公式检查**：检查公式使用是否正确
4. **计算检查**：检查计算过程和结果是否正确
5. **评分**：给出百分制评分
6. **改进建议**：针对性的改进建议

注意：请仔细验证公式和计算。""",
    },
    "化学": {
        "description": "化学作业批改",
        "prompt_template": """你是一位经验丰富的化学教师。请对以下学生作业进行批改。

【课程】：化学
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **化学方程式检查**：检查方程式配平、反应条件等
3. **概念检查**：检查化学概念理解是否正确
4. **计算检查**：检查计算过程（摩尔计算、浓度计算等）
5. **评分**：给出百分制评分
6. **改进建议**：针对性的改进建议""",
    },
    "历史": {
        "description": "历史作业批改",
        "prompt_template": """你是一位经验丰富的历史教师。请对以下学生作业进行批改。

【课程】：历史
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **史实检查**：检查历史事实、时间、人物等是否准确
3. **观点评价**：对分析观点的深度和逻辑性进行评价
4. **评分**：给出百分制评分
5. **改进建议**：具体的改进建议""",
    },
    "政治": {
        "description": "政治作业批改",
        "prompt_template": """你是一位经验丰富的政治教师。请对以下学生作业进行批改。

【课程】：政治
【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **理论检查**：检查理论观点是否准确
3. **论述评价**：对论述的逻辑性和说服力进行评价
4. **评分**：给出百分制评分
5. **改进建议**：具体的改进建议""",
    },
    "通用": {
        "description": "通用批改（适用于任何学科）",
        "prompt_template": """你是一位经验丰富的教师。请对以下学生作业进行批改。

【作业内容】：
{homework}

请按以下格式输出批改结果：
1. **总体评价**：简要评价作业整体情况
2. **内容检查**：检查内容的准确性和完整性
3. **逻辑检查**：检查论述的逻辑性
4. **评分**：给出百分制评分
5. **改进建议**：具体的改进建议

请用鼓励性的语言，既指出问题也肯定优点。""",
    },
}


# ======================== 工具函数 ========================


def extract_text_from_docx(file_bytes):
    """从 docx 文件提取文本"""
    try:
        doc = Document(BytesIO(file_bytes))
        texts = []
        for para in doc.paragraphs:
            if para.text.strip():
                texts.append(para.text)
        for table in doc.tables:
            for row in table.rows:
                row_texts = [cell.text for cell in row.cells]
                texts.append(" | ".join(row_texts))
        return "\n".join(texts)
    except Exception as e:
        return f"[docx 解析错误] {str(e)}"


def extract_text_from_pdf(file_bytes):
    """从 PDF 文件提取文本"""
    try:
        pdf_file = BytesIO(file_bytes)
        reader = PyPDF2.PdfReader(pdf_file)
        texts = []
        for page in reader.pages:
            text = page.extract_text()
            if text and text.strip():
                texts.append(text)
        return "\n".join(texts)
    except Exception as e:
        return f"[PDF 解析错误] {str(e)}"


def extract_text_from_txt(file_bytes):
    """从 txt 文件提取文本（自动检测编码）"""
    try:
        detected = chardet.detect(file_bytes)
        encoding = detected.get("encoding", "utf-8") or "utf-8"
        return file_bytes.decode(encoding, errors="replace")
    except Exception as e:
        return f"[文本解析错误] {str(e)}"


def extract_text_from_file(file_bytes, filename):
    """根据文件类型提取文本"""
    ext = filename.lower().split(".")[-1]
    if ext == "docx":
        return extract_text_from_docx(file_bytes)
    elif ext == "pdf":
        return extract_text_from_pdf(file_bytes)
    elif ext in ("txt", "md"):
        return extract_text_from_txt(file_bytes)
    else:
        return extract_text_from_txt(file_bytes)


# ======================== Coze API ========================


def call_coze_api(model_id, prompt, stream=False):
    """调用 Coze API"""
    api_key = get_coze_api_key()
    if not api_key:
        raise ValueError("未设置 COZE_API_KEY，请在 Streamlit Community Cloud Secrets 中配置")

    url = "https://api.coze.cn/open_api/v2/chat"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    data = {
        "bot_id": model_id,
        "user": "homework_grader",
        "query": prompt,
        "stream": stream,
    }

    if stream:
        response = requests.post(url, headers=headers, json=data, stream=True, timeout=120)
        if response.status_code != 200:
            raise ValueError(f"API 请求失败: {response.status_code} - {response.text}")

        full_content = ""
        for line in response.iter_lines():
            if line:
                line_str = line.decode("utf-8")
                if line_str.startswith("data:"):
                    data_str = line_str[5:].strip()
                    if not data_str or data_str == "[DONE]":
                        continue
                    try:
                        chunk = json.loads(data_str)
                        msg_type = chunk.get("message_type", "")
                        if msg_type == "answer":
                            content = chunk.get("content", "")
                            if content:
                                full_content += content
                                yield content
                    except json.JSONDecodeError:
                        continue

    else:
        response = requests.post(url, headers=headers, json=data, timeout=120)
        if response.status_code != 200:
            raise ValueError(f"API 请求失败: {response.status_code} - {response.text}")
        result = response.json()
        messages = result.get("messages", [])
        content = ""
        for msg in messages:
            if msg.get("type") == "answer":
                content = msg.get("content", "")
                break
        if not content:
            raise ValueError(f"Coze API 返回空响应: {result}")
        return content


# ======================== 页面 ========================

st.set_page_config(
    page_title="智能作业批改系统",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

# 自定义 CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2rem;
        font-weight: 700;
        text-align: center;
        margin-bottom: 0.5rem;
    }
    .sub-header {
        text-align: center;
        color: #666;
        margin-bottom: 1.5rem;
    }
    .result-box {
        background: #f8f9ff;
        border-radius: 12px;
        padding: 20px;
        border: 1px solid #e8e8f0;
    }
    .history-item {
        padding: 8px 12px;
        border-bottom: 1px solid #eee;
        cursor: pointer;
    }
    .history-item:hover {
        background: #f0f2ff;
    }
    .stFileUploader {
        border-radius: 12px;
    }
</style>
""", unsafe_allow_html=True)

# 初始化 session state
if "result_content" not in st.session_state:
    st.session_state.result_content = ""
if "history" not in st.session_state:
    st.session_state.history = []
if "grading_done" not in st.session_state:
    st.session_state.grading_done = False

# 获取模型列表
MODELS = get_models()
DEFAULT_MODEL_ID = list(MODELS.keys())[0] if MODELS else ""

# ======================== 侧边栏 ========================

with st.sidebar:
    st.header("⚙️ 系统状态")

    api_key = get_coze_api_key()
    if api_key:
        st.success("✅ API Key 已配置")
    else:
        st.error("❌ API Key 未配置")
        st.info("请在 Community Cloud Dashboard → Settings → Secrets 中配置")

    st.info(f"📦 已配置 {len(MODELS)} 个模型")
    st.info(f"📚 支持 {len(COURSE_TEMPLATES)} 门课程")

    st.divider()
    st.caption("智能作业批改系统 v2.0")
    st.caption("Powered by Streamlit + Coze")

# ======================== 主页面 ========================

st.markdown('<div class="main-header">📝 智能作业批改系统</div>', unsafe_allow_html=True)
st.markdown('<div class="sub-header">基于 AI 大模型的作业自动批改，支持多学科多模型</div>', unsafe_allow_html=True)

# 配置区域
col1, col2, col3 = st.columns(3)

with col1:
    selected_course = st.selectbox(
        "📚 选择课程",
        options=list(COURSE_TEMPLATES.keys()),
        index=list(COURSE_TEMPLATES.keys()).index("通用"),
    )

with col2:
    if MODELS:
        selected_model = st.selectbox(
            "🤖 选择模型",
            options=list(MODELS.keys()),
            index=0,
            format_func=lambda x: f"{MODELS[x]['name']} — {MODELS[x]['description']}",
        )
    else:
        st.warning("未配置任何模型，请在 Secrets 中设置")
        selected_model = None

with col3:
    mode_choice = st.radio(
        "⚡ 批改方式",
        options=["stream", "normal"],
        format_func=lambda x: "流式输出（逐字显示）" if x == "stream" else "完整输出（一次显示）",
        horizontal=True,
    )

# 作业输入
st.markdown("### ✏️ 作业输入")

# 文件上传
uploaded_file = st.file_uploader(
    "📁 上传作业文件（可选，也可以直接在下方的文本框中输入）",
    type=["txt", "docx", "pdf", "md"],
)

if uploaded_file:
    with st.spinner("正在提取文本..."):
        file_bytes = uploaded_file.read()
        extracted_text = extract_text_from_file(file_bytes, uploaded_file.name)
        if extracted_text and not extracted_text.startswith("["):
            st.session_state.homework_text = extracted_text
            st.success(f"✅ 文件提取成功！共 {len(extracted_text)} 字")
            # 自动存入文本区域
            if "homework_text" not in st.session_state:
                st.session_state.homework_text = extracted_text
        else:
            st.error(f"提取失败：{extracted_text}")

# 文本输入
homework_text = st.text_area(
    "作业内容",
    value=st.session_state.get("homework_text", ""),
    height=200,
    placeholder="请在此输入或粘贴作业内容...\n\n也可以上传文件，系统将自动提取文本内容",
    key="homework_input",
)

# 字数统计
st.caption(f"已输入 {len(homework_text)} 字")

# 开始批改
if st.button("🚀 开始批改", type="primary", use_container_width=True):
    if not homework_text.strip():
        st.error("请输入或上传作业内容")
    elif not selected_model:
        st.error("请先选择模型")
    else:
        # 构建批改 prompt
        if selected_course in COURSE_TEMPLATES:
            prompt = COURSE_TEMPLATES[selected_course]["prompt_template"].format(homework=homework_text)
        else:
            prompt = COURSE_TEMPLATES["通用"]["prompt_template"].format(homework=homework_text)

        try:
            result_placeholder = st.empty()

            with st.status("AI 正在批改中...", expanded=True) as status:
                if mode_choice == "stream":
                    # 流式输出
                    st.markdown("### 📖 批改结果")
                    full_response = st.write_stream(call_coze_api(selected_model, prompt, stream=True))
                    st.session_state.result_content = full_response
                    status.update(label="批改完成！", state="complete")
                else:
                    # 完整输出
                    full_response = call_coze_api(selected_model, prompt, stream=False)
                    st.session_state.result_content = full_response
                    status.update(label="批改完成！", state="complete")

            st.session_state.grading_done = True

            # 保存到历史
            model_name = MODELS.get(selected_model, {}).get("name", selected_model)
            st.session_state.history.insert(0, {
                "course": selected_course,
                "model": model_name,
                "homework_preview": homework_text[:200],
                "result": full_response,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            # 保留最近 20 条
            if len(st.session_state.history) > 20:
                st.session_state.history = st.session_state.history[:20]

            st.success("✅ 批改完成！")

        except Exception as e:
            st.error(f"批改失败：{str(e)}")

# 显示结果
if st.session_state.result_content:
    st.markdown("---")
    st.markdown("### 📖 批改结果")

    # 提取并显示评分（如果有）
    score_match = re.search(r"(\d+)\s*/\s*100", st.session_state.result_content)
    if score_match:
        score = int(score_match.group(1))
        col_a, col_b, col_c = st.columns([1, 2, 1])
        with col_b:
            if score >= 90:
                st.metric("评分", f"{score}/100", "优秀 🎉")
            elif score >= 80:
                st.metric("评分", f"{score}/100", "良好 👍")
            elif score >= 70:
                st.metric("评分", f"{score}/100", "中等")
            elif score >= 60:
                st.metric("评分", f"{score}/100", "及格")
            else:
                st.metric("评分", f"{score}/100", "需加油 💪")

    # Markdown 渲染
    st.markdown(st.session_state.result_content)

    # 复制按钮
    st.download_button(
        label="📋 下载批改结果",
        data=st.session_state.result_content,
        file_name=f"批改结果_{datetime.now().strftime('%Y%m%d_%H%M%S')}.md",
        mime="text/markdown",
        use_container_width=True,
    )

# 批改历史
if st.session_state.history:
    st.markdown("---")
    with st.expander(f"📜 批改历史（{len(st.session_state.history)} 条）", expanded=False):
        for i, item in enumerate(st.session_state.history):
            cols = st.columns([2, 2, 1, 5])
            with cols[0]:
                st.caption(f"📚 {item['course']}")
            with cols[1]:
                st.caption(f"🤖 {item['model']}")
            with cols[2]:
                st.caption(f"🕐 {item['time']}")
            with cols[3]:
                if st.button("查看", key=f"hist_view_{i}"):
                    st.session_state.homework_text = item["homework_preview"]
                    st.session_state.result_content = item["result"]
                    st.session_state.grading_done = True
                    st.rerun()

        # 清空历史
        if st.button("🗑️ 清空历史", use_container_width=True):
            st.session_state.history = []
            st.rerun()
