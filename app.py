import streamlit as st
import pandas as pd
from docx import Document
import google.generativeai as genai
import os
from dotenv import load_dotenv
import json

# Load environment variables
load_dotenv()

# --- Config ---
st.set_page_config(page_title="AI 文档合规性检查助手", layout="wide")

# --- Initialize Gemini ---
@st.cache_data
def get_available_models(api_key):
    if not api_key:
        return []
    try:
        genai.configure(api_key=api_key)
        models = []
        for m in genai.list_models():
            if 'generateContent' in m.supported_generation_methods:
                name = m.name.replace("models/", "")
                models.append(name)
        return models
    except Exception as e:
        st.error(f"获取模型列表失败: {e}")
        return []

@st.cache_resource
def init_gemini(api_key, model_name):
    if api_key and model_name:
        genai.configure(api_key=api_key)
        return genai.GenerativeModel(model_name)
    return None

# --- File Processing Functions ---
def read_word_doc(file):
    try:
        doc = Document(file)
        full_text = []
        for para in doc.paragraphs:
            if para.text.strip():
                full_text.append(para.text)
        
        # Also extract text from tables
        for table in doc.tables:
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    if cell.text.strip():
                        row_data.append(cell.text.strip())
                if row_data:
                    full_text.append(" | ".join(row_data))
                    
        return "\n".join(full_text)
    except Exception as e:
        st.error(f"读取 Word 文件失败: {e}")
        return None

# --- AI Logic ---
def check_document_against_rules(model, doc_name_1, doc_text_1, doc_name_2, doc_text_2, status_text):
    # Define a clear prompt structure with all rules embedded
    system_prompt = f"""
你是一位具备“像素级”敏锐度的资深质量控制（QA）与合规审查专家。你的核心任务是执行最严格的交叉核对，深度审查《{doc_name_1}（主文档/方案/摘要/结论）》与《{doc_name_2}（支撑文档/执行/原始数据）》之间的一致性、准确性与逻辑严密性。

【核心审查维度】
请严格按照以下 5 个维度对两份文档进行深度穿透式比对，敏锐捕捉并全量输出所有矛盾、错漏或不合规之处：

1. 基础属性一致性 (Base Attributes)：逐字比对两份文档中关于研究/测试对象的核心属性（如：型号、批次、规格、材质、生产日期等），精准定位任何遗漏、错配、拼写差异或描述不一致。
2. 方案执行匹配度 (Execution Alignment)：将{doc_name_1}设定的执行条件（如：环境条件参数、操作循环次数、考察时间节点、测试频率）与{doc_name_2}实际记录的表头、测试条件进行严格映射。明确指出“漏测(缺项)”、“多测(超范围)”或“测试条件偏移”等执行不合规问题。
3. 标准与范围同步性 (Standards & Limits)：对比双边的检测项目清单、合格评定标准（限度要求）、上下限控制数值。严查任何篡改既定标准、擅自放宽/收紧限度或漏列必检项目的情况。
4. 数据逻辑闭环 (Data Logic & Integrity)：
   - 基线核对：提取同一批次/对象的“初始/起点(0时)数据”，强校验其在两份文档的不同表格中是否做到 100% 绝对一致。
   - 极值校验：提取{doc_name_1}中得出的“数值波动范围描述/结论”，反向校验其是否真实、完整地覆盖了{doc_name_2}原始数据表中的实际最大值与最小值。揭露任何“结论与实际数据脱节”的自相矛盾。
5. 规范与符号检查 (Formatting & Nomenclature)：全局排查单位 (Unit) 的错乱与换算错误、未提供合规说明的“NA/未检测/空缺”异常标记，以及极易引起审阅歧义或指代不清的表头/字段命名。

在输出结果时：
1. 请在输出结果中直接使用实际的文件名（{doc_name_1} 和 {doc_name_2}），不要使用“文档1”、“文档2”或“文档A”、“文档B”等代称。
2. 每个具体的异常点必须单独列为一个条目展示。⚠️极其重要⚠️：如果在一个结论或段落中发现了多个维度的错误，或者多个具体指标的错误（例如：既存在高温结论中含量限度错写为“90.0%~1.0%”，又存在加速试验中限度被错写为“56.0~8.0”），**千万不要**把它们合并成一条大记录！必须将它们拆分成独立的、单一的 JSON 对象进行返回。确保用户能够一眼看出具体有哪几项错误。
3. 必须包含具体的溯源信息，即提取文档原话或数据。

以 JSON 数组格式返回你的检查结果。如果发现问题，请在数组中列出具体的问题项；如果没有发现任何问题，请返回空数组 []。
返回数组中的每个对象必须包含以下字段：
- module: 字符串，属于上述5个违规维度名称（如“基础属性一致性”）。
- title: 字符串，简明扼要地点明矛盾本质（如“结论范围未能覆盖实测极值”）。
- description: 字符串，详细的问题定性，必须包含{doc_name_1}溯源和{doc_name_2}溯源的原话或数据。
- location: 字符串。指出问题发生的位置（如“第3页”或“3.5.2项下”），如果没有明确位置可填“-”。
"""
    
    full_prompt = f"{system_prompt}\n\n【{doc_name_1}内容】\n{doc_text_1}\n\n【{doc_name_2}内容】\n{doc_text_2}"
    
    results = []
    
    try:
        status_text.text("AI 正在认真进行一致性比对检查，请稍候...")
        response = model.generate_content(
            full_prompt,
            generation_config=genai.GenerationConfig(
                response_mime_type="application/json"
            )
        )
        
        try:
            ai_results = json.loads(response.text)
            
            if not isinstance(ai_results, list):
                if isinstance(ai_results, dict) and "results" in ai_results:
                    ai_results = ai_results["results"]
                else:
                    ai_results = [ai_results]
                    
            return ai_results
        except json.JSONDecodeError:
            return [{"module": "系统异常", "title": "解析失败", "description": "AI 返回格式异常", "location": "-"}]
            
    except Exception as e:
        return [{"module": "系统异常", "title": "检查出错", "description": str(e), "location": "-"}]

# --- UI ---
def main():
    st.title("📄 AI 文档比对合规性检查 Demo")
    st.markdown("基于内置规则库，AI 将自动为您找出两个待检文档之间不符合规则的地方。")
    
    # Sidebar for API Key and Configuration
    with st.sidebar:
        st.header("⚙️ 设置")
        api_key_input = os.getenv("GEMINI_API_KEY", "")
        if not api_key_input:
            st.error("⚠️ 未在 .env.example 中找到 Gemini API Key。")
            st.stop()
        else:
            st.success("✅ 已加载 Gemini API Key")
        
        models = get_available_models(api_key_input)
        if models:
            # Prefer newer models if available
            default_index = 0
            for i, m in enumerate(models):
                if m == 'gemini-3.1-pro-preview':
                    default_index = i
                    break
            
            selected_model = st.selectbox("选择 Gemini 模型", models, index=default_index)
            model = init_gemini(api_key_input, selected_model)
            if model:
                st.success(f"✅ 已连接模型: {selected_model}")
        else:
            model = None
            
        st.markdown("---")
        st.markdown("""
        **操作步骤：**
        1. 在右侧分别上传两个需要比对检查的 Word 文档。
        2. 点击“开始 AI 比对检查”。
        """)

    # Main area for file uploads
    col1, col2 = st.columns(2)
    with col1:
        st.subheader("待检文档 1 (.docx)")
        word_file_1 = st.file_uploader("上传第一个 Word 文件", type=['docx'], key="doc1")
    with col2:
        st.subheader("待检文档 2 (.docx)")
        word_file_2 = st.file_uploader("上传第二个 Word 文件", type=['docx'], key="doc2")

    if word_file_1 and word_file_2:
        if st.button("🚀 开始 AI 比对检查", type="primary", use_container_width=True):
            # Load word docs
            doc_text_1 = read_word_doc(word_file_1)
            doc_text_2 = read_word_doc(word_file_2)
            
            if doc_text_1 and doc_text_2:
                st.markdown("### 🔍 比对检查进度")
                status_text = st.empty()
                
                with st.spinner("AI 正在认真比对文档中... 这可能需要一些时间，请耐心等待。"):
                    # Run the check
                    results_list = check_document_against_rules(model, word_file_1.name, doc_text_1, word_file_2.name, doc_text_2, status_text)
                
                status_text.text("✅ 检查完成！")
                st.balloons()
                
                # --- Custom UI Rendering ---
                st.markdown(
                    """
                    <style>
                    .result-container {
                        background-color: #f7f9fc;
                        padding: 20px;
                        border-radius: 8px;
                        margin-bottom: 20px;
                    }
                    .result-header {
                        display: flex;
                        justify-content: space-between;
                        align-items: center;
                        background-color: #e0e5f2;
                        padding: 10px 15px;
                        border-radius: 8px 8px 0 0;
                        font-weight: bold;
                        color: #333;
                    }
                    .result-header .doc-type {
                        font-weight: normal;
                        color: #666;
                        font-size: 0.9em;
                    }
                    .result-summary {
                        padding: 15px;
                        background-color: white;
                        border-left: 4px solid #4a70d6;
                        margin-bottom: 20px;
                        font-weight: 500;
                        color: #444;
                    }
                    .module-group {
                        margin-bottom: 20px;
                    }
                    .module-title {
                        background-color: #f0f4fa;
                        color: #333;
                        font-size: 1em;
                        font-weight: bold;
                        margin-bottom: 15px;
                        padding: 10px 15px;
                        border-radius: 4px;
                    }
                    .issue-card {
                        background-color: white;
                        border: 1px solid #eaeaea;
                        border-radius: 8px;
                        padding: 15px;
                        margin-bottom: 10px;
                        box-shadow: 0 1px 3px rgba(0,0,0,0.02);
                        position: relative;
                    }
                    .issue-card::before {
                        content: "";
                        position: absolute;
                        left: 0;
                        top: 0;
                        bottom: 0;
                        width: 4px;
                        background-color: #ffcccc;
                        border-radius: 8px 0 0 8px;
                    }
                    .issue-header {
                        display: flex;
                        justify-content: space-between;
                        margin-bottom: 8px;
                    }
                    .issue-title {
                        font-weight: bold;
                        color: #333;
                    }
                    .issue-badge {
                        background-color: #6c8cd5;
                        color: white;
                        padding: 2px 8px;
                        border-radius: 12px;
                        font-size: 0.8em;
                    }
                    .issue-desc {
                        color: #d32f2f;
                        font-size: 0.9em;
                        margin-bottom: 5px;
                        display: flex;
                        align-items: flex-start;
                        gap: 8px;
                    }
                    .issue-suggestion {
                        color: #666;
                        font-size: 0.9em;
                        display: flex;
                        align-items: flex-start;
                        gap: 8px;
                    }
                    .icon {
                        font-size: 1.1em;
                    }
                    </style>
                    """,
                    unsafe_allow_html=True
                )

                if not results_list or len(results_list) == 0:
                    st.success("🎉 未发现任何不一致或矛盾！")
                else:
                    total_issues = len(results_list)
                    
                    html_content = f'''
<div class="result-container">
    <div class="result-header">
        <span>识别结果</span>
        <span class="doc-type">文档类型：比对结果</span>
    </div>
    <div style="background-color: white; padding: 20px; border-radius: 0 0 8px 8px;">
        <div class="result-summary">共发现 {total_issues} 个检查项</div>
'''

                    # Group by module
                    grouped_results = {}
                    for item in results_list:
                        mod = item.get("module", "其他")
                        if mod not in grouped_results:
                            grouped_results[mod] = []
                        grouped_results[mod].append(item)
                    
                    global_index = 1
                    for mod, items in grouped_results.items():
                        html_content += f'<div class="module-group">'
                        html_content += f'<div class="module-title">{mod}</div>'
                        
                        for item in items:
                            title = item.get("title", "未命名问题")
                            page = item.get("location", "-")
                            if page != "-" and not page.startswith("page"):
                                page = f"page {page}"
                            elif page == "-":
                                page = "unknown"
                                
                            desc = item.get("description", "")
                            
                            html_content += f'''
<div class="issue-card">
    <div class="issue-header">
        <span class="issue-title">{global_index}. {title}</span>
        <span class="issue-badge">{page}</span>
    </div>
    <div class="issue-desc">
        <span class="icon">⚠️</span>
        <span>{desc}</span>
    </div>
</div>
'''
                            global_index += 1
                        
                        html_content += f'</div>'
                    
                    html_content += '''
    </div>
</div>
'''
                    
                    st.markdown(html_content, unsafe_allow_html=True)
                
                # Download results as CSV
                import pandas as pd
                results_df = pd.DataFrame(results_list)
                csv = results_df.to_csv(index=False).encode('utf-8-sig')
                st.download_button(
                    label="⬇️ 导出检查结果为 CSV",
                    data=csv,
                    file_name='ai_check_results.csv',
                    mime='text/csv',
                )

if __name__ == "__main__":
    main()
