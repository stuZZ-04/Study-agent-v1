import streamlit as st
import os
from io import StringIO
import sys

# 导入 Agent 相关模块
from langchain_ollama import ChatOllama
from langchain.tools import tool
from langgraph.prebuilt import create_react_agent
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

# ===== 工具定义 =====
@tool
def create_ppt_tool(input_data: str):
    """
    用于创建专业的PPT报告。
    输入格式应包含：[标题] 结论内容 [图表路径]
    """
    prs = Presentation()

    # --- 1. 创建封面页 ---
    title_slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(title_slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    title.text = "2026 信管专业学习与技术分析报告"
    subtitle.text = "由 IMIS 智能助理 Agent 自动生成"

    # --- 2. 处理内容并分多页 ---
    raw_sections = input_data.split("##")
    
    for section in raw_sections:
        if not section.strip(): continue
        
        lines = section.strip().split('\n')
        section_title = lines[0].replace("#", "").strip()
        section_body = "\n".join(lines[1:]).replace("#", "").strip()

        bullet_slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(bullet_slide_layout)
        
        title_shape = slide.shapes.title
        title_shape.text = section_title
        
        body_shape = slide.placeholders[1]
        tf = body_shape.text_frame
        tf.text = section_body
        
    # --- 3. 自动添加图表页 ---
    img_path = "output_chart.png"
    if os.path.exists(img_path):
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = "附件：学习进度分析图"
        left = Inches(1.5)
        top = Inches(1.5)
        width = Inches(7)
        slide.shapes.add_picture(img_path, left, top, width=width)

    file_path = "professional_report.pptx"
    prs.save(file_path)
    return f"专业报告已生成并存至：{file_path}，包含多页排版及附件图表。"

@tool
def plot_data_tool(data_info: str):
    """用于绘制学习进度趋势图。输入是图表描述。"""
    plt.clf() 
    weeks = ['Week 1', 'Week 2', 'Week 3', 'Week 4']
    scores = [20, 45, 70, 95]
    plt.plot(weeks, scores, marker='o', color='blue')
    plt.title("Student Learning Progress")
    
    file_path = "output_chart.png"
    plt.savefig(file_path)
    plt.close()
    return f"趋势图已保存至：{file_path}"

# ===== 初始化 Agent =====
@st.cache_resource
def init_agent():
    llm = ChatOllama(model="qwen3:8b", temperature=0)
    tools = [create_ppt_tool, plot_data_tool]
    return create_react_agent(llm, tools)

# ===== Streamlit 界面 =====
st.set_page_config(page_title="IMIS 智能助手", page_icon="🤖", layout="wide")

# 侧边栏
with st.sidebar:
    st.title("🛠️ 工具列表")
    st.markdown("### 当前可用工具:")
    st.markdown("""
    - **📊 plot_data_tool**: 绘制学习进度趋势图
    - **📄 create_ppt_tool**: 生成专业PPT报告
    """)
    
    st.divider()
    st.markdown("### 系统信息")
    st.info("模型: Qwen3:8b (Ollama)")
    st.info("框架: LangGraph + LangChain")
    
    if st.button("🗑️ 清空对话历史"):
        st.session_state.messages = []
        st.rerun()

# 主界面
st.title("💬 IMIS 智能学习助手")
st.caption("基于 LangGraph 的 ReAct Agent，支持多工具调用")

# 初始化会话状态
if "messages" not in st.session_state:
    st.session_state.messages = []

if "agent" not in st.session_state:
    with st.spinner("正在初始化 Agent..."):
        st.session_state.agent = init_agent()

# 显示历史消息
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])

# 用户输入
if prompt := st.chat_input("请输入你的问题..."):
    # 添加用户消息
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)
    
    # Agent 处理
    with st.chat_message("assistant"):
        message_placeholder = st.empty()
        full_response = ""
        
        # 追踪本次对话是否调用了工具
        tool_calls_made = {"plot": False, "ppt": False}
        
        with st.spinner("Agent 正在思考..."):
            try:
                inputs = {"messages": [("user", prompt)]}
                
                # 流式输出
                for s in st.session_state.agent.stream(inputs, stream_mode="values"):
                    message = s["messages"][-1]
                    
                    if hasattr(message, "content") and message.content:
                        full_response += f"\n{message.content}"
                        message_placeholder.markdown(full_response + "▌")
                    
                    elif hasattr(message, "tool_calls") and len(message.tool_calls) > 0:
                        tool_name = message.tool_calls[0]['name']
                        full_response += f"\n\n🔧 **调用工具**: `{tool_name}`"
                        message_placeholder.markdown(full_response + "▌")
                        
                        # 记录工具调用
                        if "plot" in tool_name.lower():
                            tool_calls_made["plot"] = True
                        elif "ppt" in tool_name.lower():
                            tool_calls_made["ppt"] = True
                
                message_placeholder.markdown(full_response)
                
                # 只有在调用了相应工具时才显示文件
                if tool_calls_made["plot"] and os.path.exists("output_chart.png"):
                    st.image("output_chart.png", caption="生成的趋势图", use_container_width=True)
                
                if tool_calls_made["ppt"] and os.path.exists("professional_report.pptx"):
                    with open("professional_report.pptx", "rb") as f:
                        st.download_button(
                            label="📥 下载 PPT 报告",
                            data=f,
                            file_name="professional_report.pptx",
                            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                        )
                
            except Exception as e:
                full_response = f"❌ 错误: {str(e)}"
                message_placeholder.markdown(full_response)
        
        st.session_state.messages.append({"role": "assistant", "content": full_response})
