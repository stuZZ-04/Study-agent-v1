import os
import json
import datetime
# --- 必须在 import pyplot 之前设置 ---
import matplotlib
matplotlib.use('Agg') 
import matplotlib.pyplot as plt
# -----------------------------------------------

import fitz  # PyMuPDF (处理PDF)
from docx import Document # (处理Word)
import pandas as pd # (处理Excel/数据)
from langchain_ollama import ChatOllama
from langchain.tools import tool
from langchain_community.tools import DuckDuckGoSearchRun
from langgraph.prebuilt import create_react_agent
from langgraph.checkpoint.memory import MemorySaver 
from pptx import Presentation
from pptx.util import Inches, Pt

# 1. 定义大脑 (Qwen3)
llm = ChatOllama(model="qwen3:8b", temperature=0)

# 2. 工具箱
@tool
def get_system_time(query: str = ""):
    """获取当前系统的确切日期和时间。当你需要分析'今天'或'最近'的数据时非常有用。"""
    now = datetime.datetime.now()
    return now.strftime("当前时间是：%Y年%m月%d日 %H:%M:%S，星期%w")

@tool
def read_document_tool(file_path: str):
    """
    通用文档读取工具。支持 PDF, Word (.docx), Excel (.xlsx, .xls) 和 CSV 格式。
    输入：文件在本地的路径。它可以提取长达 15,000 字的内容。
    """
    if not os.path.exists(file_path):
        return f"错误：找不到文件 {file_path}"

    extension = os.path.splitext(file_path)[1].lower()
    
    try:
        if extension == ".pdf":
            text = ""
            with fitz.open(file_path) as doc:
                for page in doc:
                    text += page.get_text()
            # 设置 15000 字的大窗口，体现信管专业处理大数据的能力
            return f"PDF内容提取成功（展示前15000字）：\n{text[:15000]}"

        elif extension == ".docx":
            doc = Document(file_path)
            text = "\n".join([para.text for para in doc.paragraphs])
            return f"Word内容提取成功（展示前15000字）：\n{text[:15000]}"

        elif extension in [".xlsx", ".xls", ".csv"]:
            if extension == ".csv":
                df = pd.read_csv(file_path)
            else:
                df = pd.read_excel(file_path)
            # 转换为表格字符串，展示前 100 行以便分析
            summary = df.head(100).to_string() 
            return f"表格内容提取成功（前100行预览）：\n{summary}"

        else:
            return f"暂不支持 {extension} 格式。目前支持 PDF, DOCX, EXCEL, CSV。"
    except Exception as e:
        return f"读取文件时出错：{str(e)}"

@tool
def plot_data_tool(title: str, labels: list, values: list, chart_type: str = "bar"):
    """
    动态绘图工具。用于绘制包含中文标签的专业图表。
    """
    try:
        plt.rcParams['font.sans-serif'] = ['SimHei'] # 使用黑体
        plt.rcParams['axes.unicode_minus'] = False   
        plt.clf()
        plt.figure(figsize=(10, 6))
        
        if chart_type == "bar":
            plt.bar(labels, values, color='#1f77b4', alpha=0.8)
        else:
            plt.plot(labels, values, marker='o', linestyle='-', color='#1f77b4')
            
        plt.title(title, fontsize=14)
        plt.grid(True, axis='y', linestyle='--', alpha=0.7)
        
        file_path = "output_chart.png"
        plt.savefig(file_path, dpi=300)
        plt.close()
        return f"已完成：图表 '{title}' 已保存至本地 {file_path}。中文字体已适配。任务执行完毕，无需重复绘图。"
    except Exception as e:
        return f"绘图失败，错误信息：{str(e)}"

@tool
def create_ppt_tool(input_content: str):
    """
    创建专业多页PPT。内容建议用'##'分隔不同页面。
    系统会自动清理标签并尝试在最后一页插入最新的 output_chart.png 图表。
    """
    prs = Presentation()
    
    # 封面
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "IMIS 智能决策支持报告"
    slide.placeholders[1].text = f"生成日期：{datetime.datetime.now().strftime('%Y-%m-%d')}\n由信管专业 AI Agent 自动生成"

    # 正文解析与分页
    sections = input_content.split("##")
    for section in sections:
        if len(section.strip()) < 5: continue
        lines = section.strip().split('\n')
        
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        header = lines[0].replace("#", "").replace("*", "").strip()
        slide.shapes.title.text = header
        
        body = "\n".join(lines[1:]).replace("#", "").replace("*", "").strip()
        slide.placeholders[1].text = body

    # 自动附件页：插入图表
    if os.path.exists("output_chart.png"):
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = "数据可视化附件"
        slide.shapes.add_picture("output_chart.png", Inches(1), Inches(1.5), width=Inches(8))

    file_path = "imis_final_report.pptx"
    prs.save(file_path)
    return f"专业PPT报告已生成：{file_path} (包含多页内容及图表附件)。"

# 3. 架构集成
search_tool = DuckDuckGoSearchRun()
# 将所有工具（含新加的读取工具）放入列表
tools = [get_system_time, plot_data_tool, create_ppt_tool, search_tool, read_document_tool]

memory = MemorySaver()
app = create_react_agent(llm, tools, checkpointer=memory)

# 4. 交互入口
if __name__ == "__main__":
    config = {
        "configurable": {"thread_id": "IMIS_FINAL_SESSION"},
        "recursion_limit": 50 
    }
    
    print("\n" + "★"*30)
    print(" 🚀 IMIS 智能助手 (全功能增强版) 已就绪")
    print(" 核心能力：文档读取(PDF/Word/Excel) | 动态绘图 | 联网搜索 | 自动PPT | 对话记忆")
    print("★"*30 + "\n")

    while True:
        user_input = input("👉 请输入您的指令: ")
        if user_input.lower() in ['exit', 'quit', '退出']: break
            
        inputs = {"messages": [("user", user_input)]}
        
        for s in app.stream(inputs, config, stream_mode="values"):
            message = s["messages"][-1]
            if message.type == "ai" and message.content:
                print(f"\n[AI助手]: {message.content}")
            elif hasattr(message, "tool_calls") and len(message.tool_calls) > 0:
                print(f"\n[思考决策]: 正在使用工具 [{message.tool_calls[0]['name']}] 处理任务...")

    print("\n系统已关闭，祝你课程报告顺利完成！")