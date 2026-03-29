# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# 颜色定义 - 淡绿扁平风格
BG_COLOR = RGBColor(240, 249, 235)
PRIMARY_COLOR = RGBColor(76, 175, 80)
DARK_COLOR = RGBColor(55, 83, 59)
WHITE_COLOR = RGBColor(255, 255, 255)
LIGHT_GREEN = RGBColor(200, 230, 201)

def add_title_slide(prs, title, subtitle):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = BG_COLOR
    background.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = DARK_COLOR
    p.alignment = PP_ALIGN.CENTER

    sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(9), Inches(1))
    tf = sub_box.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(24)
    p.font.color.rgb = PRIMARY_COLOR
    p.alignment = PP_ALIGN.CENTER

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.5), Inches(4), Inches(3), Pt(4))
    bar.fill.solid()
    bar.fill.fore_color.rgb = PRIMARY_COLOR
    bar.line.fill.background()

def add_content_slide(prs, title, bullet_points):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = BG_COLOR
    background.line.fill.background()

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.2))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = PRIMARY_COLOR
    top_bar.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE_COLOR

    content_box = slide.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(8.8), Inches(5.5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, point in enumerate(bullet_points):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = "• " + point
        p.font.size = Pt(20)
        p.font.color.rgb = DARK_COLOR
        p.space_after = Pt(12)

def add_comparison_slide(prs, title, headers, rows):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)

    background = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = BG_COLOR
    background.line.fill.background()

    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.2))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = PRIMARY_COLOR
    top_bar.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = WHITE_COLOR

    table = slide.shapes.add_table(len(rows)+1, len(headers), Inches(0.5), Inches(1.5), Inches(9), Inches(4.5)).table

    for i, header in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = PRIMARY_COLOR
        para = cell.text_frame.paragraphs[0]
        para.font.size = Pt(16)
        para.font.bold = True
        para.font.color.rgb = WHITE_COLOR
        para.alignment = PP_ALIGN.CENTER

    for row_idx, row in enumerate(rows):
        for col_idx, val in enumerate(row):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = val
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT_GREEN
            para = cell.text_frame.paragraphs[0]
            para.font.size = Pt(14)
            para.font.color.rgb = DARK_COLOR
            para.alignment = PP_ALIGN.CENTER

prs = Presentation()
prs.slide_width = Inches(10)
prs.slide_height = Inches(7.5)

add_title_slide(prs,
    "LLM、Agent、SubAgent、MCP、Skill 的区别",
    "AI 架构演进与核心技术栈解析")

add_content_slide(prs, "LLM（大语言模型）", [
    "定义：基于大规模预训练的文本生成模型",
    "核心能力：文本生成、推理、总结、翻译",
    "代表模型：GPT-4、Claude、LLaMA、通义千问",
    "本质：被动接收输入、生成输出，无行动能力",
    "局限性：仅能处理语言，无法直接执行操作"
])

add_content_slide(prs, "Agent（智能体）", [
    "定义：LLM + 推理引擎 + 工具调用能力",
    "核心能力：自主规划、调用工具、执行多步骤任务",
    "关键组件：Memory（记忆）、Tools（工具）、Planning（规划）",
    "本质：LLM 的「行动升级」，从被动响应到主动执行",
    "典型框架：LangChain、AutoGPT、Claude Agent"
])

add_content_slide(prs, "SubAgent（子智能体）", [
    "定义：将复杂任务分解，由多个专业化 Agent 协同完成",
    "核心能力：任务拆解、并行执行、结果汇总",
    "典型场景：一个主 Agent 调度多个专业 SubAgent",
    "应用示例：搜索Agent、代码生成Agent、数据分析Agent",
    "本质：Agent 的「分工协作」模式"
])

add_content_slide(prs, "MCP（Model Context Protocol）", [
    "定义：Anthropic 提出的标准协议，连接 AI 与外部数据源/工具",
    "核心能力：统一接口访问数据库、文件系统、API 等外部资源",
    "解决的问题：每个工具需要独立 API → MCP 统一接入",
    "本质：AI 与外部世界的「标准化连接协议」",
    "类比：USB 接口 — 统一标准，随插即用"
])

add_content_slide(prs, "Skill（技能）", [
    "定义：Agent 或 SubAgent 可调用的具体能力单元",
    "核心能力：特定领域的专项功能",
    "示例技能：搜索技能、邮件发送技能、数据库查询技能",
    "与工具的关系：Skill 是能力的抽象，工具是 Skill 的具体实现",
    "本质：Agent 的「技能库」插件"
])

add_content_slide(prs, "五者关系图", [
    "【层级关系】LLM（底层基础）→ Agent（基于LLM行动）→ SubAgent（Agent分工）",
    "【连接层】MCP（连接外部资源的标准化协议）",
    "【能力层】Skill（Agent调用的具体能力单元）",
    "【比喻】LLM是大脑，Agent是行动者，SubAgent是团队",
    "          MCP是神经系统，Skill是手脚",
    "【协同示例】用户请求 → LLM理解 → Agent规划 →",
    "          SubAgent分解 → MCP接入资源 → Skill执行"
])

add_comparison_slide(prs, "核心区别对比表",
    ["维度", "LLM", "Agent", "SubAgent", "MCP", "Skill"],
    [
        ["定位", "基础模型", "行动实体", "任务分解", "连接协议", "能力单元"],
        ["决策", "被动生成", "主动规划", "分布式决策", "无", "无"],
        ["调用", "无", "调用工具/MCP", "被主Agent调度", "接入外部资源", "被Agent调用"],
        ["独立性", "独立存在", "依赖LLM", "依赖主Agent", "协议层", "依赖Agent"],
        ["输出", "文本/答案", "行动/结果", "子任务结果", "数据/状态", "技能执行结果"]
    ])

add_content_slide(prs, "实际应用示例", [
    "场景：用户说「帮我分析今年销售额并发送报告」",
    "",
    "LLM：理解用户意图、解析任务要求",
    "Agent：规划任务步骤（查询→分析→生成→发送）",
    "SubAgent：分解为专业子任务",
    "  └ 销售数据查询Agent | 图表生成Agent | 报告撰写Agent | 邮件发送Agent",
    "MCP：连接数据库（获取销售数据）、连接邮件系统",
    "Skill：数据库查询技能、图表生成技能、邮件发送技能",
    "",
    "最终：Agent 协调各组件完成「分析+报告+发送」全流程"
])

add_content_slide(prs, "总结", [
    "LLM 是基础 — 提供语言理解和生成能力",
    "Agent 是 LLM 的行动升级 — 赋予主动执行能力",
    "SubAgent 是复杂任务下的分工协作 — 分布式智能",
    "MCP 是标准化连接协议 — 统一接入外部资源",
    "Skill 是能力单元插件 — Agent 执行的具体技能",
    "",
    "五者共同构成现代 AI 应用的技术栈",
    "从「能说」到「能做」，从「单兵」到「协作」"
])

output_path = "D:/Program/Java/MyTest01/AI技术栈区别.pptx"
prs.save(output_path)
print("PPT 已生成: " + output_path)
