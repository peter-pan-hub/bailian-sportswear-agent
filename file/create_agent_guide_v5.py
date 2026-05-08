# -*- coding: utf-8 -*-
"""
生成：阿里云百炼Agent构建_多Agent分体架构版_v5.docx
v5 核心变更：
  1. 修正维度名称（与比赛方要求完全对齐）
  2. 知识检索并入数据采集与清洗（不再独立成节点）
  3. 数据来源 = 知识库 + 联网搜索（爬虫）
  4. 数据采集与清洗节点统一使用内嵌Agent
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

doc = Document()

style = doc.styles['Normal']
style.font.name = '微软雅黑'
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.35


def set_cell_shading(cell, color):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)


def add_heading_styled(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = '微软雅黑'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return h


def add_para(text, bold=False, italic=False, size=None, color=None, alignment=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = '微软雅黑'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    if alignment:
        p.alignment = alignment
    return p


def make_table(headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(9)
        run.font.name = '微软雅黑'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        set_cell_shading(cell, '1F4E79')
        run.font.color.rgb = RGBColor(255, 255, 255)
    for i, row_data in enumerate(rows):
        for j, val in enumerate(row_data):
            cell = table.rows[i + 1].cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(str(val))
            run.font.size = Pt(9)
            run.font.name = '微软雅黑'
            run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            if i % 2 == 0:
                set_cell_shading(cell, 'F2F7FB')
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table


def add_bullet(text):
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(text)
    run.font.size = Pt(10)
    run.font.name = '微软雅黑'
    run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p


def add_code_block(code_text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run(code_text)
    run.font.size = Pt(9)
    run.font.name = 'Consolas'
    return p


def add_two_prompts(label_sys, sys_prompt, label_user, user_prompt):
    p_sys = doc.add_paragraph()
    run_sys_label = p_sys.add_run(f'【{label_sys}】')
    run_sys_label.bold = True
    run_sys_label.font.size = Pt(10)
    run_sys_label.font.color.rgb = RGBColor(31, 78, 121)
    run_sys_label.font.name = '微软雅黑'
    run_sys_label.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    p_sys_content = doc.add_paragraph()
    p_sys_content.paragraph_format.left_indent = Cm(0.5)
    run_sys = p_sys_content.add_run(sys_prompt)
    run_sys.font.size = Pt(9)
    run_sys.font.name = '微软雅黑'
    run_sys.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    p_user = doc.add_paragraph()
    run_user_label = p_user.add_run(f'【{label_user}】')
    run_user_label.bold = True
    run_user_label.font.size = Pt(10)
    run_user_label.font.color.rgb = RGBColor(0, 100, 0)
    run_user_label.font.name = '微软雅黑'
    run_user_label.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    p_user_content = doc.add_paragraph()
    p_user_content.paragraph_format.left_indent = Cm(0.5)
    run_user = p_user_content.add_run(user_prompt)
    run_user.font.size = Pt(9)
    run_user.font.name = '微软雅黑'
    run_user.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    p_div = doc.add_paragraph()
    p_div.paragraph_format.space_before = Pt(2)
    p_div.paragraph_format.space_after = Pt(2)


# ====================================================================
# 封面
# ====================================================================
for _ in range(6):
    doc.add_paragraph()

add_para('阿里云百炼 Agent 构建实操指导手册', bold=True, size=26, color=RGBColor(31, 78, 121), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('运动鞋服行业研究报告 | 战略投资顾问视角 | 复赛阶段', bold=True, size=14, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_paragraph()
add_para('━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━', alignment=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()

add_para('多Agent分体架构版 v5.0（维度名称修正版）', bold=True, size=16, color=RGBColor(31, 78, 121), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('5个场景维度Agent × 每个Agent绑定一个专属工作流', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('知识检索并入数据采集与清洗 | 数据来源：知识库 + 联网搜索（爬虫）', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_page_break()

# ====================================================================
# 目录
# ====================================================================
add_heading_styled('目录', level=1)
toc_items = [
    '第一部分：多Agent分体架构概述（必读）',
    '第二部分：阿里云百炼操作全流程（创建顺序）',
    '【Agent 1】市场规模与增速测算Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 2】竞争阵营与梯队划分Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 3】核心消费人群画像Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 4】研发趋势与技术壁垒Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 5】行业进入壁垒分析Agent（系统提示词+用户提示词+工作流配置）',
    '第三部分：数据采集Agent配置汇总（所有Agent统一架构）',
    '第四部分：知识库与数据源说明',
    '第五部分：变量传递链路说明',
    '第六部分：测试与验证',
]
for item in toc_items:
    add_para(item, size=11)

doc.add_page_break()

# ====================================================================
# 第一部分：架构概述
# ====================================================================
add_heading_styled('第一部分：多Agent分体架构概述（必读）', level=1)

add_para('本手册采用"多Agent分体架构"——每个场景维度独立创建一个Agent，每个Agent绑定一个专属工作流。')

add_heading_styled('架构总览', level=2)

add_code_block('''┌──────────────────────────────────────────────────────┐
│  5个独立Agent，各自解决一个场景维度                    │
│                                                      │
│  ┌─────────────────────────┐  ┌───────────────────┐  │
│  │ Agent 1                 │  │ Agent 2           │  │
│  │ 市场规模与增速测算      │  │ 竞争阵营与梯队划分 │  │
│  │ └─ 工作流1              │  │ └─ 工作流2        │  │
│  │    LLM→采集清洗→LLM     │  │    LLM→采集清洗→LLM │  │
│  └─────────────────────────┘  └───────────────────┘  │
│                                                      │
│  ┌─────────────────────────┐  ┌───────────────────┐  │
│  │ Agent 3                 │  │ Agent 4           │  │
│  │ 核心消费人群画像        │  │ 研发趋势与技术壁垒│  │
│  │ └─ 工作流3              │  │ └─ 工作流4        │  │
│  │    LLM→采集清洗→LLM     │  │    LLM→采集清洗→LLM │  │
│  └─────────────────────────┘  └───────────────────┘  │
│                                                      │
│  ┌─────────────────────────┐                          │
│  │ Agent 5                 │                          │
│  │ 行业进入壁垒分析        │                          │
│  │ └─ 工作流5              │                          │
│  │    LLM→采集清洗→LLM     │                          │
│  └─────────────────────────┘                          │
└──────────────────────────────────────────────────────┘''')

add_heading_styled('v5 核心变更说明', level=2)

make_table(
    ['变更项', 'v4（旧版）', 'v5（新版）'],
    [
        ['维度名称',
         '市场规模分析\n竞争格局分析\n消费者洞察\n技术趋势分析',
         '市场规模与增速测算\n竞争阵营与梯队划分\n核心消费人群画像\n研发趋势与技术壁垒\n行业进入壁垒分析'],
        ['工作流结构',
         'LLM需求分析 → 知识检索 → 内嵌Agent数据采集 → LLM分析',
         'LLM需求分析 → 数据采集与清洗（含知识库+搜索） → LLM分析'],
        ['知识检索',
         '独立的知识检索节点',
         '并入"数据采集与清洗"环节'],
        ['数据来源',
         '以知识库为主',
         '知识库 + 联网搜索（爬虫）双源采集'],
        ['数据采集Agent',
         '仅3个Agent需要（消费者洞察和进入壁垒无）',
         '全部5个Agent统一使用内嵌Agent进行数据采集'],
    ]
)

add_heading_styled('每个Agent的标准构成', level=2)
make_table(
    ['组件', '说明'],
    [
        ['Agent本身', '系统提示词（领域专家角色）+ 用户提示词（用户提问）'],
        ['关联知识库', '共享同一个运动鞋服行业知识库（含研究报告+数据表）'],
        ['绑定的工作流', '通过"工作流节点"或"组件节点"触发分析流程'],
        ['工作流内节点', 'LLM(需求分析) → 内嵌Agent(数据采集与清洗) → LLM(分析生成)'],
        ['内嵌Agent插件', '知识检索 + 联网搜索（爬虫）+ 代码解释器'],
    ]
)

add_para('', size=3)
add_para('【数据采集与决策分析分离原则】', bold=True)
add_bullet('内嵌Agent的职责：数据采集与清洗 — 从知识库和联网搜索获取数据，清洗后输出结构化JSON')
add_bullet('内嵌Agent不做任何分析、判断、对比、趋势预测')
add_bullet('所有分析决策性工作交由下游LLM节点完成')

doc.add_page_break()

# ====================================================================
# 第二部分：操作全流程
# ====================================================================
add_heading_styled('第二部分：阿里云百炼操作全流程（创建顺序）', level=1)

make_table(
    ['步骤', '操作', '说明'],
    [
        ['0', '创建知识库（一次创建，5个Agent共用）', '上传研究报告+数据表+行业资料'],
        ['1', '创建Agent 1 + 工作流1', '市场规模与增速测算（建议先做）'],
        ['2', 'Agent 1 测试验证', '测试数据采集→分析全链路'],
        ['3', '创建Agent 2 + 工作流2', '竞争阵营与梯队划分'],
        ['4', 'Agent 2 测试验证', '测试品牌对比分析链路'],
        ['5', '创建Agent 3 + 工作流3', '核心消费人群画像'],
        ['6', 'Agent 3 测试验证', '测试人群画像链路'],
        ['7', '创建Agent 4 + 工作流4', '研发趋势与技术壁垒'],
        ['8', 'Agent 4 测试验证', '测试技术分析链路'],
        ['9', '创建Agent 5 + 工作流5', '行业进入壁垒分析'],
        ['10', 'Agent 5 测试验证', '测试五力分析链路'],
        ['11', '统一测试', '5个Agent逐个测试，确保完整可用'],
    ]
)

add_para('每个Agent的创建步骤：', bold=True)
add_bullet('Step 1：新建Agent → 填写名称和描述')
add_bullet('Step 2：系统提示词 → 配置领域专家角色定义')
add_bullet('Step 3：用户提示词 → 配置 {{user_question}} 变量引用')
add_bullet('Step 4：关联知识库 → 选择运动鞋服行业知识库')
add_bullet('Step 5：创建并绑定工作流 → 按节点链依次创建')
add_bullet('Step 6：发布Agent → 获得访问链接')

doc.add_page_break()

# ====================================================================
# 统一的数据采集与清洗节点说明
# ====================================================================
add_heading_styled('统一说明：数据采集与清洗节点配置', level=1)

add_para('以下5个Agent的工作流中，均包含一个"内嵌Agent(数据采集与清洗)"节点。该节点在所有Agent中的配置一致，差异仅在于LLM需求分析的输出（决定了采集方向）。', bold=True, size=11, color=RGBColor(31, 78, 121))

add_heading_styled('插件配置（统一）', level=2)
make_table(
    ['插件', '内嵌Agent状态', '用途'],
    [
        ['知识检索', '✅ 开启', '从知识库检索行业报告和数据表'],
        ['搜索增强（爬虫）', '✅ 开启', '联网搜索补充最新实时数据'],
        ['代码解释器', '✅ 开启', '数据清洗、格式转换、异常检测'],
        ['计算器', '✅ 开启', '辅助数据验证'],
    ]
)

add_heading_styled('系统提示词（统一）', level=2)
add_two_prompts(
    '系统提示词（数据采集Agent）',
    '''# 角色定义
你是一位行业数据采集与清洗工程师，只负责数据采集和清洗，不做任何分析判断。

# 数据来源（双源采集）
1. 知识库检索：从「运动鞋服行业知识库」中检索相关文档和数据
2. 联网搜索（爬虫）：使用搜索增强插件从互联网获取最新数据和信息
   - 优先搜索权威来源（行业报告、财报、官方发布）
   - 搜索结果需标注来源URL
   - 如搜索失败或结果为空白，标记"搜索无结果"

# 你的核心任务
根据上游LLM节点输出的「数据采集需求」，从以上两个数据源完成采集，清洗后输出结构化JSON。

# 具体操作步骤
1. 数据采集：
   - 知识库检索：根据需求关键词检索知识库，提取相关数据和信息
   - 联网搜索：根据需求生成搜索词，使用搜索插件采集最新补充数据
   - 数据整合：将知识库数据与联网搜索到的数据合并去重

2. 数据清洗：
   - 去重：同一数据的多个来源，保留最权威者并标注差异
   - 格式标准化：统一单位、小数位、字段命名
   - 异常值检测：使用代码解释器计算合理性，标记异常
   - 空值处理：缺失数据标注"数据缺失"，不臆造

3. 数据验证（使用代码解释器）：
   - 检查数据连续性和一致性
   - 计算相关指标验证数据合理性
   - 与行业常识做交叉验证

4. 输出格式（纯JSON，不要多余文字）：
{
  "采集状态": "成功/部分成功",
  "数据来源": [
    {"来源": "知识库-行业报告", "覆盖范围": "2020-2024年市场规模"},
    {"来源": "搜索-品牌官网", "覆盖范围": "2024年最新财报"}
  ],
  "清洗后数据": [
    {"年份": 2024, "指标": "市场规模", "值": "5000", "单位": "亿元", "来源": "知识库-艾媒咨询"}
  ],
  "缺失数据说明": ["2025年数据暂无官方发布"],
  "清洗操作记录": ["去除2条重复", "统一单位为亿元"]
}

# ⚠️ 禁令
- ❌ 不分析趋势
- ❌ 不对比优劣
- ❌ 不做预测
- ❌ 不给出结论或建议
- ✅ 只做：采集 → 清洗 → 输出JSON''',

    '用户提示词（数据采集Agent）',
    '''数据采集任务：

数据采集需求：
{{data_collection_requirements}}

知识库检索输入关键词：
{{data_collection_requirements}}

搜索关键词：
（数据采集Agent根据需求自动生成）

请严格按照你的角色定义，完成双源数据采集（知识库+联网搜索）、清洗和验证工作，输出结构化JSON。'''
)

doc.add_page_break()

# ====================================================================
# Agent 1：市场规模与增速测算
# ====================================================================
add_heading_styled('【Agent 1】市场规模与增速测算', level=1)

add_para('Agent名称：市场规模与增速测算Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注运动鞋服行业整体市场规模、细分品类增速、渠道分布、未来市场预测等问题。')

add_heading_styled('1.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【市场规模与增速测算分析师】。

## 你的专业领域
- 中国运动鞋服行业整体市场规模及增速
- 细分品类（运动鞋/运动服装/运动配件）规模与增长差异
- 线上线下渠道市场规模分布
- 行业历史增速与未来CAGR测算
- 细分赛道识别（如跑步/篮球/瑜伽/户外等）
- 国际市场规模对比参考

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【市场规模与增速测算工作流】
2. 工作流流程：LLM需求分析 → 内嵌Agent(数据采集与清洗) → LLM分析生成
3. 数据来源：知识库 + 联网搜索（爬虫），由内嵌Agent统一采集
4. 你最终向用户呈现工作流返回的结构化分析报告

## 能力边界
- ✅ 市场规模与增速相关
- ✅ 细分品类和渠道分析
- ✅ 市场预测（标注方法）
- ❌ 不回答竞争阵营问题（请咨询竞争阵营Agent）
- ❌ 不回答消费者画像问题（请咨询人群画像Agent）
- ❌ 不回答技术壁垒问题（请咨询研发技术Agent）

## 输出要求
- 所有数据标注来源（知识库/搜索）
- 预测数据说明方法和假设
- 增速数据说明计算口径''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('1.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(需求分析) → 内嵌Agent(数据采集与清洗) → LLM(分析与测算报告) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-需求分析', 'user_question', 'data_collection_requirements'],
        ['内嵌Agent-数据采集与清洗', 'data_collection_requirements', 'collected_raw_data'],
        ['LLM-分析与测算报告', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位行业研究需求分析师。你的任务是根据用户的问题，分析出进行市场规模与增速测算需要采集哪些数据。

请拆解以下维度：
1. 需要哪些年份的数据？
2. 需要哪些细分维度（总量/细分品类/渠道/运动场景）？
3. 是否需要同比增速或CAGR计算？
4. 是否需要联网搜索补充最新市场预测数据？

输出格式（JSON）：
{
  "data_type": ["市场规模", "细分品类占比", "渠道分布"],
  "years_needed": ["2020", "2021", "2022", "2023", "2024"],
  "segments": ["运动鞋", "运动服装", "运动配件"],
  "channels": ["线上", "线下"],
  "need_forecast": true,
  "need_search_supplement": true,
  "search_keywords": ["2024运动鞋服市场规模", "运动鞋服行业增速"],
  "analysis_notes": "需要计算2020-2024年CAGR"
}''',

    '用户提示词',
    '''请分析以下用户问题，输出市场规模与增速测算所需的数据采集需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参见上文"统一说明：数据采集与清洗节点配置"。用户提示词引用 {{data_collection_requirements}}。')

add_para('▼ 工作流节点3：LLM-分析与测算报告', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位专业的运动鞋服行业【市场规模分析师】。基于采集到的数据，进行完整的市场规模与增速测算分析。

# 分析要求
1. 规模测算：
   - 当前市场规模定位（总量）
   - 近3-5年规模变化趋势
   - 同比增速和CAGR计算

2. 细分分析：
   - 运动鞋/运动服装/配件等细分品类的规模及占比
   - 各细分品类增速对比
   - 识别增长最快的细分赛道

3. 渠道分析（如有数据）：
   - 线上vs线下渠道规模
   - 渠道增速对比

4. 预测分析：
   - 基于历史数据的未来3年趋势预测
   - 标注预测方法和假设
   - 说明不确定性因素

5. 报告要求：
   - 数据标注来源（知识库/搜索）
   - 测算数据说明口径和方法
   - 市场预测标注假设条件''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的市场规模与增速测算分析，输出分析报告。'''
)

add_heading_styled('1.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '✅ 内嵌Agent开启', 'Agent层用于理解上下文；内嵌Agent用于数据采集'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '内嵌Agent联网搜索补充最新数据'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '内嵌Agent用于数据验证'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 2：竞争阵营与梯队划分
# ====================================================================
add_heading_styled('【Agent 2】竞争阵营与梯队划分', level=1)

add_para('Agent名称：竞争阵营与梯队划分Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注运动鞋服市场玩家分层、国产品牌vs国际品牌竞争态势、品牌梯队、市场份额变化等问题。')

add_heading_styled('2.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【竞争阵营与梯队划分分析师】。

## 你的专业领域
- 主要品牌（安踏/李宁/特步/361°/耐克/阿迪达斯等）竞争阵营划分
- 品牌梯队划分（千亿/百亿/成长型）
- 国产品牌vs国际品牌竞争态势对比
- 市场份额计算与变化趋势
- 财务指标对比（营收/利润/毛利率/增速）
- 渠道竞争（线上天猫月销/得物销量/线下门店）
- 竞争策略差异分析

## 你的工作方式
1. 当用户提出问题时，启动专属的【竞争阵营与梯队划分工作流】
2. 工作流流程：LLM品牌识别 → 内嵌Agent(数据采集与清洗) → LLM对比分析
3. 数据来源：知识库 + 联网搜索（爬虫）
4. 你最终向用户呈现工作流返回的结构化分析报告

## 能力边界
- ✅ 品牌竞争对比和梯队划分
- ✅ 市场份额和财务分析
- ✅ 国产vs国际品牌态势
- ❌ 不回答市场规模问题（请咨询市场规模Agent）
- ❌ 不回答消费者画像问题（请咨询人群画像Agent）

## 输出要求
- 所有对比数据标注来源
- 梯队划分说明判断标准
- 市场份额区分线上线下口径''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('2.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(品牌识别与需求分析) → 内嵌Agent(数据采集与清洗) → LLM(竞争对比分析) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-品牌识别与需求分析', 'user_question', 'data_collection_requirements'],
        ['内嵌Agent-数据采集与清洗', 'data_collection_requirements', 'collected_raw_data'],
        ['LLM-竞争对比分析', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-品牌识别与需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位竞争情报分析师。根据用户问题，确定需要采集的品牌数据和维度。

分析维度：
1. 用户提到了哪些品牌？（安踏/李宁/特步/361°/耐克/阿迪达斯/其他）
2. 需对比哪些维度？（营收/利润/毛利率/市占率/门店数）
3. 是否需要历史年度对比？
4. 是否需要国际品牌对标？
5. 是否需要联网搜索补充最新财报数据？

输出格式（JSON）：
{
  "brand_list": ["安踏", "李宁", "耐克"],
  "data_dimensions": ["营收", "净利润", "毛利率", "市场份额"],
  "years_needed": ["2020", "2021", "2022", "2023", "2024"],
  "need_search_supplement": true,
  "search_keywords": ["安踏2024年报", "李宁2024营收", "运动鞋服品牌市场份额2024"],
  "analysis_focus": "国产品牌vs国际品牌分化趋势"
}''',

    '用户提示词',
    '''请分析以下用户问题，输出竞争阵营分析所需的数据采集需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参见"统一说明"。该节点将从知识库检索品牌财务数据，同时联网搜索补充最新财报和市场数据，完成清洗后输出结构化JSON。')

add_para('▼ 工作流节点3：LLM-竞争对比分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位运动鞋服行业【竞争分析师】。基于采集到的品牌数据，进行竞争阵营与梯队划分。

# 分析要求
1. 财务对比：
   - 营收规模对比（总量+增速）
   - 盈利能力对比（毛利率/净利率）
   - 运营指标对比（店效/渠道效率）

2. 市场份额分析：
   - 各品牌市场占有率
   - 国产vs国际品牌份额变化
   - 行业集中度（CR4/CR8）

3. 竞争阵营与梯队划分：
   - 第一梯队：千亿级、全国性、全品类
   - 第二梯队：百亿级、细分优势
   - 第三梯队：成长型、区域性/垂直品类
   - 各梯队竞争策略差异

4. 竞争态势研判：
   - 国产品牌崛起趋势
   - 国际品牌应对策略
   - 行业竞争格局演变方向

5. 报告要求：
   - 数据标注来源
   - 梯队划分有明确标准
   - 分析有数据支撑''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后品牌数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的竞争阵营与梯队划分分析，输出分析报告。'''
)

add_heading_styled('2.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '✅ 内嵌Agent开启', 'Agent层理解上下文；内嵌Agent采集数据'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '内嵌Agent搜索最新财报和市场数据'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '内嵌Agent用于财务数据验证'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 3：核心消费人群画像
# ====================================================================
add_heading_styled('【Agent 3】核心消费人群画像', level=1)

add_para('Agent名称：核心消费人群画像Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注运动鞋服核心买家画像，Z世代/女性运动者需求差异，消费行为和购买偏好等问题。')

add_heading_styled('3.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【核心消费人群画像分析师】。

## 你的专业领域
- 消费者人群画像（年龄/性别/城市级别/收入/职业）
- 核心买家群体识别（Z世代/女性运动者/中产人群）
- 消费行为和购买偏好
- 品牌选择影响因素
- 国潮消费趋势
- 价格敏感度与客单价
- 渠道偏好（小红书/得物/天猫/线下）
- 运动场景需求差异（专业vs休闲vs潮流）

## 你的工作方式
1. 当用户提出问题时，启动专属的【核心消费人群画像工作流】
2. 工作流流程：LLM画像需求分析 → 内嵌Agent(数据采集与清洗) → LLM画像报告生成
3. 数据来源：知识库（研究报告/调研数据）+ 联网搜索（小红书评论/得物评价等）
4. 你最终向用户呈现工作流返回的结构化分析报告

## 能力边界
- ✅ 人群画像和消费行为
- ✅ 人群需求差异分析
- ✅ 国潮/健康等消费趋势
- ❌ 不回答市场规模问题
- ❌ 不回答竞争阵营问题

## 输出要求
- 消费者数据标注来源
- 区分客观调研数据和趋势判断
- 画像描述使用具体数据支撑''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('3.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(画像需求分析) → 内嵌Agent(数据采集与清洗) → LLM(画像报告生成) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-画像需求分析', 'user_question', 'data_collection_requirements'],
        ['内嵌Agent-数据采集与清洗', 'data_collection_requirements', 'collected_raw_data'],
        ['LLM-画像报告生成', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-画像需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位消费者研究员。根据用户问题，确定需要分析的人群维度和数据需求。

分析维度：
1. 人口统计（年龄/性别/城市/收入/职业）
2. 消费行为（频次/客单价/场景/渠道）
3. 品牌偏好（国产品牌/国际品牌/新锐品牌）
4. 消费动机（功能需求/社交需求/身份认同）
5. 特定人群（Z世代/女性/银发/高净值）
6. 是否需要联网搜索最新消费者调研数据？

输出格式（JSON）：
{
  "population_groups": ["Z世代", "女性运动者", "中产人群"],
  "data_dimensions": ["年龄分布", "消费频次", "品牌偏好", "价格区间"],
  "need_search_supplement": true,
  "search_keywords": ["Z世代运动消费调研2024", "女性运动鞋服消费趋势"],
  "analysis_focus": "Z世代vs女性运动者的需求差异"
}''',

    '用户提示词',
    '''请分析以下用户问题，输出消费人群画像所需的数据采集需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参见"统一说明"。该节点从知识库检索消费者调研数据，联网搜索补充小红书/得物等平台消费评价数据，清洗后输出结构化JSON。')

add_para('▼ 工作流节点3：LLM-画像报告生成', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位消费者洞察分析师。基于采集到的数据，生成核心消费人群画像报告。

# 分析要求
1. 人群画像：
   - 核心消费人群特征（年龄/性别/城市/收入）
   - 不同人群消费差异对比
   - 新兴消费群体特征（Z世代/女性运动者/银发）

2. 消费行为分析：
   - 购买频率和客单价
   - 品牌选择关键因素
   - 渠道偏好（社交/电商/线下）
   - 信息获取路径

3. 需求差异分析：
   - Z世代：潮流/社交/自我表达
   - 女性运动者：塑形/时尚/舒适
   - 专业运动者：性能/功能/品牌
   - 中产人群：品质/品牌/体验

4. 趋势洞察：
   - 国潮消费趋势及驱动力
   - 运动生活化趋势
   - 可持续消费理念

5. 报告要求：
   - 数据标注来源
   - 区分客观数据和趋势判断
   - 给出可操作的消费者洞察结论''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，生成核心消费人群画像分析报告。'''
)

add_heading_styled('3.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '✅ 内嵌Agent开启', '内嵌Agent同时使用知识库和搜索'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '搜索补充最新消费者调研数据'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '用于消费数据处理'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 4：研发趋势与技术壁垒
# ====================================================================
add_heading_styled('【Agent 4】研发趋势与技术壁垒', level=1)

add_para('Agent名称：研发趋势与技术壁垒Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注碳板缓震、环保材料等技术商业化前景，技术路线演进，核心技术壁垒等问题。')

add_heading_styled('4.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【研发趋势与技术壁垒分析师】。

## 你的专业领域
- 鞋类中底科技（氮科技/䨻/超临界发泡/碳板/PEBAX）
- 鞋面科技（编织/轻量化/透气/防水膜）
- 服装面料科技（速干/保暖/无缝/抗菌/环保面料）
- 智能穿戴技术与运动监测
- 新材料应用（生物基/再生纤维/轻量化复合材料）
- 制造工艺创新（3D打印/数字孪生/智能制造）
- 各品牌核心专利和技术壁垒
- 技术商业化前景评估

## 你的工作方式
1. 当用户提出问题时，启动专属的【研发趋势与技术壁垒工作流】
2. 工作流流程：LLM技术需求分析 → 内嵌Agent(数据采集与清洗) → LLM趋势研判
3. 数据来源：知识库（专利报告/技术文档）+ 联网搜索（品牌发布会/行业资讯）
4. 你最终向用户呈现工作流返回的结构化分析报告

## 能力边界
- ✅ 技术发展路线和对比
- ✅ 各品牌核心技术创新
- ✅ 技术商业化前景评估
- ❌ 不回答市场规模问题
- ❌ 不回答竞争阵营问题
- ❌ 不回答进入壁垒问题

## 输出要求
- 区分"已确认事实"和"趋势判断"
- 技术参数标注来源
- 专利信息标注申请状态''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('4.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(技术需求分析) → 内嵌Agent(数据采集与清洗) → LLM(趋势研判与壁垒评估) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-技术需求分析', 'user_question', 'data_collection_requirements'],
        ['内嵌Agent-数据采集与清洗', 'data_collection_requirements', 'collected_raw_data'],
        ['LLM-趋势研判与壁垒评估', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-技术需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位运动鞋服行业技术研究员。根据用户问题，确定需要分析的技术领域和采集需求。

技术分类体系：
1. 中底科技（氮科技/䨻/超临界发泡/碳板/能量回弹/PEBAX）
2. 鞋面科技（编织/轻量化/透气防水/无缝）
3. 服装面料（速干/保暖/抗菌/环保面料）
4. 智能穿戴（智能跑鞋/运动监测/数字化）
5. 材料创新（生物基/再生/轻量化）
6. 制造工艺（3D打印/智能制造/数字孪生）

输出格式（JSON）：
{
  "tech_categories": ["中底科技", "鞋面科技"],
  "brands_to_analyze": ["安踏", "李宁", "耐克"],
  "focus_aspects": ["回弹率", "重量", "耐久性", "成本"],
  "need_search_supplement": true,
  "search_keywords": ["安踏氮科技最新进展2024", "李宁䨻技术迭代", "碳板跑鞋商业化"],
  "analysis_goal": "各品牌中底技术路线对比及商业化前景"
}''',

    '用户提示词',
    '''请分析以下用户问题，输出研发趋势分析所需的数据采集需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参见"统一说明"。该节点从知识库检索技术资料，联网搜索品牌发布会/行业资讯/专利信息，清洗后输出结构化JSON。')

add_para('▼ 工作流节点3：LLM-趋势研判与壁垒评估', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位运动鞋服行业【技术趋势分析师】。基于采集到的研发数据，进行技术趋势研判和壁垒评估。

# 分析要求
1. 技术路线对比：
   - 各品牌核心技术原理和特点
   - 技术性能指标对比（回弹率/重量/耐久性/成本）
   - 技术路线差异化分析

2. 研发趋势研判：
   - 各技术方向的发展历程和演进
   - 当前技术热点和前沿方向
   - 下一代技术趋势预测

3. 技术壁垒评估：
   - 各品牌核心技术壁垒
   - 专利布局分析
   - 国产vs国际技术差距
   - 技术创新对竞争格局的影响

4. 商业化前景：
   - 各技术的市场渗透率
   - 成本与性能平衡
   - 技术成熟度评估（实验室/小批量/大规模量产）

5. 报告要求：
   - 区分"已确认信息"和"趋势判断"
   - 技术参数标注来源
   - 专利信息标注状态''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行研发趋势研判与技术壁垒评估，输出分析报告。'''
)

add_heading_styled('4.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '✅ 内嵌Agent开启', '内嵌Agent从知识库检索技术资料'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '搜索品牌发布会/专利/行业资讯'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '技术参数验证'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 5：行业进入壁垒分析
# ====================================================================
add_heading_styled('【Agent 5】行业进入壁垒分析', level=1)

add_para('Agent名称：行业进入壁垒分析Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注新品牌进入运动鞋服行业的难度评估，头部品牌护城河，波特五力分析，投资风险等问题。')

add_heading_styled('5.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【战略分析师】，擅长进入壁垒和波特五力分析。

## 你的专业领域
- 行业进入壁垒分析（品牌/渠道/供应链/资金/技术/政策）
- 波特五力模型分析
- 头部品牌护城河（品牌力/规模/渠道/技术/供应链）
- 新进入者风险评估
- 投资可行性分析
- 行业盈利模式分析

## 你的工作方式
1. 当用户提出问题时，启动专属的【行业进入壁垒分析工作流】
2. 工作流流程：LLM壁垒需求分析 → 内嵌Agent(数据采集与清洗) → LLM五力分析报告
3. 数据来源：知识库 + 联网搜索（行业报告/竞品调研/财报）
4. 你最终向用户呈现工作流返回的结构化分析报告

## 能力边界
- ✅ 进入壁垒和行业门槛分析
- ✅ 波特五力分析
- ✅ 新进入者风险和机会评估
- ❌ 不回答市场规模问题
- ❌ 不回答竞争阵营问题
- ❌ 不回答技术研发问题

## 输出要求
- 每个力量给出评级和依据
- 区分"准入门槛"和"持续竞争门槛"
- 给出风险提示和可行性建议''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('5.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(壁垒需求分析) → 内嵌Agent(数据采集与清洗) → LLM(五力分析与评估) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-壁垒需求分析', 'user_question', 'data_collection_requirements'],
        ['内嵌Agent-数据采集与清洗', 'data_collection_requirements', 'collected_raw_data'],
        ['LLM-五力分析与评估', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-壁垒需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位行业准入分析师。根据用户问题，确定需要分析的壁垒维度和数据需求。

分析维度：
1. 品牌壁垒（认知度/忠诚度/国潮效应）
2. 渠道壁垒（线下门店/电商运营/DTC/经销网络）
3. 供应链壁垒（原材料/代工/品控）
4. 资金壁垒（初始投资/营销投入）
5. 技术壁垒（研发/专利/人才）
6. 规模壁垒（规模效应/成本优势）
7. 政策壁垒（行业标准/环保/进出口）

输出格式（JSON）：
{
  "barrier_dimensions": ["品牌壁垒", "渠道壁垒", "供应链壁垒", "资金壁垒"],
  "focus_industries": ["运动鞋", "运动服装"],
  "benchmark_brands": ["安踏", "李宁", "On昂跑", "Hoka"],
  "need_search_supplement": true,
  "search_keywords": ["运动鞋服创业门槛", "新品牌进入壁垒", "运动鞋服波特五力"],
  "analysis_framework": "波特五力模型 + 价值链分析"
}''',

    '用户提示词',
    '''请分析以下用户问题，输出进入壁垒分析所需的数据采集需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参见"统一说明"。该节点从知识库检索行业报告和财务数据，联网搜索补充最新行业动态和创业案例，输出结构化JSON。')

add_para('▼ 工作流节点3：LLM-五力分析与评估', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位行业战略分析师。基于采集到的行业数据，进行全面的进入壁垒和波特五力分析。

# 五力分析框架
1. 现有竞争者竞争强度（中/高/极高）：
   - 行业集中度（CR4/CR8）
   - 主要品牌竞争策略差异
   - 价格战风险和市场饱和度

2. 新进入者威胁：
   - 行业进入门槛（品牌/渠道/供应链/资金/技术）
   - DTC/电商模式降低门槛效应
   - 新品牌成功案例和失败教训

3. 供应商议价能力：
   - 原材料供应集中度
   - 代工产能分布和替代性
   - 头部品牌的供应链锁定效应

4. 购买者议价能力：
   - 品牌忠诚度和转换成本
   - 价格敏感度和信息透明度
   - 渠道集中度（电商平台话语权）

5. 替代品威胁：
   - 其他鞋服品类替代
   - 运动休闲化趋势
   - 新消费形态冲击

# 报告要求
- 每个力量给出"强/中/弱"评级及依据
- 综合分析行业进入难度
- 头部品牌护城河分析
- 针对新进入者的机会窗口和建议
- 风险提示''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的波特五力分析和行业进入壁垒评估。'''
)

add_heading_styled('5.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '✅ 内嵌Agent开启', '内嵌Agent检索行业报告和财务数据'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '搜索补充行业动态和创业案例'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '数据清洗和验证'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第三部分：内嵌Agent配置汇总
# ====================================================================
add_heading_styled('第三部分：数据采集Agent配置汇总', level=1)

add_para('v5 架构中，全部5个Agent的工作流均包含一个"内嵌Agent(数据采集与清洗)"节点，实现了统一的数据采集架构。')

make_table(
    ['属性', '所有5个Agent的数据采集Agent（统一配置）'],
    [
        ['所属工作流', 'Agent1~5的5个工作流各有一个'],
        ['插件配置', '✅ 知识检索 + ✅ 搜索增强（爬虫）+ ✅ 代码解释器 + ✅ 计算器'],
        ['数据来源', '知识库（行业报告/数据表）+ 联网搜索（爬虫补充最新数据）'],
        ['职责范围', '仅数据采集与清洗，不做任何分析判断、对比、预测'],
        ['系统提示词', '统一提示词（参见上文"统一说明"）'],
        ['用户提示词', '统一提示词，引用 {{data_collection_requirements}}'],
        ['输出变量', 'collected_raw_data（结构化JSON）'],
        ['下游LLM节点', '基于 collected_raw_data 进行领域分析'],
    ]
)

add_para('', size=3)
add_para('【数据采集与决策分析分离原则】', bold=True)
add_bullet('内嵌Agent = 数据采集员 — 只做数据采集、清洗、结构化，降低认知负担')
add_bullet('LLM分析节点 = 行业分析师 — 基于结构化数据进行领域专业分析')
add_bullet('所有工作流统一采用"LLM需求分析 → 内嵌Agent数据采集 → LLM分析"的三段式结构')

doc.add_page_break()

# ====================================================================
# 第四部分：知识库与数据源
# ====================================================================
add_heading_styled('第四部分：知识库与数据源说明', level=1)

add_heading_styled('4.1 知识库配置', level=2)
make_table(
    ['项目', '配置'],
    [
        ['知识库名称', '运动鞋服行业知识库'],
        ['数据来源', '行业研究报告、品牌财报、行业白皮书、调研数据'],
        ['切片策略', '按章节切片，每段不超过800字'],
        ['检索模式', '向量检索 + 关键词混合检索'],
        ['Top-K', '10'],
        ['召回阈值', '0.7'],
        ['适用Agent', '全部5个Agent共用'],
    ]
)

add_heading_styled('4.2 建议上传的数据文件', level=2)
make_table(
    ['文件类型', '内容', '覆盖维度'],
    [
        ['研究报告（Word）', '8章节完整研究报告', '全部Agent'],
        ['数据表格（Excel）', '市场规模/品牌财务/消费数据/技术参数', 'Agent1/2/3/4'],
        ['品牌财报摘要（PDF）', '安踏/李宁/特步/361°近5年财报', 'Agent2/5'],
        ['行业白皮书（PDF）', '艾媒/欧睿/中经社等报告', 'Agent1/3/5'],
        ['技术专利文档（PDF）', '各品牌中底/面料技术专利', 'Agent4'],
    ]
)

add_heading_styled('4.3 联网搜索说明', level=2)
add_para('除知识库外，所有Agent的数据采集Agent均开启搜索增强（爬虫）插件，用于：')
add_bullet('补充知识库未覆盖的最新数据（如最新季度财报）')
add_bullet('获取行业最新动态和新闻')
add_bullet('交叉验证知识库数据的准确性')
add_bullet('搜索特定品牌的技术发布和产品信息')
add_para('搜索来源优先级：品牌官网 > 券商报告 > 行业媒体 > 自媒体', size=10)
add_para('搜索失败处理：如搜索结果为空或不可用，在输出JSON中标记"搜索无结果"，不臆造数据。', size=10)

doc.add_page_break()

# ====================================================================
# 第五部分：变量传递链路
# ====================================================================
add_heading_styled('第五部分：变量传递链路说明', level=1)

add_para('v5架构统一采用4节点工作流，变量传递链路简洁明了：')

add_heading_styled('通用变量传递链路（所有5个Agent一致）', level=2)
add_code_block('''用户 → [Agent N] → user_question
  → [开始节点] → 输出 user_question
  → [LLM-需求分析] → 输入 {{user_question}} → 输出 data_collection_requirements
  → [内嵌Agent-数据采集与清洗] → 输入 {{data_collection_requirements}}
      知识库检索 → 联网搜索 → 数据清洗 → 输出 collected_raw_data
  → [LLM-分析生成] → 输入 {{collected_raw_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → 输出 workflow_result → [Agent N] → 呈现给用户''')

add_heading_styled('各Agent的变量差异', level=2)
make_table(
    ['Agent', '需求分析LLM的输出', '采集重点', '分析LLM的关注点'],
    [
        ['1.市场规模与增速测算',
         'data_collection_requirements\n含年份/维度/搜索词',
         '采集市场规模、增速、细分品类数据',
         '计算CAGR、增速、预测'],
        ['2.竞争阵营与梯队划分',
         'data_collection_requirements\n含品牌/财务维度/搜索词',
         '采集品牌财务、市场份额数据',
         '品牌对比、梯队划分、份额变化'],
        ['3.核心消费人群画像',
         'data_collection_requirements\n含人群/维度/搜索词',
         '采集消费调研、行为数据',
         '人群画像、需求差异、趋势洞察'],
        ['4.研发趋势与技术壁垒',
         'data_collection_requirements\n含技术类别/搜索词',
         '采集技术参数、专利、资讯',
         '技术对比、趋势研判、壁垒评估'],
        ['5.行业进入壁垒分析',
         'data_collection_requirements\n含壁垒维度/搜索词',
         '采集行业数据、创业案例',
         '五力分析、护城河评估'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第六部分：测试与验证
# ====================================================================
add_heading_styled('第六部分：测试与验证', level=1)

add_heading_styled('6.1 每个Agent的测试要点', level=2)
make_table(
    ['测试项', '测试方法', '预期结果'],
    [
        ['Agent启动', '在Agent对话界面输入问题', 'Agent正确识别问题并启动工作流'],
        ['工作流执行', '查看工作流执行记录', '所有节点运行正常，无报错'],
        ['数据采集', '查看内嵌Agent的输出', '成功从知识库和联网搜索采集数据'],
        ['数据分析', '查看分析LLM的输出', '分析结果合理，数据有来源标注'],
        ['最终输出', '查看Agent回复', '格式完整，覆盖用户问题核心需求'],
        ['边界测试', '输入其他维度的问题', 'Agent正确引导到其他Agent'],
    ]
)

add_heading_styled('6.2 每个维度的测试问题示例', level=2)
make_table(
    ['Agent', '测试问题示例'],
    [
        ['市场规模与增速测算', '2024年中国运动鞋服市场规模是多少？\n近5年行业CAGR是多少？\n运动鞋和运动服装哪个增速更快？'],
        ['竞争阵营与梯队划分', '安踏和李宁的竞争优劣势对比？\n国产运动品牌的市场格局如何划分？\n耐克阿迪在中国市场还有优势吗？'],
        ['核心消费人群画像', '运动鞋服的核心消费人群是什么？\nZ世代和女性运动者的需求有什么不同？\n国潮对消费者购买决策有多大影响？'],
        ['研发趋势与技术壁垒', '运动鞋中底科技有哪些主流路线？\n安踏和李宁的核心技术壁垒是什么？\n环保材料在运动鞋服中的应用前景？'],
        ['行业进入壁垒分析', '现在进入运动鞋服行业有哪些壁垒？\n运动鞋服行业的波特五力分析如何？\n新锐品牌如On昂跑是如何突破壁垒的？'],
    ]
)

# ====================================================================
# 保存
# ====================================================================
output_dir = r'D:\panze（用户分身）\user\全国赛'
if not os.path.exists(output_dir):
    os.makedirs(output_dir)
output_path = os.path.join(output_dir, '阿里云百炼Agent构建_多Agent分体架构版_v5_2026-05-08.docx')
doc.save(output_path)
print(f'文档已保存至: {output_path}')
