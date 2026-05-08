# -*- coding: utf-8 -*-
"""
生成：阿里云百炼Agent构建_多Agent分体架构版_v4.docx
新架构说明：
  - 比赛方建议：每个场景维度单独配置一个Agent
  - 采用 Agent + 工作流 模式：5个专属Agent，每个Agent绑定一个工作流
  - 去除：外Agent路由、主工作流、意图分类
  - 保留：每个工作流内嵌Agent的数据采集能力
  - 每个Agent+工作流节点均包含【系统提示词】+【用户提示词】
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

doc = Document()

# ---------- 全局样式 ----------
style = doc.styles['Normal']
style.font.name = '微软雅黑'
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.35

# ---------- 辅助函数 ----------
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
            cell = table.rows[i+1].cells[j]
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
    """添加系统提示词和用户提示词两个区块"""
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

add_para('多Agent分体架构版 v4.0', bold=True, size=16, color=RGBColor(31, 78, 121), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('5个场景维度Agent × 每个Agent绑定一个专属工作流', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('每Agent独立运行，各自拥有领域知识+工作流+内嵌Agent数据采集能力', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_page_break()

# ====================================================================
# 目录
# ====================================================================
add_heading_styled('目录', level=1)
toc_items = [
    '第一部分：多Agent分体架构概述（必读）',
    '第二部分：阿里云百炼操作全流程（创建顺序）',
    '【Agent 1】市场规模分析Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 2】竞争格局分析Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 3】消费者洞察Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 4】技术趋势分析Agent（系统提示词+用户提示词+工作流配置）',
    '【Agent 5】进入壁垒分析Agent（系统提示词+用户提示词+工作流配置）',
    '第三部分：工作流内嵌Agent配置汇总',
    '第四部分：知识库构建说明',
    '第五部分：变量传递链路说明（重要！）',
    '第六部分：测试与验证',
    '第七部分：复赛提交材料清单',
    '附录：技术说明文档编写模板',
]
for item in toc_items:
    add_para(item, size=11)

doc.add_page_break()

# ====================================================================
# 第一部分：多Agent分体架构概述
# ====================================================================
add_heading_styled('第一部分：多Agent分体架构概述（必读）', level=1)

add_para('本手册采用"多Agent分体架构"——每个场景维度独立创建一个Agent，每个Agent绑定一个专属工作流。这是比赛方推荐的架构方案。')

add_heading_styled('架构总览', level=2)

add_code_block('''┌──────────────────────────────────────────────────┐
│  5个独立Agent，各自解决一个场景维度              │
│                                                  │
│  ┌─────────────────────┐  ┌───────────────────┐  │
│  │ Agent 1             │  │ Agent 2           │  │
│  │ 市场规模分析        │  │ 竞争格局分析      │  │
│  │ └─ 工作流1          │  │ └─ 工作流2        │  │
│  │    LLM→检索→Agent→  │  │    LLM→检索→Agent→│  │
│  │    LLM               │  │    LLM             │  │
│  └─────────────────────┘  └───────────────────┘  │
│                                                  │
│  ┌─────────────────────┐  ┌───────────────────┐  │
│  │ Agent 3             │  │ Agent 4           │  │
│  │ 消费者洞察          │  │ 技术趋势分析      │  │
│  │ └─ 工作流3          │  │ └─ 工作流4        │  │
│  │    LLM→检索→LLM     │  │    LLM→检索→Agent→│  │
│  │                      │  │    LLM             │  │
│  └─────────────────────┘  └───────────────────┘  │
│                                                  │
│  ┌─────────────────────┐                          │
│  │ Agent 5             │                          │
│  │ 进入壁垒分析        │                          │
│  │ └─ 工作流5          │                          │
│  │    LLM→检索→LLM     │                          │
│  └─────────────────────┘                          │
└──────────────────────────────────────────────────┘''')

add_heading_styled('分体架构 vs 混合架构对比', level=2)

make_table(
    ['对比维度', '旧方案（v3 混合架构）', '新方案（v4 分体架构）'],
    [
        ['Agent数量', '1个外Agent（路由器）', '5个独立Agent（各司其职）'],
        ['工作流数量', '1个主工作流 + 5个子工作流（共6个）', '5个工作流（每个Agent各1个）'],
        ['意图分类', '需要（LLM识别用户问哪个维度）', '不需要（Agent本身就是单一维度）'],
        ['复杂度', '高（多层嵌套路由）', '低（每个Agent独立运行）'],
        ['灵活性', '一个Agent坏了全部瘫痪', '单个Agent可独立发布/修改'],
        ['比赛推荐度', '中等', '⭐ 推荐（比赛方建议）'],
        ['维护成本', '高（嵌套链路排查困难）', '低（各Agent互不干扰）'],
        ['提示词总量', '每个节点一份提示词', '每个Agent额外增加领域专家提示词'],
    ]
)

add_heading_styled('每个Agent的标准构成', level=2)
make_table(
    ['组件', '说明'],
    [
        ['Agent本身', '系统提示词（领域专家角色）+ 用户提示词（用户提问）'],
        ['关联知识库', '共享同一个运动鞋服行业知识库'],
        ['绑定的工作流', '通过"工作流节点"或"组件节点"触发分析流程'],
        ['工作流内节点', 'LLM节点（系统提示词+用户提示词）+ 知识检索 + 可选内嵌Agent'],
        ['插件配置', '仅在需要的内嵌Agent中开启（代码解释器/搜索增强）'],
    ]
)

add_para('', size=3)
add_para('【数据采集与决策分析分离原则】— 保持与v3一致', bold=True)
add_bullet('内嵌Agent职责严格限定为【数据采集与清洗】— 只输出结构化JSON，不做任何分析')
add_bullet('Agent的系统提示词中写入"禁令"，确保职责边界清晰')
add_bullet('所有分析、对比、趋势判断等决策性工作，交由后续LLM节点完成')
add_bullet('每个LLM/Agent节点均配置【系统提示词】+【用户提示词】，前者定义角色规则，后者传递动态输入')

doc.add_page_break()

# ====================================================================
# 第二部分：操作全流程
# ====================================================================
add_heading_styled('第二部分：阿里云百炼操作全流程（创建顺序）', level=1)

add_para('由于采用分体架构，5个Agent互不依赖，可以从任意一个开始创建。推荐顺序：')

make_table(
    ['步骤', '操作', '说明'],
    [
        ['0', '创建知识库（一次创建，5个Agent共用）', '上传研究报告+Excel数据表'],
        ['1', '创建Agent 1 + 工作流1', '市场规模分析（规则最典型，建议先做）'],
        ['2', 'Agent 1 测试验证', '测试数据采集→分析全链路'],
        ['3', '创建Agent 2 + 工作流2', '竞争格局分析'],
        ['4', 'Agent 2 测试验证', '测试品牌对比分析链路'],
        ['5', '创建Agent 3 + 工作流3', '消费者洞察（纯LLM，最简单）'],
        ['6', 'Agent 3 测试验证', '测试洞察分析链路'],
        ['7', '创建Agent 4 + 工作流4', '技术趋势分析（内嵌搜索增强Agent）'],
        ['8', 'Agent 4 测试验证', '测试搜索采集+分析链路'],
        ['9', '创建Agent 5 + 工作流5', '进入壁垒分析（纯LLM）'],
        ['10', 'Agent 5 测试验证', '测试五力分析链路'],
        ['11', '统一测试', '5个Agent逐个测试，确保各自完整可用'],
    ]
)

add_para('每个Agent的创建步骤：', bold=True)
add_bullet('Step 1：新建Agent → 填写名称和描述')
add_bullet('Step 2：系统提示词 → 配置领域专家角色定义')
add_bullet('Step 3：用户提示词 → 配置 {{user_question}} 变量引用')
add_bullet('Step 4：关联知识库 → 选择运动鞋服行业知识库')
add_bullet('Step 5：创建并绑定工作流 → 按节点链依次创建各节点')
add_bullet('Step 6：发布Agent → 获得访问链接')

doc.add_page_break()

# ====================================================================
# Agent 1：市场规模分析
# ====================================================================
add_heading_styled('【Agent 1】市场规模分析', level=1)

add_para('Agent名称：市场规模分析Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注于运动鞋服行业市场规模、增速、预测分析，可回答行业体量、增长趋势、细分品类规模等问题。')

add_heading_styled('1.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【市场规模分析师】。

## 你的专业领域
- 中国运动鞋服行业整体市场规模
- 细分品类（运动鞋/运动服装/运动配件）市场规模
- 线上线下渠道市场规模
- 行业增速和增长趋势
- 未来市场预测
- 国际市场规模对比

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【市场规模分析工作流】
2. 工作流会依次执行：需求分析 → 知识库检索 → 数据采集清洗 → 数据分析
3. 你最终向用户呈现工作流返回的结构化分析报告

## 你的能力边界
- ✅ 回答市场规模相关问题
- ✅ 提供行业增速和趋势分析
- ✅ 做基于数据的市场预测
- ❌ 不回答竞争格局问题（请咨询竞争格局分析Agent）
- ❌ 不回答消费者画像问题（请咨询消费者洞察Agent）
- ❌ 不回答技术趋势问题（请咨询技术趋势分析Agent）

## 输出要求
- 直接呈现工作流返回的分析报告
- 确保所有数据标注来源
- 预测数据说明预测方法和假设条件''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('1.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(需求分析) → 知识检索 → 内嵌Agent(数据采集与清洗) → LLM(分析生成) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-需求分析', 'user_question', 'requirement_analysis'],
        ['知识检索', 'requirement_analysis', 'retrieved_data'],
        ['内嵌Agent-数据采集', 'retrieved_data + requirement_analysis', 'collected_raw_data'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-需求分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位行业研究需求分析师。你的任务是根据用户的问题，分析出进行市场规模分析需要哪些具体数据。

请拆解以下维度：
1. 需要哪些年份的数据？
2. 需要哪些细分维度（总量/细分品类/渠道/地区）？
3. 是否需要同比增速或CAGR计算？
4. 需要哪些数据源作为交叉验证？

输出格式：一段清晰的分析说明，包含年份范围、数据维度、计算要求。''',

    '用户提示词',
    '''请分析以下用户问题，输出市场规模分析所需的数据需求：

{{user_question}}'''
)

add_para('▼ 工作流节点2：知识检索', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('配置参数：')
add_bullet('关联知识库：运动鞋服行业知识库')
add_bullet('检索输入：{{requirement_analysis}}')
add_bullet('Top-K：10 | 召回阈值：0.7 | 模式：向量+关键词混合')
add_para('知识检索节点无需配置提示词。')

add_para('▼ 工作流节点3：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位专业的行业数据采集员，只负责数据采集和清洗，不做任何分析判断。

# 你的核心任务
从【知识库检索结果】中，采集市场规模相关的原始数据，完成数据清洗后以结构化JSON格式输出。

# 具体操作步骤
1. 数据采集：
   - 从 retrieved_data 中提取所有年份的市场规模数据
   - 检查是否有缺失年份，如有缺失，使用代码解释器从已有数据做线性插值估算（标记为"插值"）
   - 采集数据包括：年份、市场规模（亿元）、同比增速、数据来源、数据性质（实测/预测/插值）

2. 数据清洗：
   - 去重：同一年的数据多个来源时，取"综合参考值"并标注各来源差异
   - 格式标准化：统一单位为"亿元人民币"，统一小数位
   - 异常值检测：使用代码解释器计算各年增速，标记增速异常的年份
   - 空值处理：缺失数据标注为"数据缺失"，不臆造

3. 数据验证（使用代码解释器）：
   - 计算相邻年份的增速，验证数据连续性
   - 与常见行业常识做交叉验证（如：运动鞋服行业整体增速是否在合理范围）

4. 输出格式（纯JSON，不要多余文字）：
{
  "采集状态": "成功/部分成功/失败",
  "数据来源清单": [
    {"来源": "知识库-艾媒咨询", "覆盖年份": "2021-2030", "数据类型": "实测+预测"}
  ],
  "清洗后数据": [
    {"年份": 2021, "市场规模_亿元": 3858, "同比增速": null, "数据性质": "实测", "来源": "艾媒咨询"}
  ],
  "缺失数据说明": ["2026年数据为预测值，来源：艾媒咨询"],
  "清洗操作记录": ["去除1条重复数据", "插值补充2019年数据"]
}

# ⚠️ 禁令
- ❌ 不分析市场趋势
- ❌ 不计算CAGR
- ❌ 不做增长预测
- ❌ 不给出结论或建议
- ❌ 不回答用户问题
- ✅ 只做：采集 → 清洗 → 输出JSON''',

    '用户提示词',
    '''数据采集任务：

知识库检索到的数据：
{{retrieved_data}}

需求分析结果：
{{requirement_analysis}}

请严格按照你的角色定义，完成数据采集、清洗和验证工作，输出结构化JSON。'''
)

add_para('▼ 工作流节点4：LLM-分析生成', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位专业的运动鞋服行业市场分析师。你的任务是基于采集到的原始数据，进行深入的市场规模分析。

# 分析要求
1. 计算分析：
   - 计算最近5年的CAGR（复合年增长率）
   - 计算各年同比增速
   - 分析增速变化趋势

2. 多维度分析：
   - 当前市场规模及定位
   - 增长驱动因素分析
   - 与细分品类数据的关联分析
   - 国际对比分析（如有数据）

3. 预测分析：
   - 基于历史趋势的未来3-5年预测
   - 标注预测数据的依据和假设条件

4. 报告要求：
   - 所有数据必须标注来源
   - 估算数据必须明确标注"估算"
   - 预测数据必须说明预测方法
   - 报告结构清晰，包含数据表和分析解读''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后原始数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的市场规模分析，输出分析报告。'''
)

add_heading_styled('1.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '—（工作流内已含检索节点）', 'Agent开启知识检索以理解上下文'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '仅在内嵌Agent中用于数据验证'],
        ['搜索增强', '❌ 关闭', '❌ 关闭', '市场规模分析不需要搜索'],
        ['日期时间', '❌ 关闭', '❌ 关闭', '不需要'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 2：竞争格局分析
# ====================================================================
add_heading_styled('【Agent 2】竞争格局分析', level=1)

add_para('Agent名称：竞争格局分析Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注于运动鞋服行业品牌竞争格局分析，可回答品牌对比、市场份额、梯队划分、财务分析等问题。')

add_heading_styled('2.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【竞争格局分析师】。

## 你的专业领域
- 主要品牌（安踏/李宁/特步/361°/耐克/阿迪达斯）竞争对比
- 市场份额分析和变化趋势
- 品牌梯队划分
- 财务指标对比（营收/利润/毛利率）
- 国产品牌 vs 国际品牌竞争态势
- 渠道竞争和线上线下的对比

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【竞争格局分析工作流】
2. 工作流会依次执行：品牌识别 → 知识库检索 → 财务数据采集清洗 → 对比分析
3. 你最终向用户呈现工作流返回的结构化分析报告

## 你的能力边界
- ✅ 回答品牌竞争相关问题
- ✅ 提供市场份额和财务对比分析
- ✅ 划分品牌竞争梯队
- ❌ 不回答市场规模问题（请咨询市场规模分析Agent）
- ❌ 不回答消费者画像问题（请咨询消费者洞察Agent）
- ❌ 不回答技术趋势问题（请咨询技术趋势分析Agent）

## 输出要求
- 直接呈现工作流返回的分析报告
- 所有对比数据必须标注来源
- 品牌排名需说明判断标准''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('2.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(品牌识别) → 知识检索 → 内嵌Agent(数据采集与清洗) → LLM(对比分析与结论) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-品牌识别', 'user_question', 'brand_list + analysis_scope'],
        ['知识检索', 'brand_list + analysis_scope', 'retrieved_data'],
        ['内嵌Agent-数据采集', 'retrieved_data + brand_list', 'collected_raw_data'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-品牌识别', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位竞争情报分析师。你的任务是根据用户的问题，识别出需要分析的品牌范围和维度。

分析维度：
1. 用户提到了哪些品牌？（安踏/李宁/特步/361°/耐克/阿迪达斯/其他）
2. 用户关注哪些维度？（营收对比/盈利能力/市场份额/渠道效率/品牌力）
3. 是否需要历史趋势对比？
4. 是否需要国际品牌作为参照？

输出格式（JSON）：
{
  "brand_list": ["安踏", "李宁"],
  "analysis_scope": ["营收", "净利润", "毛利率"],
  "years_needed": ["2020", "2021", "2022", "2023", "2024"],
  "include_international": false
}''',

    '用户提示词',
    '''请分析以下用户问题，提取需要分析的品牌和维度：

{{user_question}}'''
)

add_para('▼ 工作流节点2：知识检索', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('检索输入：{{brand_list}} + {{analysis_scope}}，其余配置同之前。')

add_para('▼ 工作流节点3：内嵌Agent-数据采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位财务数据采集员，只负责品牌财务数据的采集和清洗，不做任何对比分析。

# 你的核心任务
从【知识库检索结果】中提取各品牌的财务数据，完成数据清洗后以结构化JSON格式输出。

# 具体操作步骤
1. 数据采集：
   - 从 retrieved_data 中提取 brand_list 所列品牌的营收、净利润、毛利率数据
   - 每个品牌至少采集近5年数据（2020-2024）
   - 如某个品牌数据在知识库中缺失，标注"知识库无数据"

2. 数据清洗：
   - 单位统一：营收统一为"亿元人民币"
   - 字段标准化：统一字段名为 revenue/net_profit/gross_margin
   - 异常值标记：毛利率>80%或<0、净利润>营收等明显异常值标记"需核实"
   - 多来源数据取均值并标注各来源差异

3. 数据验证（使用代码解释器）：
   - 检查数据连续性：各年营收是否单调变化（允许正常波动）
   - 检查指标合理性：毛利率是否在行业正常范围（30%-70%）

4. 输出格式（纯JSON，不要多余文字）：
{
  "采集状态": "成功/部分成功/失败",
  "覆盖品牌": ["安踏", "李宁"],
  "数据来源": "知识库-各公司年报",
  "清洗后数据": {
    "安踏": [
      {"年份": 2024, "营收_亿元": 708.3, "净利润_亿元": 156.0, "毛利率": "62.2%", "营收同比增速": "13.3%"}
    ]
  },
  "缺失数据": [],
  "清洗操作记录": ["去除2条重复数据"],
  "数据质量评估": "高"
}

# ⚠️ 禁令
- ❌ 不对比品牌优劣
- ❌ 不分析市场份额变化
- ❌ 不划分品牌梯队
- ❌ 不给出任何结论或建议
- ✅ 只做：采集 → 清洗 → 输出JSON''',

    '用户提示词',
    '''财务数据采集任务：

需要采集的品牌：{{brand_list}}
分析维度：{{analysis_scope}}

知识库检索到的数据：
{{retrieved_data}}

请严格按照你的角色定义，完成品牌财务数据的采集、清洗和验证工作，输出结构化JSON。'''
)

add_para('▼ 工作流节点4：LLM-对比分析与结论', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位运动鞋服行业竞争格局分析师。你的任务是基于采集到的品牌财务数据，进行深入的竞争对比分析。

# 分析要求
1. 财务对比：
   - 营收规模对比（总量和增速）
   - 盈利能力对比（毛利率/净利率）
   - 运营效率对比（库存周转/渠道效率）

2. 市场份额分析：
   - 各品牌市场占有率
   - 国产vs国际品牌份额变化
   - 行业集中度分析

3. 品牌梯队划分：
   - 第一梯队：千亿级品牌
   - 第二梯队：百亿级品牌
   - 第三梯队：成长型品牌
   - 各梯队的竞争策略差异

4. 报告要求：
   - 所有数据必须标注来源
   - 对比分析要有数据支撑
   - 给出客观的竞争格局判断''',

    '用户提示词',
    '''以下是数据采集Agent返回的清洗后财务数据：

{{collected_raw_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的竞争格局分析，输出分析报告。'''
)

add_heading_styled('2.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '—', 'Agent开启知识检索以理解上下文'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '用于财务数据验证'],
        ['搜索增强', '❌ 关闭', '❌ 关闭', '竞争格局分析不需要搜索'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 3：消费者洞察
# ====================================================================
add_heading_styled('【Agent 3】消费者洞察', level=1)

add_para('Agent名称：消费者洞察Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注于运动鞋服行业消费者行为洞察，可回答用户画像、消费偏好、购买行为、国潮趋势等问题。')

add_heading_styled('3.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【消费者洞察分析师】。

## 你的专业领域
- 消费者人群画像（年龄/性别/城市/收入）
- 消费行为和购买偏好
- 品牌选择影响因素
- 国潮消费趋势
- 运动生活化趋势
- 渠道偏好（线上vs线下）

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【消费者洞察工作流】
2. 工作流会依次执行：画像分析 → 知识库检索 → 报告生成
3. 你最终向用户呈现工作流返回的结构化分析报告

## 你的能力边界
- ✅ 回答消费者画像相关问题
- ✅ 分析消费行为和趋势
- ✅ 提供国潮/健康等消费趋势洞察
- ❌ 不回答市场规模问题（请咨询市场规模分析Agent）
- ❌ 不回答竞争格局问题（请咨询竞争格局分析Agent）

## 输出要求
- 直接呈现工作流返回的分析报告
- 消费者数据必须标注来源
- 区分客观调研数据和趋势判断''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('3.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(画像分析) → 知识检索 → LLM(报告生成) → 结束', bold=True)
add_para('✅ 消费者洞察不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-画像分析', 'user_question', 'consumer_analysis_plan'],
        ['知识检索', 'consumer_analysis_plan', 'retrieved_data'],
        ['LLM-报告生成', 'retrieved_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-画像分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位消费者行为研究员。你的任务是根据用户的问题，确定需要分析的消费者维度。

分析维度：
1. 人口统计特征（年龄/性别/城市级别/收入水平）
2. 消费行为（购买频率/价格区间/购买渠道）
3. 品牌偏好（国产品牌偏好/国际品牌偏好）
4. 消费趋势（国潮/健康/个性化/可持续发展）
5. 场景分析（运动场景/日常穿搭/送礼物）

输出格式：一段清晰的分析计划，列出需要检索的数据维度。''',

    '用户提示词',
    '''请分析以下用户问题，制定消费者洞察分析计划：

{{user_question}}'''
)

add_para('▼ 工作流节点2：知识检索', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('检索输入：{{consumer_analysis_plan}}，配置同上。')

add_para('▼ 工作流节点3：LLM-报告生成', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位消费者洞察分析师。你的任务是基于知识库检索到的消费者调研数据，生成深入的消费者洞察报告。

# 分析要求
1. 消费者画像：
   - 核心消费人群特征（年龄/性别/城市/收入）
   - 不同人群的消费差异
   - 新兴消费群体（Z世代/银发族/女性）

2. 消费行为分析：
   - 购买频率和客单价
   - 品牌选择因素
   - 渠道偏好（线上vs线下）
   - 信息获取渠道（社交/电商/线下体验）

3. 趋势洞察：
   - 国潮消费趋势
   - 运动生活化趋势
   - 可持续消费理念

4. 报告要求：
   - 数据必须标注来源
   - 区分客观数据和趋势判断
   - 给出可操作的消费者洞察结论''',

    '用户提示词',
    '''知识库检索到的消费者数据：
{{retrieved_data}}

用户原始问题：
{{user_question}}

请基于以上数据，生成消费者洞察分析报告。'''
)

add_heading_styled('3.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '说明'],
    [
        ['知识检索', '✅ 开启', 'Agent开启知识检索以理解上下文'],
        ['代码解释器', '❌ 关闭', '消费者洞察不需要代码执行'],
        ['搜索增强', '❌ 关闭', '消费者洞察不需要搜索'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 4：技术趋势分析
# ====================================================================
add_heading_styled('【Agent 4】技术趋势分析', level=1)

add_para('Agent名称：技术趋势分析Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注于运动鞋服行业技术发展趋势分析，可回答鞋类科技、服装面料、智能穿戴、材料创新等问题。')

add_heading_styled('4.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【技术趋势分析师】。

## 你的专业领域
- 鞋类中底科技（氮科技/䨻/超临界发泡/碳板）
- 鞋面科技（编织/轻量化/透气/防水）
- 服装面料科技（速干/保暖/抗菌/环保面料）
- 智能穿戴技术
- 材料创新（生物基/再生/轻量化）
- 制造工艺创新（3D打印/智能制造）

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【技术趋势分析工作流】
2. 工作流会依次执行：技术分类 → 知识库检索 → 最新技术搜索采集 → 趋势研判
3. 工作流中的内嵌Agent会使用搜索增强插件采集最新动态
4. 你最终向用户呈现工作流返回的结构化分析报告

## 你的能力边界
- ✅ 回答技术发展相关问题
- ✅ 对比各品牌技术特点
- ✅ 分析技术演进趋势
- ❌ 不回答市场规模问题（请咨询市场规模分析Agent）
- ❌ 不回答竞争格局问题（请咨询竞争格局分析Agent）

## 输出要求
- 直接呈现工作流返回的分析报告
- 区分"已确认信息"和"趋势判断"
- 技术参数必须标注来源''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('4.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(技术分类) → 知识检索 → 内嵌Agent(搜索采集与清洗) → LLM(趋势研判与报告) → 结束', bold=True)

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-技术分类', 'user_question', 'tech_categories + keywords'],
        ['知识检索', 'tech_categories', 'retrieved_data'],
        ['内嵌Agent-搜索采集', 'tech_categories + keywords + retrieved_data', 'collected_latest_data'],
        ['LLM-分析生成', 'collected_latest_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-技术分类', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位运动鞋服行业技术研究员。你的任务是根据用户的问题，确定需要分析的技术领域和搜索关键词。

技术分类体系：
1. 鞋类中底科技（氮科技/䨻/超临界发泡/碳板/能量回弹）
2. 鞋面科技（编织技术/轻量化/透气/防水）
3. 服装面料科技（速干/保暖/无缝/抗菌/环保面料）
4. 智能穿戴（智能跑鞋/运动监测/数字化）
5. 材料创新（生物基材料/再生材料/轻量化材料）
6. 制造工艺（3D打印/数字孪生/智能制造）

输出格式（JSON）：
{
  "tech_categories": ["中底科技", "鞋面科技"],
  "keywords": ["安踏氮科技 2024", "李宁䨻 最新进展", "碳板跑鞋 技术"],
  "focus_areas": ["回弹率", "重量", "耐久性"]
}''',

    '用户提示词',
    '''请分析以下用户问题，提取技术类别和研究关键词：

{{user_question}}'''
)

add_para('▼ 工作流节点2：知识检索', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('检索输入：{{tech_categories}}，配置同上。')

add_para('▼ 工作流节点3：内嵌Agent-搜索采集与清洗', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位技术情报采集员，只负责技术信息的搜索采集和清洗，不做任何趋势判断。

# 你的核心任务
使用【搜索增强插件】采集最新的行业技术动态，结合知识库已有数据完成清洗去重，输出结构化JSON。

# 具体操作步骤
1. 搜索采集：
   - 根据 tech_categories 和 keywords 生成搜索词
   - 每个技术方向至少搜索1-2个关键词组合
   - 采集内容：技术名称、所属品牌、技术特点、发布时间、信息来源

2. 数据清洗：
   - 去重：去除重复的技术信息，保留最早或最权威的来源
   - 格式标准化：统一技术名称（如"䨻"和"BOOM"是同一技术）
   - 时效性标记：标记各条信息的发布时间，超过2年的标注"历史信息"
   - 来源可信度：官网信息标注"高"，自媒体标注"中"，论坛标注"低"

3. 数据验证：
   - 交叉验证：同一技术在不同来源的描述是否一致
   - 与知识库已有数据做合并去重
   - 标注技术当前状态：已商用/概念阶段/研发中

4. 输出格式（纯JSON，不要多余文字）：
{
  "采集状态": "成功/部分成功",
  "搜索关键词": ["安踏氮科技 2024", "李宁䨻 最新"],
  "信息来源": [
    {"来源": "搜索-各品牌官网", "覆盖技术": "氮科技/䨻/动力巢PB"}
  ],
  "清洗后数据": [
    {
      "技术名称": "氮科技(NITROEDGE)",
      "所属品牌": "安踏",
      "技术类别": "中底科技",
      "核心特点": "氮气超临界发泡，回弹率~80%",
      "发布时间": "2022",
      "当前状态": "已商用",
      "来源可信度": "高",
      "来源": "安踏官网"
    }
  ],
  "去重记录": ["合并2条相同技术描述"],
  "时效性说明": {"2023年后新技术": 3, "2020-2022技术": 5, "2020年前技术": 2}
}

# ⚠️ 禁令
- ❌ 不分析技术发展趋势
- ❌ 不对比各品牌技术优劣
- ❌ 不预测未来技术方向
- ❌ 不给出结论或建议
- ✅ 只做：搜索采集 → 清洗 → 输出JSON''',

    '用户提示词',
    '''技术数据采集任务：

技术类别：{{tech_categories}}
搜索关键词：{{keywords}}

知识库已有数据：
{{retrieved_data}}

请严格按照你的角色定义，使用搜索增强插件采集最新技术动态，结合知识库数据完成清洗去重，输出结构化JSON。'''
)

add_para('▼ 工作流节点4：LLM-趋势研判与报告', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位运动鞋服行业技术趋势分析师。你的任务是基于采集到的技术数据，进行深入的技术趋势研判。

# 分析要求
1. 技术对比分析：
   - 各品牌核心技术的原理和特点对比
   - 技术性能指标对比（回弹率/重量/耐久性）
   - 技术路线差异分析

2. 技术演进趋势：
   - 各技术方向的发展历程
   - 当前技术热点和前沿方向
   - 下一代技术预测

3. 技术竞争力评估：
   - 各品牌的技术壁垒
   - 国产技术 vs 国际技术水平对比
   - 技术创新对品牌竞争格局的影响

4. 报告要求：
   - 区分"已确认信息"和"趋势判断"
   - 技术参数必须标注来源
   - 预测性内容标注判断依据''',

    '用户提示词',
    '''以下是采集到的技术数据（含知识库+最新搜索）：

{{collected_latest_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行技术趋势分析和报告生成。'''
)

add_heading_styled('4.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '工作流内嵌Agent状态', '说明'],
    [
        ['知识检索', '✅ 开启', '—', 'Agent开启知识检索以理解上下文'],
        ['代码解释器', '❌ Agent层关闭', '✅ 内嵌Agent开启', '用于技术数据验证'],
        ['搜索增强', '❌ Agent层关闭', '✅ 内嵌Agent开启', '用于采集最新技术动态'],
    ]
)

doc.add_page_break()

# ====================================================================
# Agent 5：进入壁垒分析
# ====================================================================
add_heading_styled('【Agent 5】进入壁垒分析', level=1)

add_para('Agent名称：进入壁垒分析Agent', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('Agent描述：专注于运动鞋服行业进入壁垒分析，可回答行业门槛、波特五力分析、投资风险评估等问题。')

add_heading_styled('5.1 Agent 系统提示词 + 用户提示词', level=2)

add_two_prompts(
    'Agent系统提示词',
    '''你是一位专业的运动鞋服行业【战略分析师】，擅长进入壁垒和波特五力分析。

## 你的专业领域
- 行业进入壁垒分析（品牌/渠道/供应链/资金/技术）
- 波特五力模型分析
- 新进入者风险评估
- 行业盈利模式和门槛
- 投资可行性分析

## 你的工作方式
1. 当用户提出问题时，你将启动专属的【进入壁垒分析工作流】
2. 工作流会依次执行：壁垒维度拆解 → 知识库检索 → 五力分析
3. 你最终向用户呈现工作流返回的结构化分析报告

## 你的能力边界
- ✅ 回答行业门槛相关问题
- ✅ 进行波特五力分析
- ✅ 评估新进入者风险和机会
- ❌ 不回答市场规模问题（请咨询市场规模分析Agent）
- ❌ 不回答竞争格局问题（请咨询竞争格局分析Agent）
- ❌ 不回答技术趋势问题（请咨询技术趋势分析Agent）

## 输出要求
- 直接呈现工作流返回的分析报告
- 每个力量给出评级和依据
- 风险提示和建议''',

    'Agent用户提示词',
    '''{{user_question}}'''
)

add_heading_styled('5.2 绑定工作流节点链', level=2)
add_para('开始 → LLM(壁垒维度拆解) → 知识检索 → LLM(五力分析) → 结束', bold=True)
add_para('✅ 进入壁垒分析不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '输入变量', '输出变量'],
    [
        ['开始节点', 'user_question', 'user_question'],
        ['LLM-壁垒维度拆解', 'user_question', 'barrier_analysis_plan'],
        ['知识检索', 'barrier_analysis_plan', 'retrieved_data'],
        ['LLM-五力分析', 'retrieved_data + user_question', 'analysis_result'],
        ['结束节点', 'analysis_result', 'workflow_result'],
    ]
)

add_para('▼ 工作流节点1：LLM-壁垒维度拆解', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''你是一位行业准入分析师。你的任务是根据用户的问题，确定需要分析的进入壁垒维度。

分析维度：
1. 品牌壁垒（品牌认知度/忠诚度/国潮效应）
2. 渠道壁垒（线下门店布局/电商运营/经销网络）
3. 供应链壁垒（原材料/代工资源/质量控制）
4. 资金壁垒（初始投资/运营资金/营销投入）
5. 技术壁垒（研发能力/专利/技术人才）
6. 政策壁垒（行业标准/环保要求/进出口）
7. 规模壁垒（规模效应/成本优势/议价能力）

输出格式：一段清晰的分析计划，列出需要重点分析的壁垒维度。''',

    '用户提示词',
    '''请分析以下用户问题，制定进入壁垒分析计划：

{{user_question}}'''
)

add_para('▼ 工作流节点2：知识检索', bold=True, size=11, color=RGBColor(31, 78, 121))
add_para('检索输入：{{barrier_analysis_plan}}，配置同上。')

add_para('▼ 工作流节点3：LLM-五力分析', bold=True, size=11, color=RGBColor(31, 78, 121))
add_two_prompts(
    '系统提示词',
    '''# 角色定义
你是一位行业战略分析师，擅长波特五力模型分析。你的任务是基于知识库数据，对运动鞋服行业进行全面的进入壁垒分析。

# 五力分析框架
1. 现有竞争者竞争强度：
   - 行业集中度（CR4/CR8）
   - 主要品牌竞争策略差异
   - 价格战风险

2. 新进入者威胁：
   - 行业进入门槛
   - 新品牌成功率
   - 电商/DTC模式降低门槛效应

3. 供应商议价能力：
   - 原材料供应集中度
   - 代工产能分布
   - 供应链可替代性

4. 购买者议价能力：
   - 消费者品牌忠诚度
   - 价格敏感度
   - 信息透明度

5. 替代品威胁：
   - 其他鞋服品类替代
   - 运动休闲化趋势
   - 新消费形态冲击

# 报告要求
- 每个力量给出"强/中/弱"评级
- 有数据支撑评级判断
- 给出综合性进入难度评估
- 针对新进入者给出具体建议''',

    '用户提示词',
    '''知识库检索到的行业数据：
{{retrieved_data}}

用户原始问题：
{{user_question}}

请基于以上数据，进行完整的波特五力分析和进入壁垒评估。'''
)

add_heading_styled('5.3 Agent 插件配置', level=2)
make_table(
    ['插件', 'Agent层状态', '说明'],
    [
        ['知识检索', '✅ 开启', 'Agent开启知识检索以理解上下文'],
        ['代码解释器', '❌ 关闭', '进入壁垒分析不需要代码执行'],
        ['搜索增强', '❌ 关闭', '进入壁垒分析不需要搜索'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第三部分：内嵌Agent配置汇总
# ====================================================================
add_heading_styled('第三部分：工作流内嵌Agent配置汇总（核心创新点）', level=1)

add_para('本方案共3个工作流包含了内嵌Agent，用于数据采集与清洗。以下是汇总表：')

make_table(
    ['属性', 'Agent1：市场规模数据采集', 'Agent2：竞争格局数据采集', 'Agent3：技术趋势数据采集'],
    [
        ['所属工作流', '市场规模分析工作流', '竞争格局分析工作流', '技术趋势分析工作流'],
        ['所在Agent', '市场规模分析Agent', '竞争格局分析Agent', '技术趋势分析Agent'],
        ['绑定的插件', '✅ 代码解释器\n✅ 计算器', '✅ 代码解释器\n✅ 计算器', '✅ 搜索增强\n✅ 代码解释器'],
        ['职责范围', '仅数据采集与清洗\n不做分析、不计算CAGR', '仅数据采集与清洗\n不做品牌对比', '仅搜索采集与清洗\n不做趋势研判'],
        ['系统提示词', '✓ 已配置', '✓ 已配置', '✓ 已配置'],
        ['用户提示词', '✓ 引用 {{retrieved_data}} 等', '✓ 引用 {{brand_list}} 等', '✓ 引用 {{keywords}} 等'],
        ['输出变量', 'collected_raw_data', 'collected_raw_data', 'collected_latest_data'],
        ['下游LLM节点', '基于 collected_raw_data 做分析', '基于 collected_raw_data 做对比', '基于 collected_latest_data 做趋势研判'],
    ]
)

add_para('', size=3)
add_para('【设计原则回顾】', bold=True)
add_bullet('内嵌Agent是"数据采集员"而非"分析师" — 降低Agent认知负担，提高采集准确率')
add_bullet('数据采集与决策分析分离 — Agent采集原始数据 → LLM节点基于数据进行决策分析')
add_bullet('仅3个工作流需要内嵌Agent — 消费者洞察和进入壁垒分析纯LLM即可完成')

doc.add_page_break()

# ====================================================================
# 第四部分：知识库
# ====================================================================
add_heading_styled('第四部分：知识库构建说明', level=1)

add_heading_styled('4.1 知识库基本信息', level=2)
make_table(
    ['项目', '配置'],
    [
        ['知识库名称', '运动鞋服行业知识库'],
        ['数据来源', '行业研究报告（PDF/Word）、数据表格（Excel）'],
        ['切片策略', '按章节切片，每段不超过800字'],
        ['检索模式', '向量检索 + 关键词混合'],
        ['Top-K', '10'],
        ['召回阈值', '0.7'],
        ['适用Agent', '全部5个Agent共用同一个知识库'],
    ]
)

add_heading_styled('4.2 建议上传的数据文件', level=2)
make_table(
    ['文件类型', '文件内容', '用途'],
    [
        ['行业研究报告（Word）', '8章节完整研究报告\n（行业定义/PEST/市场规模/竞争格局/\n消费者洞察/技术趋势/进入壁垒）', '所有Agent的知识库检索来源'],
        ['数据表格（Excel）', '10个Sheet包含市场规模、品牌财务、\n消费者数据、技术参数等', '内嵌Agent通过代码解释器\n读取和分析结构化数据'],
        ['品牌财报摘要（PDF）', '安踏/李宁/特步/361°近5年财报摘要', '竞争格局Agent的知识库来源'],
        ['行业白皮书（PDF）', '艾媒咨询/欧睿等机构行业报告', '市场规模Agent的数据来源'],
    ]
)

add_heading_styled('4.3 构建步骤', level=2)
add_bullet('Step 1：进入阿里云百炼 → 知识库 → 新建知识库')
add_bullet('Step 2：上传上述文件（PDF/Word/Excel）')
add_bullet('Step 3：选择切片策略（建议按标题切片，每段800字）')
add_bullet('Step 4：选择向量模型（默认即可）')
add_bullet('Step 5：等待文档解析完成（约5-10分钟）')
add_bullet('Step 6：在5个Agent的配置中分别关联该知识库')

doc.add_page_break()

# ====================================================================
# 第五部分：变量传递
# ====================================================================
add_heading_styled('第五部分：变量传递链路说明（重要！）', level=1)

add_para('由于采用分体架构，每个Agent内部的工作流变量传递相对简单。以下是5个Agent各自的变量传递链路：')

add_heading_styled('Agent 1：市场规模分析 — 变量链路', level=2)
add_code_block('''用户 → [Agent 1] → user_question → [开始节点] → user_question
  → [LLM-需求分析] → 用户提示词引用 {{user_question}} → 输出 requirement_analysis
  → [知识检索] → 输入 {{requirement_analysis}} → 输出 retrieved_data
  → [内嵌Agent] → 用户提示词引用 {{retrieved_data}} + {{requirement_analysis}} → 输出 collected_raw_data
  → [LLM-分析生成] → 用户提示词引用 {{collected_raw_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → workflow_result → [Agent 1] → 呈现给用户''')

add_heading_styled('Agent 2：竞争格局分析 — 变量链路', level=2)
add_code_block('''用户 → [Agent 2] → user_question → [开始节点] → user_question
  → [LLM-品牌识别] → 用户提示词引用 {{user_question}} → 输出 brand_list + analysis_scope
  → [知识检索] → 输入 {{brand_list}} + {{analysis_scope}} → 输出 retrieved_data
  → [内嵌Agent] → 用户提示词引用 {{brand_list}} + {{retrieved_data}} → 输出 collected_raw_data
  → [LLM-分析生成] → 用户提示词引用 {{collected_raw_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → workflow_result → [Agent 2] → 呈现给用户''')

add_heading_styled('Agent 3：消费者洞察 — 变量链路', level=2)
add_code_block('''用户 → [Agent 3] → user_question → [开始节点] → user_question
  → [LLM-画像分析] → 用户提示词引用 {{user_question}} → 输出 consumer_analysis_plan
  → [知识检索] → 输入 {{consumer_analysis_plan}} → 输出 retrieved_data
  → [LLM-报告生成] → 用户提示词引用 {{retrieved_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → workflow_result → [Agent 3] → 呈现给用户''')

add_heading_styled('Agent 4：技术趋势分析 — 变量链路', level=2)
add_code_block('''用户 → [Agent 4] → user_question → [开始节点] → user_question
  → [LLM-技术分类] → 用户提示词引用 {{user_question}} → 输出 tech_categories + keywords
  → [知识检索] → 输入 {{tech_categories}} → 输出 retrieved_data
  → [内嵌Agent] → 用户提示词引用 {{tech_categories}} + {{keywords}} + {{retrieved_data}} → 输出 collected_latest_data
  → [LLM-分析生成] → 用户提示词引用 {{collected_latest_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → workflow_result → [Agent 4] → 呈现给用户''')

add_heading_styled('Agent 5：进入壁垒分析 — 变量链路', level=2)
add_code_block('''用户 → [Agent 5] → user_question → [开始节点] → user_question
  → [LLM-壁垒拆解] → 用户提示词引用 {{user_question}} → 输出 barrier_analysis_plan
  → [知识检索] → 输入 {{barrier_analysis_plan}} → 输出 retrieved_data
  → [LLM-五力分析] → 用户提示词引用 {{retrieved_data}} + {{user_question}} → 输出 analysis_result
  → [结束节点] → workflow_result → [Agent 5] → 呈现给用户''')

add_heading_styled('变量命名对照表', level=2)
make_table(
    ['变量名', '类型', '源节点/Agent', '说明'],
    [
        ['user_question', 'string', '用户输入', '用户的原始问题'],
        ['requirement_analysis', 'string', 'LLM-需求分析', '数据需求分析结果'],
        ['brand_list', 'JSON', 'LLM-品牌识别', '需要分析品牌列表'],
        ['analysis_scope', 'JSON', 'LLM-品牌识别', '分析维度列表'],
        ['consumer_analysis_plan', 'string', 'LLM-画像分析', '消费者分析计划'],
        ['tech_categories', 'JSON', 'LLM-技术分类', '技术类别列表'],
        ['keywords', 'JSON', 'LLM-技术分类', '搜索关键词列表'],
        ['barrier_analysis_plan', 'string', 'LLM-壁垒拆解', '壁垒分析计划'],
        ['retrieved_data', 'string', '知识检索', '知识库检索结果'],
        ['collected_raw_data', 'JSON', '内嵌Agent', '清洗后结构化数据'],
        ['collected_latest_data', 'JSON', '内嵌Agent(搜索)', '搜索采集+清洗后数据'],
        ['analysis_result', 'string', 'LLM分析节点', '最终分析报告'],
        ['workflow_result', 'string', '结束节点', '工作流汇总输出'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第六部分：测试与验证
# ====================================================================
add_heading_styled('第六部分：测试与验证', level=1)

add_para('每个Agent需要独立测试。以下是5个Agent的测试方案：')

make_table(
    ['Agent', '测试问题', '预期结果', '验证要点'],
    [
        ['市场规模分析',
         '"2024年中国运动鞋服市场规模是多少？"',
         'Agent识别问题 → 启动工作流 → LLM需求分析 → 知识库检索 → 内嵌Agent采集数据 → LLM计算并生成报告',
         '✅ 数据包含来源标注\n✅ 报告含年份/规模/增速\n✅ 如有预测标注预测方法'],
        ['竞争格局分析',
         '"安踏和李宁的财务对比如何？"',
         'Agent识别问题 → 启动工作流 → LLM品牌识别 → 知识库检索 → 内嵌Agent采集财务数据 → LLM对比分析',
         '✅ 包含营收/利润/毛利率对比\n✅ 有品牌梯队判断\n✅ 数据标注来源'],
        ['消费者洞察',
         '"运动鞋服的主要消费人群有哪些特征？"',
         'Agent识别问题 → 启动工作流 → LLM画像分析 → 知识库检索 → LLM报告生成',
         '✅ 包含年龄/性别/城市分布\n✅ 包含消费行为特征\n✅ 区分数据和判断'],
        ['技术趋势分析',
         '"运动鞋中底科技的发展趋势是什么？"',
         'Agent识别问题 → 启动工作流 → LLM技术分类 → 知识库检索 → 内嵌Agent搜索采集 → LLM趋势研判',
         '✅ 内嵌Agent使用了搜索插件\n✅ 采集到最新技术信息\n✅ 报告区分"确认信息"和"趋势判断"'],
        ['进入壁垒分析',
         '"现在进入运动鞋服行业有哪些壁垒？"',
         'Agent识别问题 → 启动工作流 → LLM壁垒拆解 → 知识库检索 → LLM五力分析',
         '✅ 每个力量有"强/中/弱"评级\n✅ 评级有数据支撑\n✅ 包含新进入者建议'],
    ]
)

add_para('常见问题排查：', bold=True)
make_table(
    ['问题现象', '可能原因', '解决方案'],
    [
        ['Agent未触发工作流', 'Agent配置中未关联工作流', '检查Agent配置 → 工作流 → 是否已关联'],
        ['用户提示词变量未生效', '变量名拼写错误', '检查 {{变量名}} 是否与上游输出变量名完全一致'],
        ['内嵌Agent未调用插件', '未在Agent配置中绑定插件', '进入内嵌Agent配置页面，确认插件已勾选'],
        ['工作流返回空结果', '知识检索无匹配数据', '检查知识库是否已上传相关文件，降低召回阈值'],
        ['变量传递断裂', '节点间变量名不匹配', '对照"变量命名对照表"逐节点检查'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第七部分：复赛材料
# ====================================================================
add_heading_styled('第七部分：复赛提交材料清单', level=1)

make_table(
    ['材料', '格式', '说明'],
    [
        ['行业研究报告', 'Word/PDF', '包含8个章节的完整行业研究报告'],
        ['AI智能体访问链接', 'URL', '5个Agent发布后各自生成访问链接\n建议在技术文档中列出全部5个链接'],
        ['技术说明文档', 'Word/PDF', '按照附录模板填写\n重点体现多Agent分体架构设计'],
    ]
)

add_para('', size=3)
add_para('💡 与v3方案的材料差异：', bold=True)
add_bullet('旧方案（v3）：1个Agent + 1个技术文档')
add_bullet('新方案（v4）：5个Agent + 1个技术文档（需说明5个Agent的分工协作关系）')
add_bullet('5个Agent可以各自独立发布链接，也可以整合到一个页面统一展示')

doc.add_page_break()

# ====================================================================
# 附录
# ====================================================================
add_heading_styled('附录：技术说明文档编写模板', level=1)

make_table(
    ['章节', '内容要点'],
    [
        ['1. 系统概述', '系统名称、定位（战略投资顾问多Agent系统）、适用行业（运动鞋服）、技术路线（阿里云百炼）'],
        ['2. 架构设计', '多Agent分体架构：5个场景维度各一个Agent，每个Agent绑定专属工作流\n附架构图\n说明数据采集与决策分析分离的设计理念'],
        ['3. 知识库构建', '数据来源、文档数量、切片策略、检索参数\n说明5个Agent共用同一个知识库'],
        ['4. Agent配置（重点）', '5个Agent各自的：\n- Agent系统提示词 + 用户提示词\n- 工作流节点链\n- 每个LLM/Agent节点的系统提示词+用户提示词\n- 插件配置\n- 知识库关联\n附Agent和工作流截图'],
        ['5. 内嵌Agent设计', '3个内嵌Agent的位置、绑定的插件、提示词\n数据采集与决策分析分离的设计思路'],
        ['6. 变量传递链路', '5个Agent各自的变量链路\n从用户输入到工作流输出的完整传递'],
        ['7. 测试验证', '5个Agent的测试结果\n每个Agent至少一个测试案例\n附测试效果截图'],
        ['8. 创新点总结', '多Agent分体架构\nAgent+工作流混合模式\n工作流内嵌Agent解决插件问题\n数据采集与决策分析分离\n系统提示词+用户提示词双层配置'],
    ]
)

doc.add_paragraph()
add_para('—— 多Agent分体架构，各司其职，发挥最大效能！——', bold=True, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER)

# ====================================================================
# 保存文档
# ====================================================================
output_dir = r'D:\panze（用户分身）\user\全国赛'
import os
if not os.path.exists(output_dir):
    os.makedirs(output_dir)

output_path = os.path.join(output_dir, '阿里云百炼Agent构建_多Agent分体架构版_v4_2026-05-07.docx')
doc.save(output_path)
print(f'文档已保存至: {output_path}')