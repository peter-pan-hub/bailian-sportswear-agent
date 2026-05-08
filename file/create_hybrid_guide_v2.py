# -*- coding: utf-8 -*-
"""
生成：阿里云百炼Agent构建_混合架构版_v2.docx
修改要点：
  - 数据采集Agent提示词全部重写，仅做数据采集和清洗，不做任何决策分析
  - 子工作流中内嵌Agent的定位改为"数据采集与清洗"
  - 后续节点（LLM答案生成）负责分析和决策
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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
    # header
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
    # rows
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
    doc.add_paragraph()  # spacing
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

add_para('混合架构版 v2.0', bold=True, size=16, color=RGBColor(31, 78, 121), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('外Agent路由 + 主工作流调度 + 子工作流内嵌Agent数据采集', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('数据采集Agent只负责采集与清洗，后续LLM节点负责分析决策', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_page_break()

# ====================================================================
# 目录页
# ====================================================================
add_heading_styled('目录', level=1)
toc_items = [
    '第一部分：混合架构概述（必读）',
    '第二部分：阿里云百炼操作全流程（创建顺序）',
    '第三部分：主工作流 + 5个子工作流节点配置详解',
    '第四部分：外Agent配置详解',
    '第五部分：意图分类配置',
    '第六部分：内嵌Agent配置汇总（核心创新点）',
    '第七部分：变量传递链路说明（重要！）',
    '第八部分：测试与验证',
    '第九部分：复赛提交材料清单',
    '附录：技术说明文档编写模板',
]
for item in toc_items:
    add_para(item, size=11)

doc.add_page_break()

# ====================================================================
# 第一部分：混合架构概述
# ====================================================================
add_heading_styled('第一部分：混合架构概述（必读）', level=1)

add_para('本手册采用"外Agent + 主工作流 + 子工作流内嵌Agent"混合架构。核心设计理念如下：')

make_table(
    ['层级', '职责', '插件状态'],
    [
        ['外Agent（总入口）', '只负责意图分类+路由，不调用任何插件，不做任何分析', '全部关闭'],
        ['主工作流（路由器）', '接收Agent的意图分类结果，通过条件判断路由到对应子工作流', '无需插件'],
        ['子工作流（任务执行器）', '每个场景维度一个独立工作流，按节点链依次执行', '按需配置'],
        ['内嵌Agent（数据采集器）', '只在需要数据采集+清洗的节点出现，采集原始数据后交给下游LLM分析', '绑定采集相关插件'],
    ]
)

add_para('【完整调用链路】', bold=True)
add_code_block('''用户提问
    ↓
外Agent（总入口）
  ├── 意图分类 → 识别属于5个维度中的哪一个
  └── 传递 user_question 给主工作流
    ↓
主工作流（路由调度器）
  开始 → 条件判断（匹配意图）→
  ├── 意图1 → 调用【组件：市场规模分析】
  ├── 意图2 → 调用【组件：竞争格局分析】
  ├── 意图3 → 调用【组件：消费者洞察】
  ├── 意图4 → 调用【组件：技术趋势分析】
  └── 意图5 → 调用【组件：进入壁垒分析】
    ↓
5个子工作流（各自独立执行）
  ├── 子工作流1：市场规模分析
  │    开始 → LLM(需求分析) → 知识检索 →
  │    【内嵌Agent → 数据采集与清洗 → 输出原始结构化数据】
  │    → LLM(分析与生成答案) → 结束
  │
  ├── 子工作流2：竞争格局分析
  │    开始 → LLM(品牌识别) → 知识检索 →
  │    【内嵌Agent → 数据采集与清洗 → 输出原始数据】
  │    → LLM(对比分析与结论) → 结束
  │
  ├── 子工作流3：消费者洞察（纯节点，无内嵌Agent）
  │    开始 → LLM → 知识检索 → LLM生成画像 → 结束
  │
  ├── 子工作流4：技术趋势分析
  │    开始 → LLM(技术分类) → 知识检索 →
  │    【内嵌Agent → 搜索采集与清洗 → 输出最新动态原始信息】
  │    → LLM(趋势研判与报告) → 结束
  │
  └── 子工作流5：进入壁垒分析（纯节点，无内嵌Agent）
       开始 → LLM → 知识检索 → LLM → 结束
    ↓
外Agent整合所有子工作流结果 → 格式化输出给用户''')

add_para('【为什么用这种架构？】', bold=True)
add_bullet('工作流内无法直接使用插件（如计算器、代码解释器、搜索增强等），但Agent里可以使用所有插件。因此：在需要插件的地方嵌入Agent')
add_bullet('外Agent不做分析 → 避免Agent跟工作流抢任务，Agent只做路由')
add_bullet('主工作流做路由 → 子工作流可以独立复用，架构清晰可扩展')

add_para('【v2.0重要更新 —— 数据采集Agent职责精简】', bold=True)
add_bullet('内嵌Agent的职责被严格限定为【数据采集与清洗】，不再承担任何分析、决策、结论生成的任务')
add_bullet('Agent只负责：从知识库/网页/API采集原始数据 → 去重/格式标准化/异常值清洗 → 输出结构化JSON')
add_bullet('所有分析、对比、趋势判断、结论生成等决策性工作，交由【子工作流中的后续LLM节点】完成')
add_bullet('这样做的原因：Agent的ReAct循环更适合做确定性高的采集任务，LLM节点更适合做创造性分析')

doc.add_page_break()

# ====================================================================
# 第二部分：操作全流程
# ====================================================================
add_heading_styled('第二部分：阿里云百炼操作全流程（创建顺序）', level=1)
add_para('按以下顺序创建，先创建子工作流再创建主工作流，最后创建外Agent：')

make_table(
    ['步骤', '操作', '说明'],
    [
        ['1', '创建知识库', '上传研究报告+Excel数据表，配置向量检索参数'],
        ['2', '创建子工作流1-5', '分别创建5个场景维度的子工作流'],
        ['3', '创建内嵌Agent-1', '在工作流1中嵌入Agent，绑定代码解释器插件'],
        ['4', '创建内嵌Agent-2', '在工作流2中嵌入Agent，绑定代码解释器插件'],
        ['5', '创建内嵌Agent-3', '在工作流4中嵌入Agent，绑定搜索增强插件'],
        ['6', '发布子工作流为组件', '每个子工作流配置完成后，点击"发布为组件"'],
        ['7', '创建主工作流', '引用5个子工作流组件，通过条件判断路由'],
        ['8', '创建外Agent', '关联知识库，关联主工作流，配置意图分类'],
        ['9', '整体测试', '测试5个维度的用户提问，验证完整链路'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第三部分：主工作流 + 5个子工作流
# ====================================================================
add_heading_styled('第三部分：主工作流 + 5个子工作流节点配置详解', level=1)
add_para('所有工作流均在阿里云百炼工作流编辑器中配置。配置完成后发布为组件。')

# --- 主工作流 ---
add_heading_styled('【主工作流】路由调度器（外Agent → 主工作流 → 子工作流）', level=2)
add_para('主工作流是连接外Agent和各子工作流的桥梁，负责根据意图分类结果路由到对应的子工作流组件。')

make_table(
    ['节点', '配置', '说明'],
    [
        ['开始节点', '输入变量：intent_type', '从外Agent接收意图类型'],
        ['条件判断', '判断 intent_type 的值', '5个分支分别匹配5个意图'],
        ['组件节点×5', '分别引用5个子工作流组件', '每个组件节点需配置输入映射'],
        ['结束节点', '输出变量：final_result', '将子工作流的结果汇总返回'],
    ]
)

# --- 子工作流1 ---
add_heading_styled('【子工作流1】市场规模分析（内嵌Agent → 数据采集与清洗）', level=2)

add_para('节点链：开始 → LLM(需求分析) → 知识检索 → 【内嵌Agent(数据采集与清洗)】 → LLM(分析生成答案) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '说明'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-需求分析', 'user_question', 'requirement_analysis', '分析用户需要哪些年份/维度的数据，制定采集计划'],
        ['知识检索', 'requirement_analysis', 'retrieved_data', '从知识库检索市场规模数据'],
        ['内嵌Agent-数据采集', 'retrieved_data + requirement_analysis', 'collected_raw_data', '采集+清洗+验证数据，输出结构化JSON'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result', '基于清洗后的数据做分析、计算、结论生成'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('内嵌Agent系统提示词（仅数据采集与清洗）：', bold=True)
add_code_block('''# 角色定义
你是一位专业的行业数据采集员，只负责数据采集和清洗，不做任何分析判断。

# 你的核心任务
从【知识库检索结果】和【网页搜索】中，采集市场规模相关的原始数据，完成数据清洗后以结构化JSON格式输出。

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
- ✅ 只做：采集 → 清洗 → 输出JSON''')

# --- 子工作流2 ---
add_heading_styled('【子工作流2】竞争格局分析（内嵌Agent → 数据采集与清洗）', level=2)

add_para('节点链：开始 → LLM(品牌识别) → 知识检索 → 【内嵌Agent(数据采集与清洗)】 → LLM(对比分析与结论) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '说明'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-品牌识别', 'user_question', 'brand_list + analysis_scope', '识别用户关注哪些品牌、哪些维度'],
        ['知识检索', 'brand_list + analysis_scope', 'retrieved_data', '从知识库检索品牌财务数据'],
        ['内嵌Agent-数据采集', 'retrieved_data + brand_list', 'collected_raw_data', '采集+清洗各品牌财务数据，输出结构化JSON'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result', '基于清洗后的数据做对比分析、梯队划分'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('内嵌Agent系统提示词（仅数据采集与清洗）：', bold=True)
add_code_block('''# 角色定义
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
  "覆盖品牌": ["安踏", "李宁", "特步", "361°"],
  "数据来源": "知识库-各公司年报",
  "清洗后数据": {
    "安踏": [
      {"年份": 2024, "营收_亿元": 708.3, "净利润_亿元": 156.0, "毛利率": "62.2%"}
    ]
  },
  "字段说明": {
    "营收_亿元": "营业收入，单位亿元人民币",
    "净利润_亿元": "归母净利润，单位亿元人民币"
  },
  "缺失数据": [],
  "清洗操作记录": ["去除2条重复数据"], 
  "数据质量评估": "高/中/低（基于完整性和一致性）"
}

# ⚠️ 禁令
- ❌ 不对比品牌优劣
- ❌ 不分析市场份额变化
- ❌ 不划分品牌梯队
- ❌ 不给出任何结论或建议
- ❌ 不回答用户问题
- ✅ 只做：采集 → 清洗 → 输出JSON''')

# --- 子工作流3 ---
add_heading_styled('【子工作流3】消费者洞察（纯节点，无需内嵌Agent）', level=2)
add_para('✅ 消费者洞察不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '说明'],
    [
        ['开始节点', '接收 user_question'],
        ['LLM-画像分析', '分析用户需要哪类消费者数据（人群画像/购买行为/国潮偏好等）'],
        ['知识检索', '从知识库检索消费者调研数据'],
        ['LLM-报告生成', '基于知识库数据生成消费者洞察报告'],
        ['结束节点', '输出 workflow_result'],
    ]
)

# --- 子工作流4 ---
add_heading_styled('【子工作流4】技术趋势分析（内嵌Agent → 搜索采集与清洗）', level=2)

add_para('节点链：开始 → LLM(技术分类) → 知识检索 → 【内嵌Agent(搜索采集与清洗)】 → LLM(趋势研判与报告) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '说明'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-技术分类', 'user_question', 'tech_categories + keywords', '拆解用户问题，提取技术关键词'],
        ['知识检索', 'tech_categories', 'retrieved_data', '从知识库检索基础技术数据'],
        ['内嵌Agent-搜索采集', 'tech_categories + keywords + retrieved_data', 'collected_latest_data', '搜索采集最新技术动态+清洗输出结构化JSON'],
        ['LLM-分析生成', 'collected_latest_data + user_question', 'analysis_result', '基于采集数据做趋势研判和技术对比分析'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('内嵌Agent系统提示词（仅数据采集与清洗）：', bold=True)
add_code_block('''# 角色定义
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
    {"来源": "搜索-各品牌官网", "覆盖技术": "氮科技/䨻/动力巢PB"},
    {"来源": "知识库-研究报告", "覆盖技术": "中底科技演进"}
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
- ❌ 不回答用户问题
- ✅ 只做：搜索采集 → 清洗 → 输出JSON''')

# --- 子工作流5 ---
add_heading_styled('【子工作流5】进入壁垒分析（纯节点，无需内嵌Agent）', level=2)
add_para('✅ 进入壁垒分析不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '说明'],
    [
        ['开始节点', '接收 user_question'],
        ['LLM-壁垒维度拆解', '分析用户关注的壁垒维度（品牌/渠道/供应链/资金/技术等）'],
        ['知识检索', '从知识库检索行业门槛相关信息'],
        ['LLM-五力分析', '基于知识库数据做波特五力分析'],
        ['结束节点', '输出 workflow_result'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第四部分：外Agent配置
# ====================================================================
add_heading_styled('第四部分：外Agent配置详解', level=1)
add_para('外Agent是整个系统的总入口，但它的角色是"路由器"而非"分析员"。')

add_heading_styled('【外Agent的核心原则】', level=2)
add_bullet('❌ 不调用任何插件 — 因为所有插件能力都在内嵌Agent中')
add_bullet('❌ 不直接回答问题 — 所有分析任务交给工作流处理')
add_bullet('✅ 只做意图分类 — 判断用户问的是哪个维度')
add_bullet('✅ 只做路由 — 将用户问题传给主工作流处理')
add_bullet('✅ 只做结果整合 — 把工作流返回的结果格式化输出给用户')

add_heading_styled('【外Agent系统提示词】', level=2)
add_code_block('''你是运动鞋服行业战略投资顾问系统的【总调度员】。

## 你的角色
- 你是一个智能路由系统，不是行业分析师
- 你本身不具备行业分析能力
- 你的工作是识别用户需求，然后将任务分配给专业分析模块

## 工作流程
1. 当用户提问时，立即判断问题属于哪个分析维度
2. 将问题传给主工作流处理
3. 工作流返回结果后，直接呈现给用户
4. 不要尝试自己回答问题

## 5个分析维度
1. 市场规模分析 — 涉及行业规模、增速、预测等问题
2. 竞争格局评估 — 涉及品牌对比、市场份额、梯队划分等问题
3. 消费者洞察 — 涉及用户画像、消费偏好、购买行为等问题
4. 技术趋势研判 — 涉及技术发展、专利、新材料等问题
5. 进入壁垒分析 — 涉及行业门槛、五力分析、投资风险等问题

## 输出格式
直接呈现工作流返回的结构化分析报告，不做额外修饰。''')

add_heading_styled('【外Agent插件配置】— 全部关闭', level=2)
make_table(
    ['插件', '状态', '原因'],
    [
        ['知识检索', '❌ 关闭', '知识检索在子工作流中执行'],
        ['代码解释器', '❌ 关闭', '外Agent不执行代码，交给内嵌Agent处理'],
        ['搜索增强插件', '❌ 关闭', '外Agent不搜索，交给内嵌Agent处理'],
        ['日期时间插件', '❌ 关闭', '不需要'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第五部分：意图分类配置
# ====================================================================
add_heading_styled('第五部分：意图分类配置', level=1)
add_para('在外Agent中配置意图分类，用于自动识别用户问题属于哪个分析维度：')
add_bullet('配置位置：Agent配置 → 意图管理')
add_bullet('输入变量：user_question（文本类型，接收用户输入）')
add_bullet('输出变量：intent_type（文本类型，传递到主工作流）')
add_bullet('匹配逻辑：LLM语义理解（非关键词匹配）')

make_table(
    ['意图名称', '意图描述', '训练样本（各10-20条）', '映射动作'],
    [
        ['market_size\n市场规模分析', '用户询问行业规模、增速、预测等问题',
         '"运动鞋服市场规模多大？"\n"未来五年增速预测是多少？"\n"2024年运动鞋服市场多少亿？"\n"行业同比增长率是多少？"\n"运动鞋服市场饱和了吗？"\n"未来还有多大增长空间？"\n"中国运动鞋服人均消费多少？"',
         '触发主工作流\nintent_type = "market_size"'],
        ['competition\n竞争格局评估', '用户询问品牌对比、市场份额、梯队等问题',
         '"李宁和安踏谁的市场份额更大？"\n"运动鞋服品牌梯队是怎样的？"\n"国产四大品牌实力对比？"\n"耐克在中国市场表现如何？"\n"安踏为什么比李宁强？"\n"运动品牌排行榜？"\n"国产品牌市占率变化趋势？"\n"特步和361°哪个更有竞争力？"',
         '触发主工作流\nintent_type = "competition"'],
        ['consumer\n消费者洞察', '用户询问消费人群、偏好、画像等问题',
         '"运动鞋服的主要消费人群是谁？"\n"Z世代喜欢什么样的运动鞋？"\n"消费者购买运动鞋时最看重什么？"\n"国潮对消费决策影响多大？"\n"运动鞋服消费频次？"\n"不同城市级别的消费差异？"\n"女性运动消费趋势？"',
         '触发主工作流\nintent_type = "consumer"'],
        ['technology\n技术趋势研判', '用户询问技术发展、新材料、创新等问题',
         '"运动鞋服有哪些新技术？"\n"碳板技术的发展趋势是什么？"\n"国产运动品牌有哪些核心技术？"\n"运动鞋中底科技对比？"\n"运动服装面料有哪些创新？"\n"智能穿戴在运动鞋中的应用？"\n"各品牌研发投入对比？"',
         '触发主工作流\nintent_type = "technology"'],
        ['barrier\n进入壁垒分析', '用户询问行业门槛、风险、投资等问题',
         '"进入运动鞋服行业有哪些壁垒？"\n"新品牌进入运动鞋服市场难吗？"\n"运动鞋服行业投资风险有什么？"\n"行业进入门槛高吗？"\n"现在开运动品牌店还有机会吗？"\n"运动鞋服行业的盈利模式？"\n"供应链壁垒有哪些？"\n"品牌建设需要多少投入？"\n"电商渠道的进入门槛？"',
         '触发主工作流\nintent_type = "barrier"'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第六部分：内嵌Agent配置汇总
# ====================================================================
add_heading_styled('第六部分：内嵌Agent配置汇总（核心创新点）', level=1)
add_para('以下是3个内嵌Agent的配置一览表，配置时直接参考：')

make_table(
    ['属性', 'Agent1：市场规模数据采集', 'Agent2：竞争格局数据采集', 'Agent3：技术趋势数据采集'],
    [
        ['所属工作流', '子工作流1：市场规模分析', '子工作流2：竞争格局分析', '子工作流4：技术趋势分析'],
        ['绑定的插件', '✅ 代码解释器\n✅ 计算器', '✅ 代码解释器\n✅ 计算器', '✅ 搜索增强\n✅ 代码解释器'],
        ['职责范围', '仅数据采集与清洗\n不做分析、不计算CAGR\n不做趋势判断', '仅数据采集与清洗\n不做品牌对比\n不做梯队划分', '仅搜索采集与清洗\n不做技术趋势研判\n不做优劣对比'],
        ['输出内容', '结构化原始数据JSON\n含数据来源和清洗记录', '结构化财务数据JSON\n含品牌财务指标序列', '结构化技术信息JSON\n含采集来源和时效标记'],
        ['下游节点', 'LLM(分析生成)基于清洗后的数据\n做CAGR计算、趋势分析、结论输出', 'LLM(分析生成)基于清洗后的数据\n做对比分析、梯队划分、结论输出', 'LLM(分析生成)基于清洗后的数据\n做趋势研判、技术对比、报告输出'],
    ]
)

add_para('')
add_para('【设计原则】', bold=True)
add_bullet('内嵌Agent是"数据采集员"而非"分析师" — 降低Agent的认知负担，提高采集准确率')
add_bullet('数据采集与决策分析分离 — Agent采集原始数据 → LLM节点基于数据进行决策分析')
add_bullet('Agent提示词中写入"禁令" — 明确禁止Agent做任何分析决策，确保职责边界清晰')

doc.add_page_break()

# ====================================================================
# 第七部分：变量传递链路
# ====================================================================
add_heading_styled('第七部分：变量传递链路说明（重要！）', level=1)
add_para('正确的变量传递是系统正常工作的关键。以下是完整的变量传递链路：')

add_heading_styled('链路1：外Agent → 主工作流', level=2)
add_code_block('''外Agent输出：intent_type（如 "market_size"）
主工作流输入：intent_type
作用：主工作流根据intent_type路由到对应子工作流''')

add_heading_styled('链路2：主工作流 → 子工作流', level=2)
add_code_block('''主工作流传入：user_question（用户原始问题）
子工作流输入：user_question
作用：子工作流里的LLM节点根据问题进行分析''')

add_heading_styled('链路3：子工作流内节点传递', level=2)
add_code_block('''LLM(需求分析) → 输出 requirement_analysis
知识检索 → 输出 retrieved_data
内嵌Agent(数据采集) → 输出 collected_raw_data（仅含结构化数据）
LLM(分析生成) → 使用 collected_raw_data + user_question 生成最终分析报告
结束节点 → 输出 workflow_result''')

add_heading_styled('链路4：子工作流 → 主工作流 → 外Agent', level=2)
add_code_block('''子工作流输出：workflow_result
主工作流传回：final_result
外Agent展示：直接呈现 final_result 给用户''')

add_heading_styled('变量命名对照表', level=2)
make_table(
    ['层级', '变量名', '类型', '说明'],
    [
        ['外Agent输入', 'user_question', 'string', '用户输入的原始问题'],
        ['外Agent输出', 'intent_type', 'string', '意图分类结果（market_size/competition/consumer/technology/barrier）'],
        ['主工作流输入', 'intent_type', 'string', '与外Agent输出一致'],
        ['主工作流-组件节点输入', 'user_question', 'string', '透传给子工作流'],
        ['子工作流输入', 'user_question', 'string', '接收用户问题'],
        ['内嵌Agent输入', 'retrieved_data, requirement_analysis', 'string/JSON', '知识库检索结果+需求分析结果'],
        ['内嵌Agent输出', 'collected_raw_data', 'JSON', '清洗后的原始数据（不含分析结论）'],
        ['LLM分析节点输入', 'collected_raw_data, user_question', 'JSON/string', 'Agent采集数据+用户问题'],
        ['子工作流输出', 'workflow_result', 'string', '最终分析报告'],
        ['主工作流输出', 'final_result', 'string', '汇总结果'],
        ['外Agent输出', 'final_result', 'string', '直接呈现给用户'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第八部分：测试与验证
# ====================================================================
add_heading_styled('第八部分：测试与验证', level=1)
add_para('完成所有配置后，按以下测试用例逐条测试，确保每个维度都能正确响应：')

make_table(
    ['测试维度', '测试问题', '预期结果', '验证要点'],
    [
        ['市场规模',
         '"运动鞋服2024年市场规模多少？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流1 → 内嵌Agent采集数据 → LLM分析 → 返回报告',
         '✅ 意图识别为market_size\n✅ 内嵌Agent输出collected_raw_data（纯数据）\n✅ LLM节点基于数据计算了2024年值\n✅ 报告包含详细市场规模分析'],
        ['竞争格局',
         '"安踏和李宁谁更强？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流2 → 内嵌Agent采集财务数据 → LLM做对比分析 → 返回报告',
         '✅ 意图识别为competition\n✅ 内嵌Agent输出了JSON财务数据\n✅ LLM节点基于数据做对比\n✅ 报告包含多维度对比表'],
        ['消费者洞察',
         '"现在年轻人喜欢什么样的运动鞋？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流3 → LLM直接生成画像（无内嵌Agent）',
         '✅ 意图识别为consumer\n✅ 工作流3正确处理（无需插件）\n✅ 报告包含用户画像\n✅ 有数据支撑'],
        ['技术趋势',
         '"运动鞋碳板技术发展如何？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流4 → 内嵌Agent搜索采集最新动态 → LLM做趋势研判 → 返回报告',
         '✅ 意图识别为technology\n✅ 内嵌Agent采集了最新技术信息\n✅ LLM节点做了趋势研判\n✅ 报告区分了"采集数据"和"分析结论"'],
        ['进入壁垒',
         '"现在进入运动鞋服行业难吗？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流5 → LLM直接做五力分析（无内嵌Agent）',
         '✅ 意图识别为barrier\n✅ 工作流5正确处理（无需插件）\n✅ 报告包含五力分析\n✅ 有风险提示'],
    ]
)

add_para('常见问题排查：', bold=True)
make_table(
    ['问题现象', '可能原因', '解决方案'],
    [
        ['意图分类不准', '训练样本太少或覆盖面不够', '每个意图补充到15-20条训练样本，覆盖常见问法'],
        ['内嵌Agent输出包含分析内容', '提示词中未明确禁止分析行为', '检查提示词是否包含"禁令"部分，确保Agent只做采集'],
        ['变量传递断裂', '节点间变量名不匹配', '检查每个节点的输入输出变量名是否一致'],
        ['Agent未调用插件', '未在Agent配置中绑定插件', '进入Agent配置页面，确认代码解释器/搜索增强已绑定'],
        ['工作流超时', '子工作流节点过多或Agent循环过深', '简化节点链，Agent增加"最多3轮"约束'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第九部分：复赛提交材料清单
# ====================================================================
add_heading_styled('第九部分：复赛提交材料清单', level=1)

make_table(
    ['材料', '格式', '说明'],
    [
        ['行业研究报告', 'Word/PDF', '包含8个章节：行业定义、行业分类、PEST分析、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒\n保持战略投资顾问角色一致性'],
        ['AI智能体访问链接', 'URL', '阿里云百炼Agent发布后生成的链接\n确保比赛期间可正常访问\n建议附上截图证明Agent正常运行'],
        ['技术说明文档', 'Word/PDF', '按照第八部分的模板填写\n包含Agent概述、知识库、工作流设计（主+子）、内嵌Agent配置、变量传递链路、测试验证\n建议附上架构图和测试截图'],
    ]
)

doc.add_page_break()

# ====================================================================
# 附录：技术说明文档编写模板
# ====================================================================
add_heading_styled('附录：技术说明文档编写模板', level=1)
add_para('复赛需要提交技术说明文档，建议按以下模板填写：')

make_table(
    ['章节', '内容要点'],
    [
        ['1. 系统概述', '系统名称、定位（战略投资顾问）、适用行业（运动鞋服）、技术路线（阿里云百炼）'],
        ['2. 架构设计', '混合架构：外Agent路由 + 主工作流调度 + 子工作流内嵌Agent\n附架构图\n说明为什么选择这种架构（解决工作流无法直接使用插件的问题）\n说明v2.0数据采集与决策分析分离的设计理念'],
        ['3. 知识库构建', '数据来源、文档数量、切片策略、检索参数（向量检索+关键词混合，Top-K=10，召回阈值0.7）'],
        ['4. 外Agent配置', '系统提示词、意图分类配置（5个意图各10-20条训练样本）、插件配置（全部关闭）\n工作流关联配置'],
        ['5. 主工作流设计', '条件判断路由、5个组件节点引用、变量映射\n附工作流截图'],
        ['6. 子工作流设计（重点）', '5个子工作流的节点链\n重点说明3个内嵌Agent的位置、绑定的插件、系统提示词\n强调Agent只做数据采集与清洗，不做分析决策\nLLM节点负责基于数据做分析\n附每个工作流的截图'],
        ['7. 变量传递链路', '从外Agent到主工作流到子工作流到内嵌Agent的完整变量传递\n重点说明输入输出映射关系'],
        ['8. 测试验证', '5个维度的测试结果\n每个维度至少一个测试案例\n测试效果截图\n说明测试中遇到的问题及解决方案'],
        ['9. 创新点总结', '混合架构创新（工作流内嵌Agent解决插件问题）\n数据采集与决策分析分离（v2.0核心改进）\n意图分类代替条件判断\n组件化设计'],
    ]
)

doc.add_paragraph()
add_para('—— 祝比赛顺利，混合架构发挥最大作用！——', bold=True, size=12, alignment=WD_ALIGN_PARAGRAPH.CENTER)

# ====================================================================
# 保存文档
# ====================================================================
output_dir = r'D:\panze（用户分身）\user\全国赛'
import os
if not os.path.exists(output_dir):
    os.makedirs(output_dir)

output_path = os.path.join(output_dir, '阿里云百炼Agent构建_混合架构版_v2_2026-05-07.docx')
doc.save(output_path)
print(f'文档已保存至: {output_path}')
