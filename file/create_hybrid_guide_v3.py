# -*- coding: utf-8 -*-
"""
生成：阿里云百炼Agent构建_混合架构版_v3.docx
修改要点：
  - v2.0基础上，为每一个LLM节点/内嵌Agent节点补充【用户提示词】
  - 阿里云百炼中每个节点需要同时配置：系统提示词(system) + 用户提示词(user)
  - 用户提示词中引用上游节点的输出变量，如 {{retrieved_data}} 等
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

    # 分隔线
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

add_para('混合架构版 v3.0', bold=True, size=16, color=RGBColor(31, 78, 121), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('外Agent路由 + 主工作流调度 + 子工作流内嵌Agent数据采集', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)
add_para('每个LLM/Agent节点均包含【系统提示词】+【用户提示词】完整配置', size=11, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)

doc.add_page_break()

# ====================================================================
# 目录
# ====================================================================
add_heading_styled('目录', level=1)
toc_items = [
    '第一部分：混合架构概述（必读）',
    '第二部分：阿里云百炼操作全流程（创建顺序）',
    '第三部分：主工作流配置详解',
    '第四部分：子工作流1 — 市场规模分析（系统提示词+用户提示词）',
    '第五部分：子工作流2 — 竞争格局分析（系统提示词+用户提示词）',
    '第六部分：子工作流3 — 消费者洞察（系统提示词+用户提示词）',
    '第七部分：子工作流4 — 技术趋势分析（系统提示词+用户提示词）',
    '第八部分：子工作流5 — 进入壁垒分析（系统提示词+用户提示词）',
    '第九部分：外Agent配置详解（系统提示词+用户提示词）',
    '第十部分：意图分类配置',
    '第十一部分：内嵌Agent配置汇总',
    '第十二部分：变量传递链路说明（重要！）',
    '第十三部分：测试与验证',
    '第十四部分：复赛提交材料清单',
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

add_para('【架构图】', bold=True)
add_code_block('''用户提问
    ↓
┌─────────────────────────────────────────────────┐
│  外Agent（总入口）                              │
│  系统提示词：路由调度指令                        │
│  用户提示词：{{user_question}}                   │
│  ├── 意图分类 → 识别维度                        │
│  └── 传递 user_question 给主工作流              │
└──────────────────┬──────────────────────────────┘
                   ↓
┌─────────────────────────────────────────────────┐
│  主工作流（路由调度器）                          │
│  开始 → 条件判断（匹配 intent_type）→           │
│  ├── market_size → 调用【组件：市场规模分析】    │
│  ├── competition → 调用【组件：竞争格局分析】    │
│  ├── consumer → 调用【组件：消费者洞察】         │
│  ├── technology → 调用【组件：技术趋势分析】     │
│  └── barrier → 调用【组件：进入壁垒分析】        │
└──────────────────┬──────────────────────────────┘
                   ↓
5个子工作流（每个节点的系统提示词+用户提示词详见后续章节）''')

add_para('【数据采集与决策分析分离原则】', bold=True)
add_bullet('内嵌Agent职责严格限定为【数据采集与清洗】— 只输出结构化JSON，不做任何分析')
add_bullet('Agent的系统提示词中写入"禁令"，确保职责边界清晰')
add_bullet('所有分析、对比、趋势判断等决策性工作，交由后续LLM节点完成')

add_para('【系统提示词 vs 用户提示词说明】', bold=True)
make_table(
    ['字段', '作用', '填写内容'],
    [
        ['系统提示词（System Prompt）', '定义节点的角色定位、行为规则、输出格式要求', '角色定义 + 核心任务 + 操作步骤 + 输出格式 + 禁令'],
        ['用户提示词（User Prompt）', '将上游节点的输出变量传递给当前节点，作为输入内容', '引用 {{变量名}}，拼接上下文信息'],
    ]
)

add_bullet('系统提示词：在节点配置面板的"系统提示词"输入框中填写')
add_bullet('用户提示词：在节点配置面板的"用户提示词"输入框中填写，使用 {{变量名}} 语法引用上游输出')

doc.add_page_break()

# ====================================================================
# 第二部分：操作全流程
# ====================================================================
add_heading_styled('第二部分：阿里云百炼操作全流程（创建顺序）', level=1)

make_table(
    ['步骤', '操作', '说明'],
    [
        ['1', '创建知识库', '上传研究报告+Excel数据表，配置向量检索参数'],
        ['2', '创建子工作流1', '市场规模分析 → 依次创建各节点并填写系统提示词+用户提示词'],
        ['3', '创建子工作流2', '竞争格局分析 → 依次创建各节点并填写系统提示词+用户提示词'],
        ['4', '创建子工作流3', '消费者洞察 → 依次创建各节点并填写系统提示词+用户提示词'],
        ['5', '创建子工作流4', '技术趋势分析 → 依次创建各节点并填写系统提示词+用户提示词'],
        ['6', '创建子工作流5', '进入壁垒分析 → 依次创建各节点并填写系统提示词+用户提示词'],
        ['7', '发布子工作流为组件', '每个子工作流配置完成后，点击"发布为组件"'],
        ['8', '创建主工作流', '引用5个子工作流组件，通过条件判断路由'],
        ['9', '创建外Agent', '关联知识库，关联主工作流，配置意图分类+系统提示词+用户提示词'],
        ['10', '整体测试', '测试5个维度的用户提问，验证完整链路'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第三部分：主工作流
# ====================================================================
add_heading_styled('第三部分：主工作流配置详解', level=1)
add_para('主工作流是连接外Agent和各子工作流的桥梁。注意：主工作流的节点是系统内置节点（条件判断/组件节点），不需要配置提示词。')

make_table(
    ['节点', '配置', '说明'],
    [
        ['开始节点', '输入变量：intent_type\n类型：string', '从外Agent接收意图类型'],
        ['条件判断', '判断 intent_type 的值\n分支1：== "market_size"\n分支2：== "competition"\n分支3：== "consumer"\n分支4：== "technology"\n分支5：== "barrier"\n默认：返回"无法识别的意图"', '5个分支分别匹配5个意图'],
        ['组件节点-市场规模', '引用组件：市场规模分析\n输入映射：user_question = 外Agent传入的user_question', '调用子工作流1'],
        ['组件节点-竞争格局', '引用组件：竞争格局分析\n输入映射：user_question = 外Agent传入的user_question', '调用子工作流2'],
        ['组件节点-消费者洞察', '引用组件：消费者洞察\n输入映射：user_question = 外Agent传入的user_question', '调用子工作流3'],
        ['组件节点-技术趋势', '引用组件：技术趋势分析\n输入映射：user_question = 外Agent传入的user_question', '调用子工作流4'],
        ['组件节点-进入壁垒', '引用组件：进入壁垒分析\n输入映射：user_question = 外Agent传入的user_question', '调用子工作流5'],
        ['结束节点', '输出变量：final_result = 组件节点返回的 workflow_result', '将子工作流的结果汇总返回'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第四部分：子工作流1（市场规模）
# ====================================================================
add_heading_styled('第四部分：子工作流1 — 市场规模分析', level=1)
add_para('节点链：开始 → LLM(需求分析) → 知识检索 → 内嵌Agent(数据采集与清洗) → LLM(分析生成答案) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '变量名'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-需求分析', 'user_question', 'requirement_analysis', '分析用户需要哪些年份/维度的数据'],
        ['知识检索', 'requirement_analysis', 'retrieved_data', '从知识库检索市场规模数据'],
        ['内嵌Agent-数据采集', 'retrieved_data + requirement_analysis', 'collected_raw_data', '采集+清洗+验证数据，输出结构化JSON'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result', '基于清洗后的数据做分析、计算、结论生成'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('', size=5)
add_para('▼ 节点1：LLM-需求分析', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点2：知识检索', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('知识检索节点无需配置提示词，只需配置检索参数：')
add_bullet('关联知识库：选择已创建的运动鞋服行业知识库')
add_bullet('检索输入：选择上游变量 {{requirement_analysis}}')
add_bullet('Top-K：10')
add_bullet('召回阈值：0.7')
add_bullet('检索模式：向量检索+关键词混合')

add_para('▼ 节点3：内嵌Agent-数据采集与清洗', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点4：LLM-分析生成', bold=True, size=12, color=RGBColor(31, 78, 121))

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

doc.add_page_break()

# ====================================================================
# 第五部分：子工作流2（竞争格局）
# ====================================================================
add_heading_styled('第五部分：子工作流2 — 竞争格局分析', level=1)
add_para('节点链：开始 → LLM(品牌识别) → 知识检索 → 内嵌Agent(数据采集与清洗) → LLM(对比分析与结论) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '变量名'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-品牌识别', 'user_question', 'brand_list + analysis_scope', '识别用户关注哪些品牌、哪些维度'],
        ['知识检索', 'brand_list + analysis_scope', 'retrieved_data', '从知识库检索品牌财务数据'],
        ['内嵌Agent-数据采集', 'retrieved_data + brand_list', 'collected_raw_data', '采集+清洗各品牌财务数据，输出结构化JSON'],
        ['LLM-分析生成', 'collected_raw_data + user_question', 'analysis_result', '基于清洗后的数据做对比分析、梯队划分'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('', size=5)
add_para('▼ 节点1：LLM-品牌识别', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点2：知识检索', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('配置同子工作流1的知识检索节点，检索输入使用 {{brand_list}} 和 {{analysis_scope}}')

add_para('▼ 节点3：内嵌Agent-数据采集与清洗', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点4：LLM-对比分析与结论', bold=True, size=12, color=RGBColor(31, 78, 121))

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

doc.add_page_break()

# ====================================================================
# 第六部分：子工作流3（消费者洞察）
# ====================================================================
add_heading_styled('第六部分：子工作流3 — 消费者洞察', level=1)
add_para('节点链：开始 → LLM(画像分析) → 知识检索 → LLM(报告生成) → 结束', bold=True)
add_para('✅ 消费者洞察不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '输入', '输出', '变量名'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-画像分析', 'user_question', 'consumer_analysis_plan', '分析用户需要哪类消费者数据'],
        ['知识检索', 'consumer_analysis_plan', 'retrieved_data', '从知识库检索消费者调研数据'],
        ['LLM-报告生成', 'retrieved_data + user_question', 'analysis_result', '基于知识库数据生成消费者洞察报告'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('', size=5)
add_para('▼ 节点1：LLM-画像分析', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点2：知识检索', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('检索输入使用 {{consumer_analysis_plan}}，配置同上')

add_para('▼ 节点3：LLM-报告生成', bold=True, size=12, color=RGBColor(31, 78, 121))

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

doc.add_page_break()

# ====================================================================
# 第七部分：子工作流4（技术趋势）
# ====================================================================
add_heading_styled('第七部分：子工作流4 — 技术趋势分析', level=1)
add_para('节点链：开始 → LLM(技术分类) → 知识检索 → 内嵌Agent(搜索采集与清洗) → LLM(趋势研判与报告) → 结束', bold=True)

make_table(
    ['节点', '输入', '输出', '变量名'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-技术分类', 'user_question', 'tech_categories + keywords', '拆解用户问题，提取技术关键词'],
        ['知识检索', 'tech_categories', 'retrieved_data', '从知识库检索基础技术数据'],
        ['内嵌Agent-搜索采集', 'tech_categories + keywords + retrieved_data', 'collected_latest_data', '搜索采集最新技术动态+清洗输出结构化JSON'],
        ['LLM-分析生成', 'collected_latest_data + user_question', 'analysis_result', '基于采集数据做趋势研判和技术对比分析'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('', size=5)
add_para('▼ 节点1：LLM-技术分类', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点2：知识检索', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('检索输入使用 {{tech_categories}}，配置同上')

add_para('▼ 节点3：内嵌Agent-搜索采集与清洗', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点4：LLM-趋势研判与报告', bold=True, size=12, color=RGBColor(31, 78, 121))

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

doc.add_page_break()

# ====================================================================
# 第八部分：子工作流5（进入壁垒）
# ====================================================================
add_heading_styled('第八部分：子工作流5 — 进入壁垒分析', level=1)
add_para('节点链：开始 → LLM(壁垒维度拆解) → 知识检索 → LLM(五力分析) → 结束', bold=True)
add_para('✅ 进入壁垒分析不需要调用插件，LLM + 知识检索即可完成，因此无内嵌Agent。')

make_table(
    ['节点', '输入', '输出', '变量名'],
    [
        ['开始节点', 'user_question', 'user_question', '接收用户原始问题'],
        ['LLM-壁垒维度拆解', 'user_question', 'barrier_analysis_plan', '分析用户关注的壁垒维度'],
        ['知识检索', 'barrier_analysis_plan', 'retrieved_data', '从知识库检索行业门槛相关信息'],
        ['LLM-五力分析', 'retrieved_data + user_question', 'analysis_result', '基于知识库数据做波特五力分析'],
        ['结束节点', 'analysis_result', 'workflow_result', '最终结果返回主工作流'],
    ]
)

add_para('', size=5)
add_para('▼ 节点1：LLM-壁垒维度拆解', bold=True, size=12, color=RGBColor(31, 78, 121))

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

add_para('▼ 节点2：知识检索', bold=True, size=12, color=RGBColor(31, 78, 121))
add_para('检索输入使用 {{barrier_analysis_plan}}，配置同上')

add_para('▼ 节点3：LLM-五力分析', bold=True, size=12, color=RGBColor(31, 78, 121))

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
   - 电商/ DTC模式降低门槛效应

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

doc.add_page_break()

# ====================================================================
# 第九部分：外Agent配置
# ====================================================================
add_heading_styled('第九部分：外Agent配置详解', level=1)
add_para('外Agent是整个系统的总入口，它的角色是"路由器"而非"分析员"。')

add_heading_styled('【外Agent的核心原则】', level=2)
add_bullet('❌ 不调用任何插件 — 所有插件能力都在内嵌Agent中')
add_bullet('❌ 不直接回答问题 — 所有分析任务交给工作流处理')
add_bullet('✅ 只做意图分类 — 判断用户问的是哪个维度')
add_bullet('✅ 只做路由 — 将用户问题传给主工作流处理')
add_bullet('✅ 只做结果整合 — 把工作流返回的结果格式化输出给用户')

add_heading_styled('【外Agent系统提示词 + 用户提示词】', level=2)

add_two_prompts(
    '系统提示词',
    '''你是运动鞋服行业战略投资顾问系统的【总调度员】。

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
直接呈现工作流返回的结构化分析报告，不做额外修饰。''',

    '用户提示词',
    '''{{user_question}}'''
)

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

add_para('【外Agent关联工作流配置】', bold=True)
add_para('在外Agent的"工作流"配置中，关联已创建的主工作流。配置项：')
add_bullet('触发条件：所有用户提问都触发工作流')
add_bullet('输入映射：user_question = 用户的原始问题')
add_bullet('输出映射：final_result = 工作流的输出结果')
add_bullet('等待策略：等待工作流执行完成后再返回结果')

doc.add_page_break()

# ====================================================================
# 第十部分：意图分类
# ====================================================================
add_heading_styled('第十部分：意图分类配置', level=1)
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
# 第十一部分：内嵌Agent配置汇总
# ====================================================================
add_heading_styled('第十一部分：内嵌Agent配置汇总（核心创新点）', level=1)

make_table(
    ['属性', 'Agent1：市场规模数据采集', 'Agent2：竞争格局数据采集', 'Agent3：技术趋势数据采集'],
    [
        ['所属工作流', '子工作流1：市场规模分析', '子工作流2：竞争格局分析', '子工作流4：技术趋势分析'],
        ['绑定的插件', '✅ 代码解释器\n✅ 计算器', '✅ 代码解释器\n✅ 计算器', '✅ 搜索增强\n✅ 代码解释器'],
        ['职责范围', '仅数据采集与清洗\n不做分析、不计算CAGR', '仅数据采集与清洗\n不做品牌对比', '仅搜索采集与清洗\n不做趋势研判'],
        ['系统提示词', '✓ 已配置（见第四部分）', '✓ 已配置（见第五部分）', '✓ 已配置（见第七部分）'],
        ['用户提示词', '✓ 已配置（引用 {{retrieved_data}} 等）', '✓ 已配置（引用 {{brand_list}} 等）', '✓ 已配置（引用 {{keywords}} 等）'],
        ['输出变量', 'collected_raw_data', 'collected_raw_data', 'collected_latest_data'],
        ['下游LLM节点', '基于 collected_raw_data 做分析', '基于 collected_raw_data 做对比', '基于 collected_latest_data 做趋势研判'],
    ]
)

add_para('', size=3)
add_para('【设计原则回顾】', bold=True)
add_bullet('内嵌Agent是"数据采集员"而非"分析师" — 降低Agent认知负担，提高采集准确率')
add_bullet('数据采集与决策分析分离 — Agent采集原始数据 → LLM节点基于数据进行决策分析')
add_bullet('每个节点都有独立的系统提示词和用户提示词 — 系统提示词定义角色规则，用户提示词传递动态输入')

doc.add_page_break()

# ====================================================================
# 第十二部分：变量传递链路
# ====================================================================
add_heading_styled('第十二部分：变量传递链路说明（重要！）', level=1)

add_heading_styled('链路1：外Agent → 主工作流', level=2)
add_code_block('''外Agent输出：intent_type（如 "market_size"）
主工作流输入：intent_type
作用：主工作流根据intent_type路由到对应子工作流''')

add_heading_styled('链路2：主工作流 → 子工作流', level=2)
add_code_block('''主工作流传入：user_question（用户原始问题）
子工作流输入：user_question
作用：子工作流里的LLM节点根据问题进行分析''')

add_heading_styled('链路3：子工作流内节点传递（重点—含用户提示词变量引用）', level=2)

make_table(
    ['节点', '上游变量 → 用户提示词引用', '输出变量'],
    [
        ['LLM-需求分析', '{{user_question}}', 'requirement_analysis'],
        ['知识检索', '{{requirement_analysis}}', 'retrieved_data'],
        ['内嵌Agent-数据采集', '{{retrieved_data}} + {{requirement_analysis}}', 'collected_raw_data'],
        ['LLM-分析生成', '{{collected_raw_data}} + {{user_question}}', 'analysis_result'],
        ['结束节点', '{{analysis_result}}', 'workflow_result'],
    ]
)

add_para('用户提示词中引用变量的写法示例：', bold=True)
add_code_block('''// LLM-需求分析节点的用户提示词：
"请分析以下用户问题：{{user_question}}"

// 内嵌Agent-数据采集的用户提示词：
"知识库检索到的数据：{{retrieved_data}}\n\n需求分析结果：{{requirement_analysis}}"

// LLM-分析生成节点的用户提示词：
"原始采集数据：{{collected_raw_data}}\n\n用户问题：{{user_question}}"''')

add_heading_styled('链路4：子工作流 → 主工作流 → 外Agent', level=2)
add_code_block('''子工作流输出：workflow_result
主工作流传回：final_result
外Agent展示：直接呈现 final_result 给用户''')

add_heading_styled('完整变量命名对照表', level=2)
make_table(
    ['层级', '节点/变量名', '类型', '说明'],
    [
        ['外Agent输入', 'user_question', 'string', '用户输入的原始问题'],
        ['外Agent输出', 'intent_type', 'string', '意图分类结果'],
        ['主工作流输入', 'intent_type', 'string', '路由依据'],
        ['主工作流转发', 'user_question', 'string', '透传给子工作流'],
        ['子工作流-需求分析输出', 'requirement_analysis', 'string', '数据需求分析结果'],
        ['子工作流-知识检索输出', 'retrieved_data', 'string', '知识库检索结果'],
        ['子工作流-内嵌Agent输出', 'collected_raw_data', 'JSON', '清洗后原始数据'],
        ['子工作流-LLM分析输出', 'analysis_result', 'string', '最终分析报告'],
        ['子工作流输出', 'workflow_result', 'string', '由结束节点汇总'],
        ['主工作流输出', 'final_result', 'string', '汇总结果'],
        ['外Agent最终输出', 'final_result', 'string', '直接呈现给用户'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第十三部分：测试与验证
# ====================================================================
add_heading_styled('第十三部分：测试与验证', level=1)

make_table(
    ['测试维度', '测试问题', '预期结果', '验证要点'],
    [
        ['市场规模',
         '"运动鞋服2024年市场规模多少？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流1 → LLM需求分析 → 知识检索 → 内嵌Agent采集数据 → LLM分析 → 返回报告',
         '✅ 意图识别为market_size\n✅ 需求分析节点正确输出了数据范围\n✅ Agent输出了collected_raw_data（纯数据JSON）\n✅ LLM分析节点基于数据计算了市场值\n✅ 报告包含来源标注'],
        ['竞争格局',
         '"安踏和李宁谁更强？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流2 → LLM品牌识别 → 知识检索 → 内嵌Agent采集财务数据 → LLM对比分析',
         '✅ 意图识别为competition\n✅ 品牌识别节点输出JSON品牌列表\n✅ 内嵌Agent输出了JSON财务数据\n✅ LLM分析节点做了多维度对比\n✅ 报告包含梯队划分'],
        ['消费者洞察',
         '"现在年轻人喜欢什么样的运动鞋？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流3 → LLM画像分析 → 知识检索 → LLM报告生成',
         '✅ 意图识别为consumer\n✅ LLM画像节点明确输出分析维度\n✅ 报告包含用户画像\n✅ 数据有来源标注'],
        ['技术趋势',
         '"运动鞋碳板技术发展如何？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流4 → LLM技术分类 → 知识检索 → 内嵌Agent搜索采集 → LLM趋势研判',
         '✅ 意图识别为technology\n✅ 技术分类节点输出JSON关键词\n✅ 内嵌Agent采集了最新技术信息\n✅ LLM做了趋势研判\n✅ 区分了"采集数据"和"分析结论"'],
        ['进入壁垒',
         '"现在进入运动鞋服行业难吗？"',
         '触发意图分类 → 路由到主工作流 → 调用子工作流5 → LLM壁垒拆解 → 知识检索 → LLM五力分析',
         '✅ 意图识别为barrier\n✅ 壁垒拆解节点明确输出分析维度\n✅ 报告包含五力分析\n✅ 每个力量有评级\n✅ 有风险提示'],
    ]
)

add_para('常见问题排查：', bold=True)
make_table(
    ['问题现象', '可能原因', '解决方案'],
    [
        ['意图分类不准', '训练样本太少或覆盖面不够', '每个意图补充到15-20条训练样本'],
        ['用户提示词变量未生效', '变量名拼写错误或变量不存在', '检查 {{变量名}} 是否与上游输出变量名完全一致'],
        ['Agent未调用插件', '未在Agent配置中绑定插件', '进入Agent配置页面，确认插件已勾选'],
        ['LLM节点输出格式不符合预期', '系统提示词中的输出格式要求不明确', '在系统提示词中明确输出格式，必要时给出示例'],
        ['变量传递断裂', '节点间变量名不匹配', '对照"变量命名对照表"逐节点检查输入输出变量名'],
        ['工作流超时', '子工作流节点过多或Agent循环过深', 'Agent增加"最多3轮"约束，简化节点链'],
    ]
)

doc.add_page_break()

# ====================================================================
# 第十四部分：复赛材料
# ====================================================================
add_heading_styled('第十四部分：复赛提交材料清单', level=1)

make_table(
    ['材料', '格式', '说明'],
    [
        ['行业研究报告', 'Word/PDF', '包含8个章节：行业定义、行业分类、PEST分析、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒'],
        ['AI智能体访问链接', 'URL', '阿里云百炼Agent发布后生成的链接\n确保比赛期间可正常访问'],
        ['技术说明文档', 'Word/PDF', '按照附录模板填写\n包含Agent概述、知识库、工作流设计、内嵌Agent配置（含系统提示词+用户提示词）、变量传递链路、测试验证'],
    ]
)

doc.add_page_break()

# ====================================================================
# 附录
# ====================================================================
add_heading_styled('附录：技术说明文档编写模板', level=1)
add_para('复赛需要提交技术说明文档，建议按以下模板填写：')

make_table(
    ['章节', '内容要点'],
    [
        ['1. 系统概述', '系统名称、定位（战略投资顾问）、适用行业（运动鞋服）、技术路线（阿里云百炼）'],
        ['2. 架构设计', '混合架构：外Agent路由 + 主工作流调度 + 子工作流内嵌Agent\n附架构图\n说明数据采集与决策分析分离的设计理念'],
        ['3. 知识库构建', '数据来源、文档数量、切片策略、检索参数（向量检索+关键词混合，Top-K=10，召回阈值0.7）'],
        ['4. 外Agent配置', '系统提示词 + 用户提示词\n意图分类配置（5个意图各10-20条训练样本）\n插件配置（全部关闭）\n工作流关联配置'],
        ['5. 主工作流设计', '条件判断路由、5个组件节点引用、变量映射\n附工作流截图'],
        ['6. 子工作流设计（重点）', '5个子工作流的节点链\n每个LLM/Agent节点的系统提示词+用户提示词完整配置\n重点说明3个内嵌Agent的位置、绑定的插件、提示词\n附每个工作流的截图'],
        ['7. 变量传递链路', '从外Agent到主工作流到子工作流到内嵌Agent的完整变量传递\n附变量命名对照表'],
        ['8. 测试验证', '5个维度的测试结果\n每个维度至少一个测试案例\n测试效果截图\n说明测试中遇到的问题及解决方案'],
        ['9. 创新点总结', '混合架构创新（工作流内嵌Agent解决插件问题）\n数据采集与决策分析分离\n系统提示词+用户提示词双层配置\n意图分类代替条件判断\n组件化设计'],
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

output_path = os.path.join(output_dir, '阿里云百炼Agent构建_混合架构版_v3_2026-05-07.docx')
doc.save(output_path)
print(f'文档已保存至: {output_path}')
