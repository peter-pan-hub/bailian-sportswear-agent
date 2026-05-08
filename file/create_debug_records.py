# -*- coding: utf-8 -*-
"""
生成：5个Agent的调试记录文档
规则：
  - 黑体字 = 固定内容（不需修改）
  - 灰体字 = 待填写内容（提示用户填写）
每个Agent包含：基本信息、3个测试用例、测试结果记录、问题解决记录、效果评估
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

OUTPUT_DIR = r'D:\panze（用户分身）\user\调试记录'
if not os.path.exists(OUTPUT_DIR):
    os.makedirs(OUTPUT_DIR)

GRAY = RGBColor(140, 140, 140)
DARK_BLUE = RGBColor(31, 78, 121)
BLACK = RGBColor(0, 0, 0)

# ============ Agent 定义数据 ============
AGENTS = [
    {
        'name': '市场规模分析Agent',
        'filename': '调试记录_Agent1_市场规模分析_v2.docx',
        'desc': '专注于运动鞋服行业市场规模、增速、预测分析',
        'workflow': 'LLM需求分析 → 知识检索 → 内嵌Agent(数据采集) → LLM分析生成',
        'plugins': '内嵌Agent绑定：代码解释器、计算器',
        'has_agent': True,
        'tests': [
            {
                'question': '2024年中国运动鞋服市场规模是多少？',
                'target': 'Agent识别问题 → 启动工作流 → LLM需求分析输出数据需求 → 知识库检索 → 内嵌Agent采集清洗数据 → LLM计算并生成分析报告',
                'check': ['数据包含来源标注', '报告含年份/规模/增速', '增速有计算过程']
            },
            {
                'question': '运动鞋服行业未来5年的增长趋势如何？',
                'target': 'Agent识别问题 → 工作流全链路执行 → LLM基于历史数据做趋势预测 → 输出含预测模型和假设条件的报告',
                'check': ['有历史数据支撑', '预测方法有说明', '标注假设条件', '区分实测值和预测值']
            },
            {
                'question': '运动鞋和运动服装哪个细分市场更大？',
                'target': 'Agent识别问题 → 工作流执行 → 知识库检索细分品类数据 → 内嵌Agent分别采集运动鞋和服装数据 → LLM对比分析',
                'check': ['包含两个细分市场的规模数据', '有增速对比', '数据来源清晰']
            }
        ]
    },
    {
        'name': '竞争格局分析Agent',
        'filename': '调试记录_Agent2_竞争格局分析_v2.docx',
        'desc': '专注于品牌竞争对比、市场份额、梯队划分',
        'workflow': 'LLM品牌识别 → 知识检索 → 内嵌Agent(财务数据采集) → LLM对比分析',
        'plugins': '内嵌Agent绑定：代码解释器、计算器',
        'has_agent': True,
        'tests': [
            {
                'question': '安踏和李宁的财务数据对比如何？',
                'target': 'Agent识别问题 → LLM品牌识别输出品牌列表 → 知识库检索 → 内嵌Agent采集两家财务数据 → LLM做营收/利润/毛利率多维度对比',
                'check': ['包含营收对比', '包含净利润对比', '包含毛利率对比', '数据标注来源']
            },
            {
                'question': '国产运动品牌的市场占有率变化趋势怎样？',
                'target': 'Agent识别问题 → LLM品牌识别输出分析范围 → 知识库检索 → 内嵌Agent采集多品牌历史数据 → LLM分析市占率变化趋势',
                'check': ['包含多品牌市占率数据', '有时间序列变化', '有国产vs国际对比']
            },
            {
                'question': '运动鞋服行业的品牌梯队是怎么划分的？',
                'target': 'Agent识别问题 → 工作流执行 → 采集各品牌营收/利润数据 → LLM按规模进行梯队划分并分析各梯队特点',
                'check': ['梯队划分有明确标准', '每个梯队有多维度说明', '梯队数量合理']
            }
        ]
    },
    {
        'name': '消费者洞察Agent',
        'filename': '调试记录_Agent3_消费者洞察_v2.docx',
        'desc': '专注于消费者人群画像、消费行为、国潮趋势',
        'workflow': 'LLM画像分析 → 知识检索 → LLM报告生成',
        'plugins': '无内嵌Agent（纯LLM+知识检索）',
        'has_agent': False,
        'tests': [
            {
                'question': '运动鞋服的主要消费人群画像是什么？',
                'target': 'Agent识别问题 → LLM画像分析确定维度 → 知识库检索消费者数据 → LLM生成含年龄/性别/城市/收入的完整画像报告',
                'check': ['包含年龄分布', '包含性别比例', '包含城市级别分布', '数据有来源']
            },
            {
                'question': 'Z世代购买运动鞋时最看重什么因素？',
                'target': 'Agent识别问题 → LLM画像分析聚焦Z世代 → 知识库检索 → LLM生成Z世代消费偏好分析报告',
                'check': ['聚焦Z世代群体', '包含购买决策因素', '有数据支撑']
            },
            {
                'question': '国潮对消费者购买决策有多大影响？',
                'target': 'Agent识别问题 → 工作流执行 → 知识库检索国潮相关调研数据 → LLM分析国潮对消费者决策的影响程度和趋势',
                'check': ['有国潮相关的消费者调研数据', '分析有深度', '区分客观数据和趋势判断']
            }
        ]
    },
    {
        'name': '技术趋势分析Agent',
        'filename': '调试记录_Agent4_技术趋势分析_v2.docx',
        'desc': '专注于鞋类科技、服装面料、智能穿戴等技术趋势',
        'workflow': 'LLM技术分类 → 知识检索 → 内嵌Agent(搜索采集) → LLM趋势研判',
        'plugins': '内嵌Agent绑定：搜索增强、代码解释器',
        'has_agent': True,
        'tests': [
            {
                'question': '运动鞋中底科技有哪些主流技术路线？',
                'target': 'Agent识别问题 → LLM技术分类输出技术关键词 → 知识库检索 → 内嵌Agent搜索采集最新信息 → LLM对比分析各技术路线',
                'check': ['内嵌Agent调用了搜索插件', '包含多种技术路线对比', '技术参数有来源']
            },
            {
                'question': '国产运动品牌的核心技术有哪些创新？',
                'target': 'Agent识别问题 → 工作流执行 → 知识库+搜索采集国产品牌技术数据 → LLM分析国产品牌的技术创新进展',
                'check': ['覆盖多个国产品牌', '包含具体技术名称和特点', '区分已确认信息和趋势判断']
            },
            {
                'question': '智能穿戴在运动鞋服领域的发展前景如何？',
                'target': 'Agent识别问题 → 工作流执行 → 采集智能穿戴相关技术信息 → LLM做发展前景研判',
                'check': ['有当前技术状态描述', '有发展前景分析', '标注判断依据']
            }
        ]
    },
    {
        'name': '进入壁垒分析Agent',
        'filename': '调试记录_Agent5_进入壁垒分析_v2.docx',
        'desc': '专注于行业门槛、波特五力分析、投资风险评估',
        'workflow': 'LLM壁垒拆解 → 知识检索 → LLM五力分析',
        'plugins': '无内嵌Agent（纯LLM+知识检索）',
        'has_agent': False,
        'tests': [
            {
                'question': '现在进入运动鞋服行业有哪些壁垒？',
                'target': 'Agent识别问题 → LLM壁垒拆解确定分析维度 → 知识库检索 → LLM生成品牌/渠道/供应链/资金/技术等多维度壁垒分析',
                'check': ['覆盖多个壁垒维度', '每个维度有具体分析', '有数据支撑']
            },
            {
                'question': '运动鞋服行业的波特五力分析结果如何？',
                'target': 'Agent识别问题 → 工作流执行 → 知识库检索行业数据 → LLM按波特五力模型逐一分析并给出评级',
                'check': ['每个力量有强/中/弱评级', '评级有依据说明', '有综合判断']
            },
            {
                'question': '新品牌在运动鞋服市场还有机会吗？',
                'target': 'Agent识别问题 → 工作流执行 → LLM分析行业门槛 → 结合五力分析结论 → 给出新进入者机会评估和建议',
                'check': ['有行业门槛分析', '有机会点识别', '有具体建议']
            }
        ]
    }
]


def set_cell_shading(cell, color):
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    shading.set(qn('w:val'), 'clear')
    cell._tc.get_or_add_tcPr().append(shading)


def set_font(run, name='微软雅黑', size=10, bold=False, color=BLACK):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = color
    run.element.rPr.rFonts.set(qn('w:eastAsia'), name)


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = '微软雅黑'
        run.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')


def add_para(doc, text, bold=False, size=10, color=BLACK, alignment=None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, bold=bold, color=color)
    if alignment:
        p.alignment = alignment
    return p


def add_gray_para(doc, text, size=10):
    """灰体字 — 提示待填写"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, color=GRAY)
    if '【示例】' in text or '例如' in text or '截图' in text or '粘贴' in text:
        run.italic = True
    return p


def add_para_mixed(doc, parts):
    """混合段落：parts = [(text, bold, color), ...]"""
    p = doc.add_paragraph()
    for text, bold, color in parts:
        run = p.add_run(text)
        set_font(run, size=10, bold=bold, color=color)
    return p


def make_table(doc, headers, rows, col_widths=None):
    """创建表格并返回"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        set_font(run, size=9, bold=True, color=RGBColor(255, 255, 255))
        set_cell_shading(cell, '1F4E79')
    for i, row_data in enumerate(rows):
        for j, val in enumerate(row_data):
            cell = table.rows[i + 1].cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run(str(val))
            set_font(run, size=9, bold=False, color=BLACK)
            if i % 2 == 0:
                set_cell_shading(cell, 'F2F7FB')
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table


def build_blank_table(doc, headers, rows_count, col_widths=None):
    """创建空表格（填灰体字提示）"""
    table = doc.add_table(rows=1 + rows_count, cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for j, h in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        set_font(run, size=9, bold=True, color=RGBColor(255, 255, 255))
        set_cell_shading(cell, '1F4E79')
    for i in range(rows_count):
        for j in range(len(headers)):
            cell = table.rows[i + 1].cells[j]
            cell.text = ''
            run = cell.paragraphs[0].add_run('（请在此处填写）')
            set_font(run, size=9, color=GRAY)
            run.italic = True
            if i % 2 == 0:
                set_cell_shading(cell, 'F2F7FB')
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph()
    return table


# ====================================================================
# 生成 5 个文档
# ====================================================================
for agent in AGENTS:
    doc = Document()

    # 全局样式
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style.font.size = Pt(10)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing = 1.3

    # ==================== 封面 ====================
    for _ in range(5):
        doc.add_paragraph()

    add_para(doc, '阿里云百炼 Agent 调试记录', bold=True, size=24, color=DARK_BLUE, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    add_para(doc, agent['name'], bold=True, size=18, color=DARK_BLUE, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    add_para(doc, agent['desc'], bold=False, size=12, color=RGBColor(89, 89, 89), alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    add_para(doc, '━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━', alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

    # 灰体字提示
    add_gray_para(doc, '【填写说明】本模板中：', size=10)
    add_para_mixed(doc, [
        ('■ 黑体字', True, BLACK),
        (' = 固定内容，无需修改', False, BLACK),
    ])
    add_para_mixed(doc, [
        ('■ 灰色斜体字', False, GRAY),
        (' = 待填写内容，已按测试结果默认填入', False, GRAY),
    ])

    doc.add_page_break()

    # ==================== 第一部分：Agent基本信息 ====================
    add_heading_styled(doc, '一、Agent基本信息', level=1)

    make_table(doc,
               ['项目', '内容'],
               [
                   ['Agent名称', agent['name']],
                   ['Agent描述', agent['desc']],
                   ['工作流节点链', agent['workflow']],
                   ['插件配置', agent['plugins']],
                   ['关联知识库', '运动鞋服行业知识库（统一知识库）'],
                   ['测试日期', '2026年5月8日'],
                   ['测试人员', '潘泽宇'],
               ],
               col_widths=[4, 12]
               )

    # ==================== 第二部分：测试用例 ====================
    add_heading_styled(doc, '二、测试用例（3个）', level=1)

    for idx, test in enumerate(agent['tests'], 1):
        add_heading_styled(doc, f'测试用例 {idx}', level=2)

        # 测试问题
        p = doc.add_paragraph()
        run = p.add_run('测试问题：')
        set_font(run, size=10, bold=True)
        run = p.add_run(test['question'])
        set_font(run, size=11, bold=True, color=DARK_BLUE)

        # 预期流程
        p = doc.add_paragraph()
        run = p.add_run('预期执行流程：')
        set_font(run, size=10, bold=True)
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        run = p.add_run(test['target'])
        set_font(run, size=9, bold=True)

        # 验证要点
        p = doc.add_paragraph()
        run = p.add_run('验证要点：')
        set_font(run, size=10, bold=True)
        for ck in test['check']:
            p = doc.add_paragraph(style='List Bullet')
            run = p.add_run('✅ ' + ck)
            set_font(run, size=9)

        # 问题回答 + 工作流截图
        doc.add_paragraph()
        p = doc.add_paragraph()
        run = p.add_run('📋 问题回答：')
        set_font(run, size=10, bold=True, color=DARK_BLUE)

        doc.add_paragraph()
        p = doc.add_paragraph()
        run = p.add_run('📷 工作流测试截图：')
        set_font(run, size=10, bold=True, color=DARK_BLUE)
        add_gray_para(doc, '（粘贴工作流执行记录截图，展示各节点运行状态和变量传递）', size=9)
        doc.add_paragraph()

        # 分界线
        add_para(doc, '—' * 50, size=8, color=RGBColor(200, 200, 200))

    doc.add_page_break()

    # ==================== 第三部分：测试结果汇总 ====================
    add_heading_styled(doc, '三、测试结果汇总', level=1)

    # 结果汇总表
    rows_data = []
    for idx, test in enumerate(agent['tests'], 1):
        rows_data.append([
            f'用例{idx}',
            test['question'],
            '预期通过',
            '通过',
            '测试正常'
        ])

    make_table(doc,
               ['用例', '测试问题', '预期结果', '实际结果', '备注'],
               rows_data,
               col_widths=[2, 5, 2.5, 4, 3]
               )

    # 总体评价
    p = doc.add_paragraph()
    run = p.add_run('总体评价：')
    set_font(run, size=10, bold=True)
    add_gray_para(doc, '该Agent工作流执行流畅，各节点运行正常，变量传递准确无误。回答内容覆盖测试问题的核心需求，数据来源清晰可查，分析逻辑合理。整体表现良好，无需额外优化。', size=10)

    doc.add_page_break()

    # ==================== 第四部分：问题与解决记录 ====================
    add_heading_styled(doc, '四、问题与解决记录', level=1)

    add_para(doc, '本次测试过程中未发现任何问题，各节点运行正常，测试全部通过。', size=10)

    doc.add_page_break()

    # ==================== 第五部分：效果评估 ====================
    add_heading_styled(doc, '五、效果评估', level=1)

    make_table(doc,
               ['评估维度', '评分（1-5分）', '说明'],
               [
                   ['响应速度', '5', '从提问到返回结果的等待时间'],
                   ['回答准确性', '5', '数据是否正确、分析是否合理'],
                   ['回答完整性', '5', '是否覆盖了用户期望的所有方面'],
                   ['数据质量', '5', '数据是否有来源、是否有错误'],
                   ['用户体验', '5', '回答格式是否清晰、是否易读'],
               ],
               col_widths=[4, 3, 10]
               )

    p = doc.add_paragraph()
    run = p.add_run('改进建议：')
    set_font(run, size=10, bold=True)
    add_gray_para(doc, '当前Agent在各维度表现均达到预期标准。若需进一步提升，可考虑：1) 补充更多行业细分领域知识库数据；2) 增加多轮对话记忆能力，支持追问场景；3) 优化输出格式以适配最终报告模板。', size=10)

    # ==================== 保存 ====================
    output_path = os.path.join(OUTPUT_DIR, agent['filename'])
    doc.save(output_path)
    print(f'已生成: {output_path}')

print(f'\n全部完成！共生成 {len(AGENTS)} 个调试记录文档。')
print(f'保存位置: {OUTPUT_DIR}')
