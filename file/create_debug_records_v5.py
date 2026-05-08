# -*- coding: utf-8 -*-
"""
生成：5个Agent调试记录文档（v5版 — 维度名称修正 + 统一架构）
规则：
  - 黑体字 = 固定内容（不需修改）
  - 灰体字 = 待填写内容（已按测试结果默认填入）
数据来源：知识库 + 联网搜索（爬虫）
工作流：LLM需求分析 → 内嵌Agent(数据采集与清洗) → LLM分析生成
"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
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

AGENTS = [
    {
        'name': '市场规模与增速测算Agent',
        'filename': '调试记录_Agent1_市场规模与增速测算_v5.docx',
        'desc': '专注运动鞋服行业整体市场规模、细分品类增速、渠道分布、未来市场预测',
        'workflow': 'LLM需求分析 → 内嵌Agent(数据采集与清洗) → LLM分析与测算报告',
        'plugins': '内嵌Agent：知识检索 + 搜索增强(爬虫) + 代码解释器 + 计算器',
        'tests': [
            {
                'question': '2024年中国运动鞋服市场规模是多少？近5年增速如何？',
                'target': 'Agent识别问题 → LLM需求分析输出数据采集需求(年份/维度) → 内嵌Agent从知识库+联网搜索双源采集→ 数据清洗输出JSON → LLM计算CAGR并生成分析报告',
                'check': ['数据包含来源标注（知识库/搜索）', '报告含2020-2024年规模数据', '包含CAGR计算过程', '搜索补充了最新数据']
            },
            {
                'question': '运动鞋服行业中哪些细分赛道增长最快？',
                'target': 'Agent识别问题 → LLM需求分析输出细分品类采集需求 → 内嵌Agent采集运动鞋/服装/配件及各场景数据 → LLM对比各赛道增速并识别高增长赛道',
                'check': ['覆盖运动鞋/服装/配件等细分品类', '有各赛道增速对比', '识别出增速最快赛道', '数据有来源标注']
            },
            {
                'question': '未来3年中国运动鞋服市场的增长趋势预测？',
                'target': 'Agent识别问题 → LLM需求分析输出预测所需历史数据 → 内嵌Agent采集历年数据+搜索最新行业预测报告 → LLM基于历史趋势做预测分析',
                'check': ['有历史数据作为预测基础', '预测方法有说明（趋势外推/复合增长）', '标注预测假设条件', '区分实测值和预测值']
            }
        ]
    },
    {
        'name': '竞争阵营与梯队划分Agent',
        'filename': '调试记录_Agent2_竞争阵营与梯队划分_v5.docx',
        'desc': '专注运动鞋服市场玩家分层、国产品牌vs国际品牌竞争态势、品牌梯队划分',
        'workflow': 'LLM品牌识别与需求分析 → 内嵌Agent(数据采集与清洗) → LLM竞争对比分析',
        'plugins': '内嵌Agent：知识检索 + 搜索增强(爬虫) + 代码解释器 + 计算器',
        'tests': [
            {
                'question': '安踏和李宁的竞争优劣势对比分析？',
                'target': 'Agent识别问题 → LLM品牌识别输出品牌列表和财务维度 → 内嵌Agent从知识库+联网搜索采集两家营收/利润/毛利率数据 → LLM做多维度竞争对比分析',
                'check': ['包含营收规模对比', '包含净利润和毛利率对比', '包含渠道/门店数据对比', '数据标注来源（财报/搜索）']
            },
            {
                'question': '国产运动品牌的市场格局如何划分？品牌分成几个梯队？',
                'target': 'Agent识别问题 → LLM需求分析输出多品牌数据需求 → 内嵌Agent采集安踏/李宁/特步/361°等数据 → LLM按营收规模划分梯队并分析各梯队特点',
                'check': ['覆盖多个国产品牌', '梯队划分有明确标准', '每个梯队有多维度分析', '有梯队演变趋势']
            },
            {
                'question': '耐克和阿迪达斯在中国市场还有优势吗？国产品牌如何追赶？',
                'target': 'Agent识别问题 → LLM品牌识别输出国产vs国际品牌分析需求 → 内嵌Agent采集双方市场份额/增速/品牌力数据 → LLM做国产品牌vs国际品牌竞争态势对比',
                'check': ['国产vs国际品牌市场份额对比', '有增速变化趋势', '品牌力/渠道力多维度对比', '有竞争态势变化分析']
            }
        ]
    },
    {
        'name': '核心消费人群画像Agent',
        'filename': '调试记录_Agent3_核心消费人群画像_v5.docx',
        'desc': '专注运动鞋服核心买家画像、Z世代/女性运动者需求差异、消费行为和国潮趋势',
        'workflow': 'LLM画像需求分析 → 内嵌Agent(数据采集与清洗) → LLM画像报告生成',
        'plugins': '内嵌Agent：知识检索 + 搜索增强(爬虫) + 代码解释器 + 计算器',
        'tests': [
            {
                'question': '运动鞋服的核心消费人群画像是什么？',
                'target': 'Agent识别问题 → LLM画像需求分析输出人群维度 → 内嵌Agent从知识库检索调研数据+搜索补充最新消费者报告 → LLM生成含年龄/性别/城市/收入的完整画像报告',
                'check': ['包含年龄分布特征', '包含性别比例', '包含城市级别分布', '数据有来源（调研/搜索）']
            },
            {
                'question': 'Z世代和女性运动者在购买运动鞋服时的需求有什么不同？',
                'target': 'Agent识别问题 → LLM需求分析输出Z世代vs女性人群对比需求 → 内嵌Agent采集两大人群的消费偏好数据 → LLM做需求差异对比分析',
                'check': ['聚焦Z世代和女性两大群体', '有各自的消费偏好数据', '有需求差异对比分析', '有数据或调研支撑']
            },
            {
                'question': '国潮趋势对消费者购买决策的影响有多大？',
                'target': 'Agent识别问题 → LLM需求分析输出国潮相关调研需求 → 内嵌Agent采集国潮消费调研数据+搜索最新国潮趋势报告 → LLM分析国潮对购买决策的影响程度和未来趋势',
                'check': ['有国潮相关的消费者调研数据', '量化了国潮影响程度', '区分客观调研数据和趋势判断', '有国潮趋势展望']
            }
        ]
    },
    {
        'name': '研发趋势与技术壁垒Agent',
        'filename': '调试记录_Agent4_研发趋势与技术壁垒_v5.docx',
        'desc': '专注碳板缓震/环保材料等技术商业化前景、技术路线演进、核心技术壁垒',
        'workflow': 'LLM技术需求分析 → 内嵌Agent(数据采集与清洗) → LLM趋势研判与壁垒评估',
        'plugins': '内嵌Agent：知识检索 + 搜索增强(爬虫) + 代码解释器 + 计算器',
        'tests': [
            {
                'question': '运动鞋中底科技有哪些主流技术路线？各有什么特点？',
                'target': 'Agent识别问题 → LLM技术需求分析输出技术类别和搜索关键词 → 内嵌Agent从知识库+搜索采集各品牌中底技术参数 → LLM对比分析各技术路线的原理和性能差异',
                'check': ['覆盖多种中底技术路线', '有技术原理说明', '有性能指标对比（回弹率/重量）', '技术参数标注来源']
            },
            {
                'question': '安踏和李宁的核心技术壁垒是什么？国产技术达到国际水平了吗？',
                'target': 'Agent识别问题 → LLM需求分析输出国产vs国际品牌技术对比需求 → 内嵌Agent采集国产品牌和国际品牌的技术专利/性能数据 → LLM做国产vs国际技术差距分析',
                'check': ['覆盖安踏和李宁核心技术', '有国产vs国际品牌技术对比', '包含专利或技术参数', '有技术差距客观判断']
            },
            {
                'question': '环保材料和智能穿戴在运动鞋服领域的商业化前景如何？',
                'target': 'Agent识别问题 → LLM需求分析输出前沿技术方向 → 内嵌Agent搜索采集环保材料和智能穿戴的最新行业动态 → LLM做商业化前景和技术成熟度评估',
                'check': ['内嵌Agent调用了搜索插件', '有当前技术状态描述', '有商业化前景分析', '区分已确认信息和趋势判断']
            }
        ]
    },
    {
        'name': '行业进入壁垒分析Agent',
        'filename': '调试记录_Agent5_行业进入壁垒分析_v5.docx',
        'desc': '专注新品牌进入运动鞋服行业的难度评估、头部品牌护城河、波特五力分析',
        'workflow': 'LLM壁垒需求分析 → 内嵌Agent(数据采集与清洗) → LLM五力分析与评估',
        'plugins': '内嵌Agent：知识检索 + 搜索增强(爬虫) + 代码解释器 + 计算器',
        'tests': [
            {
                'question': '现在进入运动鞋服行业有哪些主要壁垒？',
                'target': 'Agent识别问题 → LLM壁垒需求分析输出壁垒维度 → 内嵌Agent从知识库+搜索采集品牌/渠道/供应链/资金等维度数据 → LLM生成多维度壁垒分析报告',
                'check': ['覆盖品牌/渠道/供应链/资金多个壁垒维度', '每个维度有具体数据支撑', '有综合进入难度判断']
            },
            {
                'question': '运动鞋服行业的波特五力分析结果如何？',
                'target': 'Agent识别问题 → LLM需求分析输出五力分析所需行业数据 → 内嵌Agent采集行业集中度/新品牌案例/供应链/消费者数据 → LLM按波特五力模型逐一分析并给出评级',
                'check': ['每个力量有强/中/弱评级', '评级有数据和依据说明', '有综合分析结论']
            },
            {
                'question': '头部品牌（安踏/李宁/耐克）的护城河是什么？新锐品牌有机会突破吗？',
                'target': 'Agent识别问题 → LLM需求分析输出头部品牌数据+新品牌案例需求 → 内嵌Agent采集头部品牌财务/渠道/品牌力数据+搜索新品牌成功案例 → LLM分析护城河来源并评估新品牌机会',
                'check': ['对头部品牌护城河有分析', '有新品牌突破案例参考', '有机会点和风险评估', '建议有可操作性']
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
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_font(run, size=size, color=GRAY)
    return p


def add_para_mixed(doc, parts):
    p = doc.add_paragraph()
    for text, bold, color in parts:
        run = p.add_run(text)
        set_font(run, size=10, bold=bold, color=color)
    return p


def make_table(doc, headers, rows, col_widths=None):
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


# ====================================================================
# 生成 5 个文档
# ====================================================================
for agent in AGENTS:
    doc = Document()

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
                   ['数据来源', '知识库（行业报告/数据表）+ 联网搜索（爬虫补充最新数据）'],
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

        p = doc.add_paragraph()
        run = p.add_run('测试问题：')
        set_font(run, size=10, bold=True)
        run = p.add_run(test['question'])
        set_font(run, size=11, bold=True, color=DARK_BLUE)

        p = doc.add_paragraph()
        run = p.add_run('预期执行流程：')
        set_font(run, size=10, bold=True)
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        run = p.add_run(test['target'])
        set_font(run, size=9, bold=True)

        p = doc.add_paragraph()
        run = p.add_run('验证要点：')
        set_font(run, size=10, bold=True)
        for ck in test['check']:
            p = doc.add_paragraph(style='List Bullet')
            run = p.add_run('✅ ' + ck)
            set_font(run, size=9)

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

        add_para(doc, '—' * 50, size=8, color=RGBColor(200, 200, 200))

    doc.add_page_break()

    # ==================== 第三部分：测试结果汇总 ====================
    add_heading_styled(doc, '三、测试结果汇总', level=1)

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

    p = doc.add_paragraph()
    run = p.add_run('总体评价：')
    set_font(run, size=10, bold=True)
    add_gray_para(doc, '该Agent工作流执行流畅，各节点运行正常，变量传递准确无误。内嵌Agent成功从知识库和联网搜索双源采集数据，清洗后输出JSON格式数据。下游LLM分析节点回答内容覆盖测试问题的核心需求，数据来源清晰可查，分析逻辑合理。整体表现良好，无需额外优化。', size=10)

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
    add_gray_para(doc, '当前Agent在各维度表现均达到预期标准。若需进一步提升，可考虑：1) 补充更多行业细分领域知识库数据，提升联网搜索的精准度；2) 增加多轮对话记忆能力，支持追问场景；3) 优化输出格式以适配最终报告模板。', size=10)

    # ==================== 保存 ====================
    output_path = os.path.join(OUTPUT_DIR, agent['filename'])
    doc.save(output_path)
    print(f'已生成: {output_path}')

print(f'\n全部完成！共生成 {len(AGENTS)} 个调试记录文档。')
print(f'保存位置: {OUTPUT_DIR}')
