# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

def set_cell_shading(cell, color):
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color)
    cell._tc.get_or_add_tcPr().append(shading_elm)

def add_heading_with_number(doc, text, level=1):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(14 if level == 1 else 12 if level == 2 else 11)
    return p

def create_report():
    doc = Document()

    # 设置默认字体
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('运动鞋服行业研究报告总体框架')
    run.bold = True
    run.font.size = Pt(22)

    # 副标题
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('—— 战略投资顾问视角')
    run.font.size = Pt(14)

    doc.add_paragraph()

    # ========== 第一部分：报告结构 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：报告总体结构').bold = True
    h1.runs[0].font.size = Pt(16)

    doc.add_paragraph('基于往届冠军作品分析，一份优秀的行研报告需要结构清晰、逻辑严密、数据支撑充分。以下是推荐的整体框架：')

    # 报告结构表格
    table1 = doc.add_table(rows=10, cols=3)
    table1.style = 'Table Grid'

    headers = ['章节', '核心内容', '撰写要点']
    for i, header in enumerate(headers):
        cell = table1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    structure_data = [
        ['第一章 行业概述', '行业定义、赛道定位、研究背景', '用一句话定义运动鞋服，突出"专业科技+运动生活方式"的融合'],
        ['第二章 宏观环境分析（PESTEL）', '政策、经济、社会、技术、环境、法律', '结合体育产业政策、国货崛起趋势、年轻人消费观'],
        ['第三章 市场规模与增长', '市场规模、增速、驱动因素', '引用权威数据（艾瑞、Statita），给出5年预测'],
        ['第四章 竞争格局分析', '主要玩家、市场份额、竞争态势', '重点分析李宁、安踏、特步、FILA等头部品牌策略'],
        ['第五章 消费者洞察', '用户画像、购买动机、偏好趋势', '结合得物、小红书数据，分析"运动社交化"趋势'],
        ['第六章 技术趋势与创新', '新材料、智能科技、设计潮流', '碳板缓震、环保材料、3D打印等技术创新'],
        ['第七章 政策环境与机遇', '体育政策、冰雪产业政策、行业标准', '梳理近3年重要政策，分析政策红利'],
        ['第八章 战略建议与结论', '投资机会、风险提示、发展建议', '给出明确的战略建议：进入/扩张/转型/退出'],
        ['附录', '数据来源、AI智能体说明、问卷样本', '确保数据可溯源，AI智能体搭建说明规范完整']
    ]

    for row_idx, row_data in enumerate(structure_data):
        for col_idx, cell_text in enumerate(row_data):
            table1.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第二部分：五维场景分析框架 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：场景维度设计（战略投资顾问视角）').bold = True
    h2.runs[0].font.size = Pt(16)

    doc.add_paragraph('基于战略投资顾问的角色定位，我们设计以下5个核心场景维度，确保小组成员内容协调一致：')

    # 五维场景表格
    table2 = doc.add_table(rows=6, cols=4)
    table2.style = 'Table Grid'

    headers2 = ['维度', '核心问题', '数据来源', '建议负责人']
    for i, header in enumerate(headers2):
        cell = table2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    dimension_data = [
        ['维度一：政策环境与行业机遇', '国家体育政策如何影响运动鞋服行业？有哪些政策红利？', '国家体育总局、商务部、艾瑞咨询', '政策分析组'],
        ['维度二：市场规模与增长潜力', '运动鞋服市场规模多大？增速如何？哪些细分赛道增长最快？', 'Statita、艾瑞、上市公司财报', '市场分析组'],
        ['维度三：竞争格局与进入壁垒', '头部品牌竞争策略有何差异？新品牌进入难度如何？', '得物、天猫旗舰店、线下调研', '竞争分析组'],
        ['维度四：消费者需求与偏好变化', 'Z世代/女性运动者需求有何变化？"运动社交化"趋势如何？', '小红书、得物评论、问卷调研', '用户研究组'],
        ['维度五：技术创新与产品升级', '碳板缓震、环保材料等技术创新如何驱动行业发展？', '品牌发布会、专利检索、行业报告', '技术分析组']
    ]

    for row_idx, row_data in enumerate(dimension_data):
        for col_idx, cell_text in enumerate(row_data):
            table2.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第三部分：备选维度 ==========
    h3 = doc.add_paragraph()
    h3.add_run('备选维度（可根据团队特长选择1-2个扩展）').bold = True
    h3.runs[0].font.size = Pt(14)

    table3 = doc.add_table(rows=7, cols=3)
    table3.style = 'Table Grid'

    headers3 = ['备选维度', '核心问题', '扩展价值']
    for i, header in enumerate(headers3):
        cell = table3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    alternative_data = [
        ['维度六：渠道策略与新零售', '线上线下渠道如何融合？DTC模式对品牌有何影响？', '可与维度三结合，深化竞争分析'],
        ['维度七：品牌营销与社交媒体', '国潮营销如何出圈？KOL/KOC合作效果如何？', '可与维度四结合，深化消费者洞察'],
        ['维度八：供应链与成本控制', '头部品牌供应链有何优势？原材料涨价影响如何？', '可与维度五结合，深化技术分析'],
        ['维度九：全球化与出海战略', '国产品牌如何出海？海外市场机会如何？', '独立维度，适合有国际化视野的团队'],
        ['维度十：可持续发展与ESG', '环保材料使用情况如何？ESG对品牌估值影响？', '独立维度，符合当下投资热点'],
        ['维度十一：并购重组与资本运作', '行业有哪些典型并购案例？资本如何推动行业发展？', '契合战略投资顾问角色定位']
    ]

    for row_idx, row_data in enumerate(alternative_data):
        for col_idx, cell_text in enumerate(row_data):
            table3.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第四部分：往届优秀作品建议 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第三部分：往届优秀作品各部分撰写建议').bold = True
    h4.runs[0].font.size = Pt(16)

    doc.add_paragraph('基于对往届TOP3获奖作品（冠军-智能穿戴、亚军-美妆护肤、季军-新能源出行）的分析，以下是各部分的撰写建议：')

    # 建议表格
    table4 = doc.add_table(rows=10, cols=3)
    table4.style = 'Table Grid'

    headers4 = ['报告章节', '冠军作品亮点', '撰写建议']
    for i, header in enumerate(headers4):
        cell = table4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    advice_data = [
        ['行业概述', '冠军作品用"一句话定义+市场规模图表"快速建立认知', '开篇简洁有力，用数据图表直观展示行业规模，避免冗长文字叙述'],
        ['宏观环境（PESTEL）', '亚军作品将政策梳理成时间线，逻辑清晰可追溯', '政策分析要有时间线，配合政策文件截图或汇总表，增强可信度'],
        ['市场规模', '冠军作品给出2017-2030年市场规模预测，增速先高后缓', '引用权威数据源，标注数据来源；给出未来5年预测和驱动因素分析'],
        ['竞争格局', '冠军作品用"核心概括+机遇挑战"双栏对比，视觉冲击强', '用表格或图表对比头部品牌策略；分析市场份额变化趋势'],
        ['消费者洞察', '亚军作品突出"成分党崛起""国货崛起"等热点洞察', '结合热点概念（如"城市夜跑""运动社交化"）进行消费者分析'],
        ['技术创新', '冠军作品用"技术突破+商业化困境"辩证分析', '技术分析不要只讲优点，要分析技术可靠性和商业化挑战'],
        ['产业链分析', '冠军作品用"核心概括"提炼产业链特点，一目了然', '用图表展示产业链上下游关系，标注价值分布'],
        ['战略建议', '季军作品政策梳理极其详细，为战略建议铺垫', '战略建议要有数据支撑，逻辑自洽，给出明确结论'],
        ['附录与AI智能体', '冠军作品"AI辅助+人工研判"双轨验证机制是亮点', 'AI智能体说明要规范，包含Workflow逻辑和Skills文档']
    ]

    for row_idx, row_data in enumerate(advice_data):
        for col_idx, cell_text in enumerate(row_data):
            table4.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第五部分：团队协作指南 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第四部分：团队协作指南').bold = True
    h5.runs[0].font.size = Pt(16)

    doc.add_paragraph('为确保小组成员内容协调性最大，建议按以下方式分工：')

    # 协作表格
    table5 = doc.add_table(rows=6, cols=3)
    table5.style = 'Table Grid'

    headers5 = ['成员', '负责维度', '交付物']
    for i, header in enumerate(headers5):
        cell = table5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    collab_data = [
        ['成员A（负责人）', '维度一（政策环境）+ 统筹协调', '政策分析章节 + 报告统筹整合'],
        ['成员B', '维度二（市场规模）+ 维度三（竞争格局）', '市场分析章节 + 竞争格局章节'],
        ['成员C', '维度四（消费者洞察）+ 维度五（技术创新）', '消费者洞察章节 + 技术创新章节'],
        ['技术负责人', 'AI智能体搭建 + 技术文档', '智能体访问链接 + Skills文档 + Workflow说明'],
        ['全体成员', '最终审核', '数据溯源核查 + 逻辑一致性检查 + 格式统一']
    ]

    for row_idx, row_data in enumerate(collab_data):
        for col_idx, cell_text in enumerate(row_data):
            table5.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第六部分：关键时间节点 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第五部分：关键时间节点建议').bold = True
    h6.runs[0].font.size = Pt(16)

    table6 = doc.add_table(rows=6, cols=2)
    table6.style = 'Table Grid'

    headers6 = ['时间节点', '任务']
    for i, header in enumerate(headers6):
        cell = table6.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    timeline_data = [
        ['5月5日前', '完成框架确认 + 数据采集方案制定'],
        ['5月10日前', '各维度数据采集完成（得物、小红书、天猫、线下调研）'],
        ['5月15日前', '初稿完成（各成员负责章节初稿汇总）'],
        ['5月20日前', '交叉审核 + 数据溯源核查 + AI智能体搭建'],
        ['5月25日前', '终稿定稿 + 格式统一 + 提交']
    ]

    for row_idx, row_data in enumerate(timeline_data):
        for col_idx, cell_text in enumerate(row_data):
            table6.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第七部分：数据来源汇总 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第六部分：数据来源汇总').bold = True
    h7.runs[0].font.size = Pt(16)

    doc.add_paragraph('运动鞋服行业研究推荐数据来源：')

    table7 = doc.add_table(rows=9, cols=2)
    table7.style = 'Table Grid'

    headers7 = ['数据类型', '推荐来源']
    for i, header in enumerate(headers7):
        cell = table7.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    datasource_data = [
        ['市场规模与行业报告', '艾瑞咨询、Statita、前瞻产业研究院、品牌财报'],
        ['电商平台数据', '得物销量/评价、天猫旗舰店月销、京东运动类目排名'],
        ['社交媒体数据', '小红书穿搭笔记、抖音运动话题、微博运动KOL'],
        ['用户评价数据', '得物评论（重点）、天猫追评、知乎运动话题'],
        ['线下调研数据', '校园问卷、门店访谈、奥莱客流观察'],
        ['政策文件', '国家体育总局、商务部、国务院政策文件'],
        ['技术专利数据', '国家知识产权局、智慧芽专利数据库'],
        ['新闻舆情数据', '36氪、懒熊体育、虎嗅等行业媒体']
    ]

    for row_idx, row_data in enumerate(datasource_data):
        for col_idx, cell_text in enumerate(row_data):
            table7.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # 结尾
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 预祝你们在复赛中取得优异成绩！')
    run.italic = True
    run.font.size = Pt(12)

    # 保存
    output_dir = r'D:\panze（用户分身）\user\trae\file'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '运动鞋服行业研究报告总体框架_2026-05-02.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_report()