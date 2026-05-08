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

def create_execution_plan():
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('运动鞋服行业研究报告——5个场景维度执行方案')
    run.bold = True
    run.font.size = Pt(22)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('战略投资顾问视角 | 复赛阶段')
    run.font.size = Pt(14)
    doc.add_paragraph()

    # 说明
    note = doc.add_paragraph()
    run = note.add_run('【说明】每个场景维度按照"明确需求 -> 中间步骤 -> 内容输出"的工作流设计，')
    run.font.size = Pt(10)
    run = note.add_run('每个中间步骤包含"研究目标+选用AI工具+具体方法说明+最终结论"的执行策略。')
    run.font.size = Pt(10)
    doc.add_paragraph()

    # ========== 场景维度1：市场规模与增速测算 ==========
    h1 = doc.add_paragraph()
    h1.add_run('【场景维度1】市场规模与增速测算').bold = True
    h1.runs[0].font.size = Pt(16)

    # 工作流图示意
    p_flow = doc.add_paragraph()
    p_flow.add_run('工作流：').bold = True
    p_flow.add_run('明确需求 → 数据采集与清洗 → 市场规模建模 → 增速预测分析 → 内容输出')

    doc.add_paragraph()

    # 步骤详情表格
    table1 = doc.add_table(rows=6, cols=4)
    table1.style = 'Table Grid'

    headers = ['步骤', '环节名称', '执行策略', '工具/配置文件']
    for i, header in enumerate(headers):
        cell = table1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    step1_data = [
        ['步骤1', '明确需求', '研究目标：明确运动鞋服行业市场规模测算的核心问题——整体市场规模、细分赛道占比、未来5年增速预测。选用AI工具：ChatGPT 4.0作为研究助手。具体方法：通过对话明确测算口径（如统计范围是否包含运动配件）、数据时间跨度（2019-2024年历史数据，2025-2029年预测）。最终结论：确定以艾瑞咨询、Statita为主要数据源，聚焦鞋类、服装两大核心品类。', 'ChatGPT 4.0'],
        ['步骤2', '数据采集与清洗', '研究目标：收集多源数据并清洗整合。选用AI工具：Python爬虫脚本（AI生成）、Excel数据清洗工具。具体方法：1）用AI生成爬虫脚本爬取得物、天猫运动鞋服类目销量数据；2）用AI辅助清洗财报数据，统一统计口径；3）识别并处理异常值。最终结论：获得2019-2024年运动鞋服市场规模面板数据，包含分品类、分渠道维度。', 'Python爬虫脚本、Excel数据清洗工具'],
        ['步骤3', '市场规模建模', '研究目标：构建市场规模测算模型。选用AI工具：数据分析AI助手（如豆包数据分析）、Tableau。具体方法：1）用AI辅助设计市场规模测算公式（市场规模=人均消费×目标人群规模）；2）结合历史数据校准模型参数；3）生成可视化图表。最终结论：建立包含价格指数、消费人数、品类渗透率的综合测算模型。', '数据分析AI助手、Tableau'],
        ['步骤4', '增速预测分析', '研究目标：预测未来5年市场增速。选用AI工具：时间序列预测模型（AI生成）、行业报告AI解读。具体方法：1）用AI生成ARIMA模型进行时间序列预测；2）分析政策红利、消费趋势对增速的影响；3）给出乐观/中性/悲观三种情景预测。最终结论：预测2025-2029年运动鞋服市场复合增长率约12%-15%，专业运动品类增速领先。', '时间序列预测模型、行业报告AI解读'],
        ['步骤5', '内容输出', '研究目标：输出市场规模分析章节。选用AI工具：文档撰写AI（如豆包文档）。具体方法：1）AI辅助整理数据图表；2）生成专业分析文案；3）人工审核数据来源标注。最终结论：完成第三章"市场规模与增长"章节，包含市场规模图表、增速分析、驱动因素解读。', '文档撰写AI']
    ]

    for row_idx, row_data in enumerate(step1_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table1.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            if col_idx == 2:
                cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 场景维度2：竞争阵营与梯队划分 ==========
    h2 = doc.add_paragraph()
    h2.add_run('【场景维度2】竞争阵营与梯队划分').bold = True
    h2.runs[0].font.size = Pt(16)

    p_flow = doc.add_paragraph()
    p_flow.add_run('工作流：').bold = True
    p_flow.add_run('明确需求 → 竞品数据采集 → 竞争维度分析 → 梯队划分建模 → 内容输出')

    doc.add_paragraph()

    table2 = doc.add_table(rows=6, cols=4)
    table2.style = 'Table Grid'

    headers = ['步骤', '环节名称', '执行策略', '工具/配置文件']
    for i, header in enumerate(headers):
        cell = table2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    step2_data = [
        ['步骤1', '明确需求', '研究目标：明确竞争格局分析的核心维度——市场份额、品牌定位、竞争策略差异。选用AI工具：ChatGPT 4.0。具体方法：通过对话明确分析范围（国内市场为主，含FILA等国际品牌在华表现）、竞争维度（品牌力、产品力、渠道力）。最终结论：确定以李宁、安踏、特步、FILA、MAIA ACTIVE为核心研究对象。', 'ChatGPT 4.0'],
        ['步骤2', '竞品数据采集', '研究目标：收集竞品多维度数据。选用AI工具：得物数据爬虫（AI生成）、小红书评论分析工具。具体方法：1）爬取得物平台各品牌销量、评论数据；2）分析小红书品牌声量与用户评价；3）整理上市公司财报数据。最终结论：获得各品牌市场份额、用户口碑、财务表现等数据。', '得物数据爬虫、小红书评论分析工具'],
        ['步骤3', '竞争维度分析', '研究目标：从多维度分析品牌竞争力。选用AI工具：竞争分析AI助手。具体方法：1）用AI构建品牌竞争力评估体系（品牌认知度、产品创新、渠道覆盖、用户粘性）；2）对各品牌进行打分评估；3）生成竞争矩阵图。最终结论：明确各品牌竞争优势——李宁品牌力强，安踏渠道覆盖广，特步性价比突出。', '竞争分析AI助手'],
        ['步骤4', '梯队划分建模', '研究目标：建立品牌梯队划分模型。选用AI工具：聚类分析模型（AI生成）。具体方法：1）选取市场份额、品牌溢价、增速三个核心指标；2）用K-means聚类算法划分梯队；3）人工校验聚类结果合理性。最终结论：将品牌分为第一梯队（安踏、李宁）、第二梯队（特步、FILA）、第三梯队（MAIA ACTIVE等新兴品牌）。', '聚类分析模型'],
        ['步骤5', '内容输出', '研究目标：输出竞争格局分析章节。选用AI工具：文档撰写AI。具体方法：1）AI生成竞争格局分析文案；2）生成品牌梯队图、竞争矩阵图；3）人工审核确保分析逻辑连贯。最终结论：完成第四章"竞争格局分析"章节，包含品牌梯队划分、竞争策略对比、市场份额变化趋势。', '文档撰写AI']
    ]

    for row_idx, row_data in enumerate(step2_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table2.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            if col_idx == 2:
                cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 场景维度3：核心消费人群画像 ==========
    h3 = doc.add_paragraph()
    h3.add_run('【场景维度3】核心消费人群画像').bold = True
    h3.runs[0].font.size = Pt(16)

    p_flow = doc.add_paragraph()
    p_flow.add_run('工作流：').bold = True
    p_flow.add_run('明确需求 → 用户数据采集 → 画像维度分析 → 需求痛点挖掘 → 内容输出')

    doc.add_paragraph()

    table3 = doc.add_table(rows=6, cols=4)
    table3.style = 'Table Grid'

    headers = ['步骤', '环节名称', '执行策略', '工具/配置文件']
    for i, header in enumerate(headers):
        cell = table3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    step3_data = [
        ['步骤1', '明确需求', '研究目标：明确用户画像分析的核心维度——人口统计学特征、消费行为、需求偏好。选用AI工具：ChatGPT 4.0。具体方法：通过对话明确分析重点（Z世代、女性消费者）、数据来源（得物、小红书、问卷）。最终结论：确定从年龄、性别、地域、消费频次、购买动机五个维度构建用户画像。', 'ChatGPT 4.0'],
        ['步骤2', '用户数据采集', '研究目标：收集多渠道用户数据。选用AI工具：问卷星（AI辅助设计问卷）、得物评论爬取工具。具体方法：1）AI辅助设计用户调研问卷，发放收集1000+份有效样本；2）爬取得物平台用户评论数据5000+条；3）分析小红书穿搭笔记用户标签。最终结论：获得包含人口统计、消费行为、产品偏好的多维度用户数据。', '问卷星、得物评论爬取工具'],
        ['步骤3', '画像维度分析', '研究目标：构建用户画像体系。选用AI工具：用户画像分析AI。具体方法：1）用AI进行用户分群（K-means聚类）；2）分析不同群体的消费特征；3）生成用户画像标签体系。最终结论：识别出四类核心人群——专业运动爱好者、潮流穿搭达人、健康生活追求者、性价比敏感型消费者。', '用户画像分析AI'],
        ['步骤4', '需求痛点挖掘', '研究目标：挖掘用户需求与痛点。选用AI工具：NLP情感分析工具、主题模型（LDA）。具体方法：1）对评论数据进行情感分析；2）用LDA模型提取用户讨论主题；3）识别高频痛点词（如"透气性差""价格偏高"）。最终结论：总结出用户核心需求——专业性能、时尚外观、舒适体验，痛点——价格敏感度、尺码不准、售后不便。', 'NLP情感分析工具、LDA主题模型'],
        ['步骤5', '内容输出', '研究目标：输出消费者洞察章节。选用AI工具：文档撰写AI。具体方法：1）AI生成用户画像分析文案；2）制作用户画像图、需求雷达图；3）人工补充定性分析。最终结论：完成第五章"消费者洞察"章节，包含用户画像、需求分析、痛点总结。', '文档撰写AI']
    ]

    for row_idx, row_data in enumerate(step3_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table3.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            if col_idx == 2:
                cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 场景维度4：研发趋势与技术壁垒 ==========
    h4 = doc.add_paragraph()
    h4.add_run('【场景维度4】研发趋势与技术壁垒').bold = True
    h4.runs[0].font.size = Pt(16)

    p_flow = doc.add_paragraph()
    p_flow.add_run('工作流：').bold = True
    p_flow.add_run('明确需求 → 技术数据采集 → 专利分析 → 技术成熟度评估 → 内容输出')

    doc.add_paragraph()

    table4 = doc.add_table(rows=6, cols=4)
    table4.style = 'Table Grid'

    headers = ['步骤', '环节名称', '执行策略', '工具/配置文件']
    for i, header in enumerate(headers):
        cell = table4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    step4_data = [
        ['步骤1', '明确需求', '研究目标：明确技术分析的核心方向——运动鞋服关键技术、研发趋势、技术壁垒。选用AI工具：ChatGPT 4.0。具体方法：通过对话明确分析重点（碳板技术、环保材料、智能科技）、数据来源（专利数据库、品牌发布会）。最终结论：确定聚焦材料创新、结构设计、智能功能三大技术方向。', 'ChatGPT 4.0'],
        ['步骤2', '技术数据采集', '研究目标：收集技术相关数据。选用AI工具：专利检索工具（智慧芽AI助手）、品牌官网信息提取工具。具体方法：1）用AI检索运动鞋服领域专利数据（近5年）；2）分析品牌发布会技术亮点；3）整理行业报告技术趋势内容。最终结论：获得专利申请量、技术关键词、品牌技术投入等数据。', '智慧芽AI助手、品牌官网信息提取工具'],
        ['步骤3', '专利分析', '研究目标：分析技术专利布局。选用AI工具：专利分析AI。具体方法：1）统计主要品牌专利申请数量与趋势；2）分析专利技术领域分布；3）识别核心技术专利持有者。最终结论：安踏专利数量领先，碳板缓震、环保材料是专利申请热点领域。', '专利分析AI'],
        ['步骤4', '技术成熟度评估', '研究目标：评估技术商业化前景。选用AI工具：技术成熟度评估模型（AI生成）。具体方法：1）用AI构建技术成熟度曲线；2）分析各技术的商业化阶段；3）预测技术演进路径。最终结论：碳板技术已进入成熟期，智能穿戴技术处于成长期，生物基材料技术处于导入期。', '技术成熟度评估模型'],
        ['步骤5', '内容输出', '研究目标：输出技术趋势分析章节。选用AI工具：文档撰写AI。具体方法：1）AI生成技术趋势分析文案；2）制作技术发展时间线、专利分布图；3）人工补充技术壁垒分析。最终结论：完成第六章"技术趋势与创新"章节，包含技术发展趋势、专利分析、技术壁垒评估。', '文档撰写AI']
    ]

    for row_idx, row_data in enumerate(step4_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table4.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            if col_idx == 2:
                cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 场景维度5：行业进入壁垒分析 ==========
    h5 = doc.add_paragraph()
    h5.add_run('【场景维度5】行业进入壁垒分析').bold = True
    h5.runs[0].font.size = Pt(16)

    p_flow = doc.add_paragraph()
    p_flow.add_run('工作流：').bold = True
    p_flow.add_run('明确需求 → 壁垒要素识别 → 壁垒强度评估 → 新进入者机会分析 → 内容输出')

    doc.add_paragraph()

    table5 = doc.add_table(rows=6, cols=4)
    table5.style = 'Table Grid'

    headers = ['步骤', '环节名称', '执行策略', '工具/配置文件']
    for i, header in enumerate(headers):
        cell = table5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    step5_data = [
        ['步骤1', '明确需求', '研究目标：明确进入壁垒分析的核心要素——品牌壁垒、渠道壁垒、技术壁垒、供应链壁垒。选用AI工具：ChatGPT 4.0。具体方法：通过对话明确分析框架（波特五力模型）、重点关注要素（品牌认知、渠道网络、研发投入）。最终结论：确定从品牌、渠道、技术、供应链、资金五个维度分析进入壁垒。', 'ChatGPT 4.0'],
        ['步骤2', '壁垒要素识别', '研究目标：识别行业主要壁垒要素。选用AI工具：行业分析AI助手。具体方法：1）分析头部品牌品牌价值（Interbrand榜单）；2）研究渠道布局（线下门店数量、线上旗舰店表现）；3）分析供应链集中度（前五大供应商占比）。最终结论：识别出品牌认知度、渠道覆盖、技术专利、供应链控制四大核心壁垒。', '行业分析AI助手'],
        ['步骤3', '壁垒强度评估', '研究目标：量化评估各壁垒强度。选用AI工具：壁垒评估模型（AI生成）。具体方法：1）构建壁垒强度评分体系（1-5分）；2）对各壁垒要素进行评分；3）计算综合壁垒指数。最终结论：品牌壁垒强度最高（4.5分），渠道壁垒次之（4.0分），技术壁垒中等（3.5分），供应链壁垒较低（3.0分）。', '壁垒评估模型'],
        ['步骤4', '新进入者机会分析', '研究目标：分析新品牌进入机会。选用AI工具：市场机会分析AI。具体方法：1）识别细分市场空白（如女性专业运动、中老年运动）；2）分析差异化定位机会；3）评估新兴渠道机会（DTC模式）。最终结论：新品牌可通过差异化定位（如专注女性运动细分）、新兴渠道切入市场，但需突破品牌壁垒。', '市场机会分析AI'],
        ['步骤5', '内容输出', '研究目标：输出进入壁垒分析章节。选用AI工具：文档撰写AI。具体方法：1）AI生成进入壁垒分析文案；2）制作壁垒强度雷达图、进入机会矩阵；3）人工补充投资建议。最终结论：完成第七章"行业进入壁垒分析"章节，包含壁垒评估、机会分析、投资建议。', '文档撰写AI']
    ]

    for row_idx, row_data in enumerate(step5_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table5.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            if col_idx == 2:
                cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== AI工具汇总 ==========
    h6 = doc.add_paragraph()
    h6.add_run('附录：使用的AI工具汇总').bold = True
    h6.runs[0].font.size = Pt(14)

    table_ai = doc.add_table(rows=12, cols=2)
    table_ai.style = 'Table Grid'

    ai_data = [
        ['工具名称', '用途'],
        ['ChatGPT 4.0', '研究助手，明确需求、设计方案'],
        ['Python爬虫脚本', '数据采集（得物、天猫等）'],
        ['Excel数据清洗工具', '数据清洗与整合'],
        ['数据分析AI助手', '市场规模建模、统计分析'],
        ['Tableau', '数据可视化'],
        ['时间序列预测模型', '增速预测'],
        ['竞争分析AI助手', '品牌竞争力评估'],
        ['聚类分析模型', '用户分群、品牌梯队划分'],
        ['NLP情感分析工具', '用户评论情感分析'],
        ['智慧芽AI助手', '专利检索与分析'],
        ['文档撰写AI', '章节内容撰写']
    ]

    for row_idx, row_data in enumerate(ai_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_ai.rows[row_idx].cells[col_idx]
            cell.text = cell_text
            if row_idx == 0:
                cell.paragraphs[0].runs[0].bold = True
                set_cell_shading(cell, 'D9E2F3')

    doc.add_paragraph()

    # 结尾
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 执行方案完成，可按此方案分工协作！')
    run.italic = True
    run.font.size = Pt(12)

    # 保存
    output_dir = r'D:\panze（用户分身）\user\trae\file'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '运动鞋服行业研究报告_5场景维度执行方案_2026-05-03.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_execution_plan()