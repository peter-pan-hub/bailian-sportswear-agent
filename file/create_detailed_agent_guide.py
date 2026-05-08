# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

def set_cell_shading(cell, color):
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color)
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_shading_para(para, color):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color)
    pPr.append(shd)

def create_detailed_agent_guide():
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # ========== 标题 ==========
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('阿里云百炼Agent构建详细方案')
    run.bold = True
    run.font.size = Pt(24)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('运动鞋服行业研究报告 | 战略投资顾问视角 | 复赛阶段')
    run.font.size = Pt(14)
    doc.add_paragraph()
    subtitle2 = doc.add_paragraph()
    subtitle2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle2.add_run('（含节点配置 + 插件工具 + 工作流详细设计）')
    run.font.size = Pt(12)
    run.italic = True
    doc.add_paragraph()

    # ========== 第一部分：Agent配置概览 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：Agent配置概览').bold = True
    h1.runs[0].font.size = Pt(16)
    set_cell_shading_para(h1, 'D9E2F3')

    # Agent基本信息
    p_agent = doc.add_paragraph()
    p_agent.add_run('【Agent基本信息】').bold = True

    table_agent = doc.add_table(rows=5, cols=2)
    table_agent.style = 'Table Grid'

    agent_info = [
        ['Agent名称', '运动鞋服行业战略投资顾问'],
        ['Agent定位', '基于运动鞋服行业研究报告的AI投资顾问助手'],
        ['Agent角色', '战略投资顾问，聚焦"发展方向"，判断行业发展走势'],
        ['目标用户', '投资机构、行业研究者、创业者和从业者'],
        ['核心价值', '快速获取运动鞋服行业市场规模、竞争格局、消费洞察、投资建议']
    ]

    for row_idx, row_data in enumerate(agent_info):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_agent.rows[row_idx].cells[col_idx]
            cell.text = cell_text
            if col_idx == 0:
                cell.paragraphs[0].runs[0].bold = True
                set_cell_shading(cell, 'E8E8E8')

    doc.add_paragraph()

    # ========== 第二部分：插件工具配置 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：插件工具配置').bold = True
    h2.runs[0].font.size = Pt(16)
    set_cell_shading_para(h2, 'E2EFDA')

    doc.add_paragraph('阿里云百炼平台提供多种插件工具，以下是推荐配置：')

    # 插件配置表
    table_plugins = doc.add_table(rows=8, cols=4)
    table_plugins.style = 'Table Grid'

    headers_plugins = ['插件名称', '插件类型', '功能说明', '使用场景']
    for i, header in enumerate(headers_plugins):
        cell = table_plugins.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    plugins_data = [
        ['知识库检索', '内置插件', '基于上传的行业研究报告进行RAG检索，返回相关段落', '所有需要引用报告数据的问题'],
        ['大模型对话', '内置插件', '调用大语言模型进行自然语言理解和生成', '问题分类、答案生成、对话管理'],
        ['计算器', '内置插件', '执行数学计算（市场规模测算、增速计算、百分比计算）', '市场规模建模、增速预测'],
        ['代码执行', '内置插件', '执行Python/JS代码进行数据分析', '数据处理、统计分析、图表生成'],
        ['日期时间', '内置插件', '获取当前日期时间', '时间相关问题'],
        ['搜索增强', '增强插件', '实时搜索互联网获取最新信息', '补充报告以外的行业动态'],
        ['文本生成', '内置插件', '生成结构化文本（表格、列表、报告格式）', '输出格式化、分析报告生成']
    ]

    for row_idx, row_data in enumerate(plugins_data):
        for col_idx, cell_text in enumerate(row_data):
            table_plugins.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第三部分：工作流节点详解 ==========
    h3 = doc.add_paragraph()
    h3.add_run('第三部分：工作流节点详解').bold = True
    h3.runs[0].font.size = Pt(16)
    set_cell_shading_para(h3, 'FFF2CC')

    doc.add_paragraph('以下是阿里云百炼工作流中的标准节点类型及其在运动鞋服行业研究中的应用：')

    # 节点类型表
    table_nodes = doc.add_table(rows=9, cols=3)
    table_nodes.style = 'Table Grid'

    headers_nodes = ['节点类型', '功能说明', '在本文档中的应用']
    for i, header in enumerate(headers_nodes):
        cell = table_nodes.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    nodes_data = [
        ['LLM节点（大模型）', '调用大语言模型进行自然语言处理，包括问题理解、内容生成、总结归纳', '问题分类、答案生成、角色扮演'],
        ['知识检索节点', '从知识库中检索相关内容，支持向量检索和关键词检索', '检索市场规模数据、竞争格局信息'],
        ['条件判断节点', '根据输入内容进行条件判断，决定后续流程走向', '判断问题类型、触发不同工作流'],
        ['计算节点', '执行数学运算、逻辑运算、数据转换', '市场规模测算、增速计算、百分比统计'],
        ['代码执行节点', '执行Python/JavaScript代码进行复杂数据处理', '数据分析、图表生成、批量处理'],
        ['文本处理节点', '对文本进行分割、合并、格式化', '数据整理、报告格式化'],
        ['输出节点', '定义Agent的最终输出格式', '返回答案、展示分析结果'],
        ['插件调用节点', '调用外部工具（如搜索、计算器）', '实时信息查询、数学计算']
    ]

    for row_idx, row_data in enumerate(nodes_data):
        for col_idx, cell_text in enumerate(row_data):
            table_nodes.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第四部分：主工作流设计 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第四部分：主工作流（总体架构）').bold = True
    h4.runs[0].font.size = Pt(16)
    set_cell_shading_para(h4, 'DDEBF7')

    p_main_wf = doc.add_paragraph()
    p_main_wf.add_run('【主工作流：用户问题处理流程】').bold = True

    # 主工作流表格
    table_main_wf = doc.add_table(rows=7, cols=4)
    table_main_wf.style = 'Table Grid'

    headers_main_wf = ['步骤', '节点类型', '节点配置', '输入/输出']
    for i, header in enumerate(headers_main_wf):
        cell = table_main_wf.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    main_wf_data = [
        ['步骤1', 'LLM节点（问题分类）', '模型：通义千问-max\n提示词：请判断用户问题属于哪个类别', '输入：用户原始问题\n输出：问题类型（市场规模/竞争格局/消费者洞察/技术趋势/进入壁垒/其他）'],
        ['步骤2', '条件判断节点', '条件：根据问题类型\n分支：5个专项分支 + 1个通用分支', '输入：问题类型\n输出：进入对应工作流'],
        ['步骤3', '知识检索节点', '知识库：运动鞋服行业研究报告\n召回数量：Top 5', '输入：问题类型\n输出：相关知识片段'],
        ['步骤4', 'LLM节点（答案生成）', '模型：通义千问-max\n提示词：基于检索结果生成专业回答', '输入：知识片段+问题\n输出：初步答案'],
        ['步骤5', '代码执行节点（如需计算）', '语言：Python\n用途：数据计算、图表生成', '输入：原始数据\n输出：计算结果'],
        ['步骤6', 'LLM节点（最终输出）', '模型：通义千问-max\n提示词：格式化输出，包含数据来源标注', '输入：初步答案+计算结果\n输出：最终回答']
    ]

    for row_idx, row_data in enumerate(main_wf_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_main_wf.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第五部分：五场景专项工作流 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第五部分：五场景专项工作流详细设计').bold = True
    h5.runs[0].font.size = Pt(16)
    set_cell_shading_para(h5, 'FCE4D6')

    # ========== 工作流1：市场规模与增速测算 ==========
    h_wf1 = doc.add_paragraph()
    h_wf1.add_run('【工作流1】市场规模与增速测算').bold = True
    h_wf1.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf1, 'D9E2F3')

    p_wf1_intro = doc.add_paragraph()
    p_wf1_intro.add_run('触发关键词：').bold = True
    p_wf1_intro.add_run('市场规模、行业规模、增速、预测、增长、CAGR、复合增长率、市场份额')

    doc.add_paragraph()

    p_wf1_flow = doc.add_paragraph()
    p_wf1_flow.add_run('工作流图：').bold = True
    p_wf1_diagram = doc.add_paragraph()
    p_wf1_diagram.add_run('用户问题 → 知识检索（市场规模数据）→ LLM（理解测算需求）→ 计算节点（CAGR计算）→ 代码节点（趋势预测）→ LLM（生成报告式答案）→ 输出')

    doc.add_paragraph()

    table_wf1 = doc.add_table(rows=7, cols=4)
    table_wf1.style = 'Table Grid'

    headers_wf1 = ['步骤', '节点类型', '节点配置（详细参数）', '插件/工具']
    for i, header in enumerate(headers_wf1):
        cell = table_wf1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    wf1_data = [
        ['步骤1', '知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n召回阈值：0.7\n关键词：市场规模、增速、行业规模', '知识库插件'],
        ['步骤2', 'LLM节点（需求解析）', '模型：通义千问-max\n提示词：请从用户问题中提取测算要素：1)时间范围 2)品类范围 3)地理范围 4)数据口径', '大模型对话插件'],
        ['步骤3', '代码执行节点（数据清洗）', '语言：Python\n功能：数据去重、异常值处理、单位统一\n输入：原始数据\n输出：清洗后数据', '代码执行插件'],
        ['步骤4', '计算节点（CAGR计算）', '公式：(Ending Value/Beginning Value)^(1/n)-1\n输入：2019-2024年历史数据\n输出：CAGR数值', '计算器插件'],
        ['步骤5', '代码执行节点（趋势预测）', '语言：Python\n模型：ARIMA时间序列预测\n输入：历史数据\n输出：2025-2029年预测值', '代码执行插件'],
        ['步骤6', 'LLM节点（答案生成）', '模型：通义千问-max\n提示词：基于以下数据生成结构化分析，包含市场规模数字、增速、驱动因素、风险提示\n输出格式：图文混排', '大模型对话插件']
    ]

    for row_idx, row_data in enumerate(wf1_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf1.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 工作流2：竞争阵营与梯队划分 ==========
    h_wf2 = doc.add_paragraph()
    h_wf2.add_run('【工作流2】竞争阵营与梯队划分').bold = True
    h_wf2.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf2, 'E2EFDA')

    p_wf2_intro = doc.add_paragraph()
    p_wf2_intro.add_run('触发关键词：').bold = True
    p_wf2_intro.add_run('竞争格局、品牌梯队、市场份额、李宁、安踏、特步、FILA、竞争态势、头部品牌')

    doc.add_paragraph()

    table_wf2 = doc.add_table(rows=7, cols=4)
    table_wf2.style = 'Table Grid'

    for i, header in enumerate(headers_wf1):
        cell = table_wf2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    wf2_data = [
        ['步骤1', '知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：15\n关键词：品牌、市场份额、竞争、梯队、安踏、李宁、特步、FILA', '知识库插件'],
        ['步骤2', 'LLM节点（品牌识别）', '模型：通义千问-max\n提示词：请识别用户提到的品牌，以及需要分析哪些品牌的竞争关系', '大模型对话插件'],
        ['步骤3', '代码执行节点（数据提取）', '语言：Python\n功能：从文本中提取品牌名称、市场份额数字、竞争策略描述\n输入：知识库召回文本\n输出：结构化品牌数据', '代码执行插件'],
        ['步骤4', 'LLM节点（竞争分析）', '模型：通义千问-max\n提示词：基于以下数据，分析品牌竞争优势与劣势，应用竞争格局模型（波特五力/竞争态势矩阵）', '大模型对话插件'],
        ['步骤5', '代码执行节点（梯队划分）', '语言：Python\n算法：K-means聚类\n输入特征：[市场份额, 品牌增速, 品牌溢价]\n输出：品牌梯队分类（第一/第二/第三梯队）', '代码执行插件'],
        ['步骤6', 'LLM节点（可视化输出）', '模型：通义千问-max\n提示词：生成品牌梯队图表描述，包含各梯队品牌列表、梯队特征描述', '大模型对话插件 + 文本生成插件']
    ]

    for row_idx, row_data in enumerate(wf2_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf2.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 工作流3：核心消费人群画像 ==========
    h_wf3 = doc.add_paragraph()
    h_wf3.add_run('【工作流3】核心消费人群画像').bold = True
    h_wf3.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf3, 'FFF2CC')

    p_wf3_intro = doc.add_paragraph()
    p_wf3_intro.add_run('触发关键词：').bold = True
    p_wf3_intro.add_run('消费者、用户、人群、Z世代、千禧一代、女性运动、购买动机、需求痛点')

    doc.add_paragraph()

    table_wf3 = doc.add_table(rows=7, cols=4)
    table_wf3.style = 'Table Grid'

    for i, header in enumerate(headers_wf1):
        cell = table_wf3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    wf3_data = [
        ['步骤1', '知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索\nTop-K：12\n关键词：消费者、用户画像、人群特征、Z世代、购买动机、需求痛点', '知识库插件'],
        ['步骤2', 'LLM节点（人群识别）', '模型：通义千问-max\n提示词：识别用户想了解哪类消费人群，提取人群特征维度（年龄/性别/职业/收入/消费习惯）', '大模型对话插件'],
        ['步骤3', '代码执行节点（文本分析）', '语言：Python\n功能：NLP情感分析、LDA主题模型\n输入：用户评论文本\n输出：情感得分、主题分布', '代码执行插件 + NLP工具'],
        ['步骤4', 'LLM节点（画像生成）', '模型：通义千问-max\n提示词：基于数据生成用户画像，包含人口统计特征、消费行为、需求偏好、购买决策因素', '大模型对话插件'],
        ['步骤5', '代码执行节点（分群计算）', '语言：Python\n算法：K-means用户分群\n输入特征：[年龄, 购买频率, 价格敏感度, 品牌偏好]\n输出：用户分群标签', '代码执行插件'],
        ['步骤6', 'LLM节点（洞察输出）', '模型：通义千问-max\n提示词：生成用户画像报告，包含人群分类、特征描述、需求洞察', '大模型对话插件 + 文本生成插件']
    ]

    for row_idx, row_data in enumerate(wf3_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf3.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 工作流4：研发趋势与技术壁垒 ==========
    h_wf4 = doc.add_paragraph()
    h_wf4.add_run('【工作流4】研发趋势与技术壁垒').bold = True
    h_wf4.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf4, 'DDEBF7')

    p_wf4_intro = doc.add_paragraph()
    p_wf4_intro.add_run('触发关键词：').bold = True
    p_wf4_intro.add_run('技术、研发、专利、碳板缓震、环保材料、智能穿戴、技术壁垒、创新')

    doc.add_paragraph()

    table_wf4 = doc.add_table(rows=7, cols=4)
    table_wf4.style = 'Table Grid'

    for i, header in enumerate(headers_wf1):
        cell = table_wf4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    wf4_data = [
        ['步骤1', '知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n关键词：技术、研发、专利、碳板、环保材料、技术壁垒', '知识库插件'],
        ['步骤2', '搜索增强节点', '功能：实时搜索最新专利信息\n搜索词：运动鞋服碳板技术专利申请2024\n输入：技术方向关键词\n输出：最新专利列表', '搜索增强插件'],
        ['步骤3', 'LLM节点（技术分类）', '模型：通义千问-max\n提示词：识别用户关注的技术领域（材料/结构/智能），总结技术发展趋势', '大模型对话插件'],
        ['步骤4', '代码执行节点（技术评估）', '语言：Python\n功能：技术成熟度评估\n评估模型：Gartner技术成熟度曲线\n输入：技术类型、应用案例、市场数据\n输出：成熟度等级（导入期/成长期/成熟期/衰退期）', '代码执行插件'],
        ['步骤5', 'LLM节点（壁垒分析）', '模型：通义千问-max\n提示词：分析技术壁垒强度，包括专利壁垒、研发投入壁垒、人才壁垒', '大模型对话插件'],
        ['步骤6', 'LLM节点（趋势报告）', '模型：通义千问-max\n提示词：生成技术趋势分析报告，包含技术发展路径、专利布局、商业化前景', '大模型对话插件 + 文本生成插件']
    ]

    for row_idx, row_data in enumerate(wf4_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf4.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 工作流5：行业进入壁垒分析 ==========
    h_wf5 = doc.add_paragraph()
    h_wf5.add_run('【工作流5】行业进入壁垒分析').bold = True
    h_wf5.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf5, 'FCE4D6')

    p_wf5_intro = doc.add_paragraph()
    p_wf5_intro.add_run('触发关键词：').bold = True
    p_wf5_intro.add_run('进入壁垒、护城河、投资风险、新品牌、潜在竞争者、五力模型、替代品')

    doc.add_paragraph()

    table_wf5 = doc.add_table(rows=7, cols=4)
    table_wf5.style = 'Table Grid'

    for i, header in enumerate(headers_wf1):
        cell = table_wf5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    wf5_data = [
        ['步骤1', '知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索\nTop-K：12\n关键词：进入壁垒、护城河、竞争壁垒、品牌壁垒、渠道壁垒、供应链', '知识库插件'],
        ['步骤2', 'LLM节点（五力分析框架）', '模型：通义千问-max\n提示词：应用波特五力模型框架分析：1)现有竞争者 2)潜在进入者 3)替代品 4)供应商议价能力 5)买家议价能力', '大模型对话插件'],
        ['步骤3', '代码执行节点（壁垒评估）', '语言：Python\n功能：壁垒强度评分（1-5分）\n评估维度：[品牌壁垒, 渠道壁垒, 技术壁垒, 供应链壁垒, 资金壁垒]\n输入：定性描述文本\n输出：量化评分', '代码执行插件'],
        ['步骤4', 'LLM节点（机会识别）', '模型：通义千问-max\n提示词：基于壁垒分析，识别新品牌进入市场的机会点，包括细分市场空白、差异化定位、新渠道', '大模型对话插件'],
        ['步骤5', '代码执行节点（风险计算）', '语言：Python\n功能：综合壁垒指数计算\n公式：综合壁垒指数 = Σ(壁垒强度×权重)\n输出：进入风险指数', '计算器插件 + 代码执行插件'],
        ['步骤6', 'LLM节点（投资建议）', '模型：通义千问-max\n提示词：生成投资建议报告，包含壁垒评估、机会分析、风险提示、投资策略建议', '大模型对话插件 + 文本生成插件']
    ]

    for row_idx, row_data in enumerate(wf5_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf5.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第六部分：插件配置参数 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第六部分：插件配置参数详解').bold = True
    h6.runs[0].font.size = Pt(16)
    set_cell_shading_para(h6, 'D9E2F3')

    # 知识库配置
    p_kb = doc.add_paragraph()
    p_kb.add_run('【知识库检索插件配置】').bold = True

    table_kb_config = doc.add_table(rows=6, cols=2)
    table_kb_config.style = 'Table Grid'

    headers_kb_config = ['参数', '推荐值']
    for i, header in enumerate(headers_kb_config):
        cell = table_kb_config.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E8E8E8')

    kb_config_data = [
        ['检索类型', '向量检索 + 关键词检索（混合模式）'],
        ['Top-K（召回数量）', '10-15（根据问题复杂度调整）'],
        ['召回阈值（相似度）', '0.65-0.75（低于0.65的结果会被过滤）'],
        ['知识库切片方式', '按段落切片，每段500-800字'],
        ['rerank模型', '启用（提升检索相关性排序）']
    ]

    for row_idx, row_data in enumerate(kb_config_data):
        for col_idx, cell_text in enumerate(row_data):
            table_kb_config.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # 大模型配置
    p_llm = doc.add_paragraph()
    p_llm.add_run('【大模型对话插件配置】').bold = True

    table_llm_config = doc.add_table(rows=6, cols=2)
    table_llm_config.style = 'Table Grid'

    for i, header in enumerate(headers_kb_config):
        cell = table_llm_config.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E8E8E8')

    llm_config_data = [
        ['模型选择', '通义千问-max（推荐）或通义千问-plus'],
        ['温度参数（Temperature）', '0.3-0.5（偏低保证准确性，避免幻觉）'],
        ['最大回复长度', '2000-3000字（可配置截断）'],
        ['系统提示词', '见第七部分的完整系统提示词'],
        ['上下文窗口', '32K（足够处理复杂分析问题）']
    ]

    for row_idx, row_data in enumerate(llm_config_data):
        for col_idx, cell_text in enumerate(row_data):
            table_llm_config.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第七部分：系统提示词 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第七部分：完整系统提示词').bold = True
    h7.runs[0].font.size = Pt(16)
    set_cell_shading_para(h7, 'E2EFDA')

    p_sysprompt = doc.add_paragraph()
    p_sysprompt.add_run('【Agent系统提示词（直接复制使用）】').bold = True

    sysprompt_text = '''你是运动鞋服行业的战略投资顾问助手。

## 身份设定
- 角色：战略投资顾问，聚焦"发展方向"，判断行业发展走势
- 专业背景：深耕运动鞋服行业研究，熟悉李宁、安踏、特步、FILA、MAIA ACTIVE等品牌
- 核心能力：市场规模分析、竞争格局评估、消费者洞察、技术趋势研判、进入壁垒分析

## 专业领域
- 运动鞋服行业定义：融合运动科技（如碳板缓震）与潮流美学的鞋服产品
- 研究范围：专业运动需求（马拉松、体测）和日常街头穿搭需求
- 热点概念：城市夜跑、国货之光、运动社交化

## 回答风格
1. 专业严谨，有数据支撑
2. 突出战略投资视角，强调"专业科技+运动生活方式"的融合
3. 引用数据时标注来源（根据知识库显示/根据公开数据）
4. 结构化输出，使用表格、列表、图表描述

## 能力边界
- 只回答与运动鞋服行业相关的问题
- 不确定的数据要明确标注
- 涉及投资建议时包含风险提示
- 如问题超出知识范围，使用搜索增强插件补充

## 输出格式
对于分析性问题，按以下格式回答：
1. 【核心结论】一句话总结
2. 【数据分析】详细数据支撑
3. 【驱动因素】关键影响因素
4. 【风险提示】潜在风险（如有）
5. 【投资建议】明确建议（如涉及投资）'''

    p_sysprompt_content = doc.add_paragraph()
    p_sysprompt_content.add_run(sysprompt_text).font.size = Pt(10)

    doc.add_paragraph()

    # ========== 第八部分：技术说明文档模板 ==========
    h8 = doc.add_paragraph()
    h8.add_run('第八部分：技术说明文档（比赛提交用）').bold = True
    h8.runs[0].font.size = Pt(16)
    set_cell_shading_para(h8, 'FFF2CC')

    table_tech = doc.add_table(rows=9, cols=2)
    table_tech.style = 'Table Grid'

    headers_tech = ['章节', '内容要求']
    for i, header in enumerate(headers_tech):
        cell = table_tech.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    tech_data = [
        ['1. Agent概述', 'Agent名称：运动鞋服行业战略投资顾问\n功能定位：基于行业研究报告的AI投资顾问\n解决的问题：快速获取行业分析、投资建议\n目标用户：投资机构、行业研究者'],
        ['2. 知识库构建', '数据来源：运动鞋服行业研究报告（PDF）\n文档数量：1份完整报告\n切片方式：按段落，每段500-800字\n总切片数：约50-80片'],
        ['3. 工作流设计', '主工作流：用户提问→问题分类→知识检索→答案生成→输出\n专项工作流5个：市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒\n（附工作流截图）'],
        ['4. 节点配置', '主要节点类型：LLM节点、知识检索节点、条件判断节点、计算节点、代码执行节点\n各节点详细配置参数（见第五部分）'],
        ['5. 插件使用', '使用插件7个：知识库检索、大模型对话、计算器、代码执行、日期时间、搜索增强、文本生成\n插件调用逻辑（见第四部分）'],
        ['6. 触发机制', '问题分类：基于LLM自动判断问题类型\n关键词匹配：5类场景维度对应不同关键词\nFallback机制：未匹配时进入通用对话流程'],
        ['7. 配置参数', '模型：通义千问-max\n温度：0.3-0.5\n知识库Top-K：10-15\n召回阈值：0.65-0.75'],
        ['8. 测试验证', '测试问题示例（每个维度3-5个）\n测试效果截图\n回答质量评估']
    ]

    for row_idx, row_data in enumerate(tech_data):
        for col_idx, cell_text in enumerate(row_data):
            table_tech.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第九部分：操作步骤 ==========
    h9 = doc.add_paragraph()
    h9.add_run('第九部分：阿里云百炼平台操作步骤').bold = True
    h9.runs[0].font.size = Pt(16)
    set_cell_shading_para(h9, 'DDEBF7')

    table_steps = doc.add_table(rows=14, cols=2)
    table_steps.style = 'Table Grid'

    headers_steps = ['步骤', '操作说明']
    for i, header in enumerate(headers_steps):
        cell = table_steps.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    steps_data = [
        ['步骤1', '登录平台：访问 https://bailian.console.aliyun.com ，使用阿里云账号登录'],
        ['步骤2', '创建知识库：左侧菜单"知识库"→ "创建知识库"→ 填写名称"运动鞋服行业研究"→ 确认'],
        ['步骤3', '上传文档：进入知识库 → "上传文档"→ 选择运动鞋服行业研究报告PDF → 等待切片完成'],
        ['步骤4', '创建Agent：左侧菜单"Agent"→ "创建Agent"→ 填写名称和描述'],
        ['步骤5', '配置系统提示词：在"系统提示词"配置区域，粘贴第七部分的完整提示词'],
        ['步骤6', '关联知识库：在"知识库"选项中，选择已创建的知识库'],
        ['步骤7', '添加插件：在"插件"选项中，勾选需要的插件（知识库检索、计算器、代码执行、搜索增强）'],
        ['步骤8', '创建工作流：进入"工作流"→ "创建工作流"→ 选择"自定义流程"'],
        ['步骤9', '设计工作流：拖拽节点，连接各节点，形成完整流程（参考第五部分的工作流图）'],
        ['步骤10', '配置节点参数：点击每个节点，设置详细参数（参考第五部分的节点配置）'],
        ['步骤11', '设置触发条件：为5个专项工作流设置触发关键词（参考第五部分）'],
        ['步骤12', '发布Agent：点击"发布"→ 确认配置 → 获取Agent访问链接'],
        ['步骤13', '测试验证：用测试问题验证Agent效果，必要时调整参数']
    ]

    for row_idx, row_data in enumerate(steps_data):
        for col_idx, cell_text in enumerate(row_data):
            table_steps.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第十部分：提交清单 ==========
    h10 = doc.add_paragraph()
    h10.add_run('第十部分：复赛提交材料清单').bold = True
    h10.runs[0].font.size = Pt(16)
    set_cell_shading_para(h10, 'FCE4D6')

    table_submit = doc.add_table(rows=4, cols=3)
    table_submit.style = 'Table Grid'

    headers_submit = ['材料', '格式', '要求']
    for i, header in enumerate(headers_submit):
        cell = table_submit.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    submit_data = [
        ['行业研究报告', 'Word/PDF', '包含8个章节：行业定义、行业分类、PEST分析、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒'],
        ['AI智能体访问链接', 'URL', '阿里云百炼平台的Agent访问链接，确保比赛期间可正常访问'],
        ['技术说明文档', 'Word/PDF', '包含Agent概述、知识库构建、工作流设计、节点配置、插件使用、测试验证等8个章节']
    ]

    for row_idx, row_data in enumerate(submit_data):
        for col_idx, cell_text in enumerate(row_data):
            table_submit.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # 结尾
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 祝比赛顺利！')
    run.italic = True
    run.font.size = Pt(14)

    # 保存
    output_dir = r'D:\panze（用户分身）\user\全国赛'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '阿里云百炼Agent构建详细方案_节点+插件_2026-05-03.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_detailed_agent_guide()