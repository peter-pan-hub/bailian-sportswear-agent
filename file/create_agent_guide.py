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

def create_agent_guide():
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # ========== 标题 ==========
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('阿里云百炼Agent构建指导方案')
    run.bold = True
    run.font.size = Pt(24)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('运动鞋服行业研究报告 | 战略投资顾问视角 | 复赛阶段')
    run.font.size = Pt(14)
    doc.add_paragraph()

    # ========== 第一部分：Agent概述 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：Agent概述').bold = True
    h1.runs[0].font.size = Pt(16)
    set_cell_shading_para(h1, 'D9E2F3')

    p1 = doc.add_paragraph()
    p1.add_run('Agent名称：').bold = True
    p1.add_run('运动鞋服行业战略投资顾问')

    p2 = doc.add_paragraph()
    p2.add_run('Agent定位：').bold = True
    p2.add_run('基于运动鞋服行业研究报告的AI投资顾问助手')

    p3 = doc.add_paragraph()
    p3.add_run('Agent角色：').bold = True
    p3.add_run('战略投资顾问，聚焦"发展方向"，判断行业发展走势')

    p4 = doc.add_paragraph()
    p4.add_run('核心能力：').bold = True
    doc.add_paragraph('• 分析运动鞋服行业市场规模与增长潜力')
    doc.add_paragraph('• 评估竞争格局与品牌梯队')
    doc.add_paragraph('• 洞察核心消费人群需求')
    doc.add_paragraph('• 研判技术趋势与进入壁垒')
    doc.add_paragraph('• 提供投资战略建议')

    doc.add_paragraph()

    # ========== 第二部分：知识库构建 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：知识库构建').bold = True
    h2.runs[0].font.size = Pt(16)
    set_cell_shading_para(h2, 'E2EFDA')

    doc.add_paragraph('知识库是Agent的"大脑"，需要上传完整的行业研究报告内容。')

    # 知识库构建步骤
    table_kb = doc.add_table(rows=6, cols=3)
    table_kb.style = 'Table Grid'

    headers_kb = ['步骤', '操作内容', '注意事项']
    for i, header in enumerate(headers_kb):
        cell = table_kb.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    kb_data = [
        ['步骤1', '注册阿里云百炼账号', '使用阿里云账号登录，完成实名认证'],
        ['步骤2', '创建知识库', '进入"知识库"模块，点击"创建知识库"'],
        ['步骤3', '上传文档', '上传运动鞋服行业研究报告PDF（至少包含：行业概述、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒六大章节）'],
        ['步骤4', '文档切片', '系统会自动切片，建议人工调整切片大小（每段500-800字）'],
        ['步骤5', '关联知识库到Agent', '创建Agent时，在"知识库"选项中选择已创建的知识库']
    ]

    for row_idx, row_data in enumerate(kb_data):
        for col_idx, cell_text in enumerate(row_data):
            table_kb.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第三部分：工作流设计 ==========
    h3 = doc.add_paragraph()
    h3.add_run('第三部分：工作流（Workflow）设计').bold = True
    h3.runs[0].font.size = Pt(16)
    set_cell_shading_para(h3, 'FFF2CC')

    doc.add_paragraph('工作流是Agent处理用户问题的逻辑流程。以下是推荐的工作流设计：')

    # 工作流图（文字版）
    p_wf = doc.add_paragraph()
    p_wf.add_run('【工作流总体架构】').bold = True
    doc.add_paragraph()
    p_wf_diagram = doc.add_paragraph()
    p_wf_diagram.add_run('用户提问 → 问题分类 → 判断是否涉及专业知识 →').font.size = Pt(12)
    p_wf_diagram.add_run('\n     ↓').font.size = Pt(12)
    p_wf_diagram.add_run('\n┌─────────────────────────────────────┐').font.size = Pt(12)
    p_wf_diagram.add_run('\n│ 是 → 检索知识库 → 生成答案 → 输出回复 │').font.size = Pt(12)
    p_wf_diagram.add_run('\n└─────────────────────────────────────┘').font.size = Pt(12)
    p_wf_diagram.add_run('\n     ↓').font.size = Pt(12)
    p_wf_diagram.add_run('\n┌─────────────────────────────────────┐').font.size = Pt(12)
    p_wf_diagram.add_run('\n│ 否 → 通用对话 → 保持角色一致 → 输出回复│').font.size = Pt(12)
    p_wf_diagram.add_run('\n└─────────────────────────────────────┘').font.size = Pt(12)

    doc.add_paragraph()

    # 五个专项工作流
    p_wf2 = doc.add_paragraph()
    p_wf2.add_run('【五场景维度专项工作流】').bold = True

    doc.add_paragraph()

    # ========== 工作流1：市场规模 ==========
    h_wf1 = doc.add_paragraph()
    h_wf1.add_run('工作流1：市场规模与增速测算').bold = True
    h_wf1.runs[0].font.size = Pt(13)

    p_wf1_detail = doc.add_paragraph()
    p_wf1_detail.add_run('触发条件：').bold = True
    p_wf1_detail.add_run('用户问题包含"市场规模"、"增速"、"预测"、"行业规模"等关键词')

    doc.add_paragraph()

    table_wf1 = doc.add_table(rows=5, cols=3)
    table_wf1.style = 'Table Grid'

    headers_wf = ['节点', '执行动作', '输出内容']
    for i, header in enumerate(headers_wf):
        cell = table_wf1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    wf1_data = [
        ['节点1：问题理解', '解析用户问题，确定测算口径（整体/细分品类）、时间范围', '明确问题边界'],
        ['节点2：知识检索', '从知识库检索市场规模相关数据（2019-2024年历史数据、2025-2029年预测）', '获取数据支撑'],
        ['节点3：数据分析', '计算复合增长率（CAGR）、分析驱动因素、给出情景预测', '形成分析结论'],
        ['节点4：答案生成', '结合数据生成结构化回答，包含市场规模数字、增速、驱动因素', '输出完整答复']
    ]

    for row_idx, row_data in enumerate(wf1_data):
        for col_idx, cell_text in enumerate(row_data):
            table_wf1.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 工作流2：竞争格局 ==========
    h_wf2 = doc.add_paragraph()
    h_wf2.add_run('工作流2：竞争阵营与梯队划分').bold = True
    h_wf2.runs[0].font.size = Pt(13)

    p_wf2_detail = doc.add_paragraph()
    p_wf2_detail.add_run('触发条件：').bold = True
    p_wf2_detail.add_run('用户问题包含"竞争格局"、"品牌梯队"、"市场份额"、"李宁"、"安踏"等关键词')

    doc.add_paragraph()

    table_wf2 = doc.add_table(rows=5, cols=3)
    table_wf2.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    wf2_data = [
        ['节点1：品牌识别', '识别用户提到的具体品牌，或默认分析全行业竞争格局', '确定分析范围'],
        ['节点2：知识检索', '检索知识库中品牌市场份额、竞争策略、用户评价等数据', '获取品牌数据'],
        ['节点3：竞争分析', '应用品牌梯队模型，分析竞争优势与劣势', '形成竞争洞察'],
        ['节点4：答案生成', '输出品牌梯队划分、竞争策略对比、投资建议', '输出完整答复']
    ]

    for row_idx, row_data in enumerate(wf2_data):
        for col_idx, cell_text in enumerate(row_data):
            table_wf2.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 工作流3：消费者洞察 ==========
    h_wf3 = doc.add_paragraph()
    h_wf3.add_run('工作流3：核心消费人群画像').bold = True
    h_wf3.runs[0].font.size = Pt(13)

    p_wf3_detail = doc.add_paragraph()
    p_wf3_detail.add_run('触发条件：').bold = True
    p_wf3_detail.add_run('用户问题包含"消费者"、"用户"、"人群"、"Z世代"、"女性运动"等关键词')

    doc.add_paragraph()

    table_wf3 = doc.add_table(rows=5, cols=3)
    table_wf3.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    wf3_data = [
        ['节点1：人群识别', '识别用户想了解哪类消费人群（年龄/性别/消费习惯）', '确定画像维度'],
        ['节点2：知识检索', '检索知识库中用户画像、消费行为、需求痛点数据', '获取用户数据'],
        ['节点3：画像分析', '分析人群特征、购买动机、需求偏好、痛点', '形成用户洞察'],
        ['节点4：答案生成', '输出用户画像标签、消费特征、需求分析', '输出完整答复']
    ]

    for row_idx, row_data in enumerate(wf3_data):
        for col_idx, cell_text in enumerate(row_data):
            table_wf3.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 工作流4：技术趋势 ==========
    h_wf4 = doc.add_paragraph()
    h_wf4.add_run('工作流4：研发趋势与技术壁垒').bold = True
    h_wf4.runs[0].font.size = Pt(13)

    p_wf4_detail = doc.add_paragraph()
    p_wf4_detail.add_run('触发条件：').bold = True
    p_wf4_detail.add_run('用户问题包含"技术"、"研发"、"专利"、"碳板"、"环保材料"等关键词')

    doc.add_paragraph()

    table_wf4 = doc.add_table(rows=5, cols=3)
    table_wf4.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    wf4_data = [
        ['节点1：技术识别', '识别用户关注的具体技术方向（材料/结构/智能）', '确定技术领域'],
        ['节点2：知识检索', '检索知识库中专利数据、技术趋势、技术壁垒数据', '获取技术数据'],
        ['节点3：技术分析', '评估技术成熟度、商业化前景、壁垒强度', '形成技术洞察'],
        ['节点4：答案生成', '输出技术发展趋势、专利布局、技术壁垒评估', '输出完整答复']
    ]

    for row_idx, row_data in enumerate(wf4_data):
        for col_idx, cell_text in enumerate(row_data):
            table_wf4.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 工作流5：进入壁垒 ==========
    h_wf5 = doc.add_paragraph()
    h_wf5.add_run('工作流5：行业进入壁垒分析').bold = True
    h_wf5.runs[0].font.size = Pt(13)

    p_wf5_detail = doc.add_paragraph()
    p_wf5_detail.add_run('触发条件：').bold = True
    p_wf5_detail.add_run('用户问题包含"进入壁垒"、"护城河"、"投资风险"、"新品牌"等关键词')

    doc.add_paragraph()

    table_wf5 = doc.add_table(rows=5, cols=3)
    table_wf5.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    wf5_data = [
        ['节点1：壁垒识别', '识别用户关注哪类壁垒（品牌/渠道/技术/供应链）', '确定分析重点'],
        ['节点2：知识检索', '检索知识库中壁垒要素、强度评估、机会分析数据', '获取壁垒数据'],
        ['节点3：壁垒评估', '应用五力模型，评估各壁垒强度、识别机会', '形成投资洞察'],
        ['节点4：答案生成', '输出壁垒评估、机会分析、投资建议', '输出完整答复']
    ]

    for row_idx, row_data in enumerate(wf5_data):
        for col_idx, cell_text in enumerate(row_data):
            table_wf5.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第四部分：Agent配置 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第四部分：Agent核心配置').bold = True
    h4.runs[0].font.size = Pt(16)
    set_cell_shading_para(h4, 'D9E2F3')

    # 系统提示词
    p_sys = doc.add_paragraph()
    p_sys.add_run('【系统提示词配置】').bold = True

    sys_prompt = doc.add_paragraph()
    sys_prompt.add_run('''你是运动鞋服行业的战略投资顾问助手。你的角色定位是"发展方向判断者"，核心任务是判断行业发展走势并提供投资建议。

【专业背景】
- 深耕运动鞋服行业研究，对李宁、安踏、特步、FILA、MAIA ACTIVE等品牌有深入了解
- 熟悉运动科技（如碳板缓震）与潮流美学的融合趋势
- 了解"城市夜跑"、"国货之光"、"运动社交化"等热点概念

【回答风格】
- 专业、严谨、有数据支撑
- 突出战略投资视角，强调"专业科技+运动生活方式"的融合
- 引用具体数据时注明来源

【能力范围】
- 市场规模与增速分析
- 竞争格局与品牌梯队评估
- 消费者需求与画像分析
- 技术趋势与研发壁垒研判
- 行业进入壁垒与投资机会分析

【限制】
- 只回答与运动鞋服行业相关的问题
- 不确定的数据要标注"根据知识库显示"
- 涉及投资建议时要有风险提示''')

    doc.add_paragraph()

    # ========== 第五部分：技术说明文档 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第五部分：技术说明文档模板').bold = True
    h5.runs[0].font.size = Pt(16)
    set_cell_shading_para(h5, 'E2EFDA')

    doc.add_paragraph('提交比赛时需要提交技术说明文档，以下是建议的文档结构：')

    table_tech = doc.add_table(rows=9, cols=2)
    table_tech.style = 'Table Grid'

    headers_tech = ['文档章节', '内容说明']
    for i, header in enumerate(headers_tech):
        cell = table_tech.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    tech_data = [
        ['1. Agent概述', 'Agent名称、功能定位、解决的问题、目标用户'],
        ['2. 知识库构建', '数据来源（行业研究报告PDF）、文档数量、切片方式'],
        ['3. 工作流设计', '总体工作流图、各场景维度工作流详细说明'],
        ['4. 触发机制', '如何判断用户问题类型、关键词匹配规则'],
        ['5. 回答生成逻辑', '知识检索→数据分析→答案组装的完整流程'],
        ['6. 配置参数', '模型选择、温度参数、知识库召回参数等'],
        ['7. 测试验证', '测试问题示例、回答效果截图'],
        ['8. 提交信息', 'Agent访问链接、截图证明']
    ]

    for row_idx, row_data in enumerate(tech_data):
        for col_idx, cell_text in enumerate(row_data):
            table_tech.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第六部分：提交清单 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第六部分：复赛提交材料清单').bold = True
    h6.runs[0].font.size = Pt(16)
    set_cell_shading_para(h6, 'FFF2CC')

    table_submit = doc.add_table(rows=4, cols=3)
    table_submit.style = 'Table Grid'

    headers_submit = ['材料', '格式要求', '说明']
    for i, header in enumerate(headers_submit):
        cell = table_submit.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    submit_data = [
        ['行业研究报告', 'Word/PDF', '完整行业分析报告，包含8个章节（3个共性维度+5个场景维度）'],
        ['AI智能体访问链接', 'URL链接', '阿里云百炼平台的Agent访问链接，需确保可正常访问'],
        ['技术说明文档', 'Word/PDF', '包含Agent概述、知识库构建、工作流设计、测试验证等内容']
    ]

    for row_idx, row_data in enumerate(submit_data):
        for col_idx, cell_text in enumerate(row_data):
            table_submit.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第七部分：操作步骤 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第七部分：阿里云百炼平台操作步骤').bold = True
    h7.runs[0].font.size = Pt(16)
    set_cell_shading_para(h7, 'DDEBF7')

    table_steps = doc.add_table(rows=12, cols=2)
    table_steps.style = 'Table Grid'

    headers_steps = ['步骤', '操作说明']
    for i, header in enumerate(headers_steps):
        cell = table_steps.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    steps_data = [
        ['步骤1', '登录阿里云百炼平台（https://bailian.console.aliyun.com）'],
        ['步骤2', '进入"知识库"模块，点击"创建知识库"，填写名称（如"运动鞋服行业研究"）'],
        ['步骤3', '上传行业研究报告PDF文档，等待系统切片处理'],
        ['步骤4', '进入"Agent"模块，点击"创建Agent"'],
        ['步骤5', '填写Agent基本信息：名称、描述、头像（可选）'],
        ['步骤6', '在"系统提示词"配置区域，粘贴上述【系统提示词】内容'],
        ['步骤7', '在"知识库"选项中，关联已创建的知识库'],
        ['步骤8', '在"工作流"选项中，创建5个工作流（对应5个场景维度）'],
        ['步骤9', '配置工作流触发条件（关键词匹配规则）'],
        ['步骤10', '点击"发布"，获取Agent访问链接'],
        ['步骤11', '测试Agent效果，确认回答质量后提交比赛']
    ]

    for row_idx, row_data in enumerate(steps_data):
        for col_idx, cell_text in enumerate(row_data):
            table_steps.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第八部分：注意事项 ==========
    h8 = doc.add_paragraph()
    h8.add_run('第八部分：注意事项').bold = True
    h8.runs[0].font.size = Pt(16)
    set_cell_shading_para(h8, 'FCE4D6')

    doc.add_paragraph('• 知识库上传的文档必须是完整版行业报告，包含所有8个章节')
    doc.add_paragraph('• 工作流触发关键词要覆盖全面，避免用户问题无法匹配')
    doc.add_paragraph('• 系统提示词中的角色设定要与研究报告中的战略投资顾问视角一致')
    doc.add_paragraph('• 发布前务必测试Agent，确保能正确回答各场景维度的问题')
    doc.add_paragraph('• Agent访问链接要确保在比赛评审期间可正常访问')
    doc.add_paragraph('• 技术说明文档要详细，包含工作流截图和测试案例')

    doc.add_paragraph()

    # 结尾
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 构建完成，祝比赛顺利！')
    run.italic = True
    run.font.size = Pt(12)

    # 保存
    output_dir = r'D:\panze（用户分身）\user\全国赛'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '阿里云百炼Agent构建指导方案_运动鞋服_2026-05-03.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

def set_cell_shading_para(para, color):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color)
    pPr.append(shd)

if __name__ == '__main__':
    create_agent_guide()