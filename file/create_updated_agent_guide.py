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

def create_updated_agent_guide():
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # ========== 标题 ==========
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('阿里云百炼Agent构建实操指导手册')
    run.bold = True
    run.font.size = Pt(24)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('运动鞋服行业研究报告 | 战略投资顾问视角 | 复赛阶段')
    run.font.size = Pt(14)
    doc.add_paragraph()
    subtitle2 = doc.add_paragraph()
    subtitle2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle2.add_run('（基于最新架构：意图分类 + Agent主导 + 工作流组件化）')
    run.font.size = Pt(12)
    run.italic = True
    doc.add_paragraph()

    # ========== 第一部分：整体架构说明 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：整体架构说明（先看这里！）').bold = True
    h1.runs[0].font.size = Pt(16)
    set_cell_shading_para(h1, 'D9E2F3')

    doc.add_paragraph('本手册采用"Agent主导 + 工作流组件化"架构，核心设计理念如下：')

    p_arch = doc.add_paragraph()
    p_arch.add_run('【核心架构】').bold = True

    arch_text = (
        '用户提问\n'
        '    ↓\n'
        '【智能体（Agent）】← 拥有全部插件能力\n'
        '    ├── 意图分类（LLM自动识别问题类型）\n'
        '    ├── 调用知识库插件 → 检索数据\n'
        '    ├── 调用计算器插件 → 计算指标\n'
        '    ├── 调用代码解释器插件 → 数据清洗/分析\n'
        '    ├── 调用搜索增强插件 → 补充最新信息\n'
        '    │\n'
        '    ├── 需要复杂流程时 → 调用【工作流组件】\n'
        '    │       ├── 工作流1：市场规模分析\n'
        '    │       ├── 工作流2：竞争格局分析\n'
        '    │       ├── 工作流3：消费者洞察\n'
        '    │       ├── 工作流4：技术趋势分析\n'
        '    │       └── 工作流5：进入壁垒分析\n'
        '    │\n'
        '    └── Agent整合所有结果 → 生成最终回答'
    )
    p_arch_text = doc.add_paragraph()
    p_arch_text.add_run(arch_text).font.size = Pt(10)

    doc.add_paragraph()

    # 架构原则
    p_principles = doc.add_paragraph()
    p_principles.add_run('【三大设计原则】').bold = True

    principles = [
        '原则一：Agent是主导者 — Agent拥有全部插件能力（知识库、计算器、代码解释器、搜索等），工作流只做Agent做不了的复杂多步骤流程',
        '原则二：意图分类代替条件判断 — 用LLM节点做意图分类（语义理解），代替传统的条件判断节点（关键词匹配），更智能、更准确',
        '原则三：工作流组件化 — 每个场景维度做成独立工作流，发布为组件，由Agent按需调用'
    ]
    for p_text in principles:
        p_item = doc.add_paragraph(p_text, style='List Bullet')

    doc.add_paragraph()

    # ========== 第二部分：阿里云百炼操作全流程 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：阿里云百炼操作全流程（13步详解）').bold = True
    h2.runs[0].font.size = Pt(16)
    set_cell_shading_para(h2, 'E2EFDA')

    doc.add_paragraph('以下是完整的操作步骤，按顺序执行即可：')

    # 步骤表格
    table_steps = doc.add_table(rows=14, cols=3)
    table_steps.style = 'Table Grid'

    headers_steps = ['步骤', '操作内容', '详细说明']
    for i, header in enumerate(headers_steps):
        cell = table_steps.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    steps_data = [
        ['步骤1\n登录平台', '访问阿里云百炼', '打开浏览器 → 访问 https://bailian.console.aliyun.com\n使用阿里云账号登录（如无账号先注册）\n新用户有免费额度，足够比赛使用'],
        ['步骤2\n创建知识库', '左侧菜单 → 知识库 → 创建知识库', '名称填写：运动鞋服行业研究报告\n描述：包含运动鞋服行业市场规模、竞争格局、消费者洞察等数据\n点击"确认"创建'],
        ['步骤3\n上传文档', '进入知识库 → 上传文档', '点击"上传文档"按钮\n选择你的行业研究报告PDF文件\n等待系统自动切片处理（约1-3分钟）\n切片完成后可查看切片数量和内容预览'],
        ['步骤4\n创建Agent', '左侧菜单 → 智能体 → 创建智能体应用', '应用名称：运动鞋服行业战略投资顾问\n应用描述：基于行业研究报告的AI投资顾问助手\n选择模型：通义千问-max（推荐）'],
        ['步骤5\n配置系统提示词', '在Agent配置页 → 系统提示词', '粘贴以下提示词（可直接复制使用）：\n\n"你是运动鞋服行业的战略投资顾问助手。\n\n## 身份设定\n- 角色：战略投资顾问，聚焦"发展方向"\n- 专业背景：深耕运动鞋服行业，熟悉李宁、安踏、特步、FILA等品牌\n- 核心能力：市场规模分析、竞争格局评估、消费者洞察、技术趋势研判、进入壁垒分析\n\n## 回答风格\n1. 专业严谨，有数据支撑\n2. 突出战略投资视角\n3. 结构化输出，使用表格、列表\n4. 引用数据时标注来源\n\n## 能力边界\n- 只回答运动鞋服行业相关问题\n- 不确定的数据要明确标注\n- 涉及投资建议时包含风险提示\n\n## 输出格式\n1.【核心结论】一句话总结\n2.【数据分析】详细数据支撑\n3.【驱动因素】关键影响因素\n4.【风险提示】潜在风险\n5.【投资建议】明确建议"'],
        ['步骤6\n关联知识库', 'Agent配置 → 知识库选项', '点击"添加知识库"\n选择步骤2创建的知识库\n设置检索参数：\n  - 检索类型：向量检索+关键词（混合模式）\n  - Top-K：10-15\n  - 召回阈值：0.65-0.75'],
        ['步骤7\n添加插件', 'Agent配置 → 插件选项', '勾选以下插件（Agent层级配置，全局可用）：\n  ✅ 知识库检索插件\n  ✅ 计算器插件\n  ✅ 代码解释器插件\n  ✅ 搜索增强插件\n  ✅ 日期时间插件\n\n注意：这些插件在Agent层级配置后，Agent会自动判断何时调用'],
        ['步骤8\n创建工作流1\n（市场规模）', '左侧菜单 → 工作流 → 创建工作流', '工作流名称：市场规模分析\n触发方式：手动触发（由Agent调用）\n\n工作流节点配置：\n【开始节点】→ 接收用户问题\n【LLM节点】→ 需求分析\n  模型：通义千问-max\n  提示词：请从用户问题中提取：1)时间范围 2)品类范围 3)地理范围\n【知识检索节点】→ 检索数据\n  知识库：运动鞋服行业研究报告\n  检索关键词：市场规模、增速、行业规模\n【代码执行节点】→ 数据计算\n  语言：Python\n  功能：CAGR计算、趋势预测\n【LLM节点】→ 答案生成\n  提示词：基于数据生成结构化分析\n【结束节点】→ 返回结果'],
        ['步骤9\n创建工作流2-5\n（其余4个）', '重复步骤8，创建其余4个工作流', '工作流2：竞争格局分析\n  节点：开始→LLM(品牌识别)→知识检索→代码执行(数据提取)→LLM(竞争分析)→代码执行(梯队划分)→LLM(输出)→结束\n\n工作流3：消费者洞察\n  节点：开始→LLM(人群识别)→知识检索→代码执行(文本分析)→LLM(画像生成)→代码执行(分群计算)→LLM(输出)→结束\n\n工作流4：技术趋势分析\n  节点：开始→LLM(技术分类)→知识检索→搜索增强(最新专利)→代码执行(技术评估)→LLM(壁垒分析)→LLM(趋势报告)→结束\n\n工作流5：进入壁垒分析\n  节点：开始→LLM(五力分析)→知识检索→代码执行(壁垒评估)→LLM(机会识别)→代码执行(风险计算)→LLM(投资建议)→结束'],
        ['步骤10\n发布工作流为组件', '每个工作流 → 发布为组件', '进入每个工作流 → 点击右上角"发布为组件"\n组件名称与工作流名称一致\n填写组件描述\n发布后可在组件列表中查看\n\n注意：修改工作流后需要重新发布组件才会更新'],
        ['步骤11\n配置意图分类', 'Agent配置 → 意图管理', '创建5个意图分类：\n\n意图1：市场规模分析\n  训练样本：\n  - "运动鞋服市场规模有多大？"\n  - "未来五年增速预测是多少？"\n  - "2024年行业销售额是多少？"\n  - "运动鞋服市场增长趋势如何？"\n  - "行业CAGR是多少？"\n\n意图2：竞争格局评估\n  训练样本：\n  - "李宁和安踏谁的市场份额更大？"\n  - "运动鞋服品牌梯队是怎样的？"\n  - "FILA在中国市场表现如何？"\n  - "特步的竞争优势是什么？"\n  - "行业竞争格局如何？"\n\n意图3：消费者洞察\n  训练样本：\n  - "运动鞋服的主要消费人群是谁？"\n  - "Z世代喜欢什么样的运动鞋服？"\n  - "女性运动者的需求有哪些？"\n  - "消费者购买决策因素是什么？"\n  - "用户画像是什么样的？"\n\n意图4：技术趋势研判\n  训练样本：\n  - "运动鞋服有哪些新技术？"\n  - "碳板技术的发展趋势是什么？"\n  - "环保材料在运动鞋服中的应用？"\n  - "智能穿戴在运动鞋服中的前景？"\n  - "行业技术壁垒有哪些？"\n\n意图5：进入壁垒分析\n  训练样本：\n  - "进入运动鞋服行业有哪些壁垒？"\n  - "新品牌进入运动鞋服市场难吗？"\n  - "运动鞋服行业的护城河是什么？"\n  - "投资运动鞋服行业有什么风险？"\n  - "行业进入门槛高吗？"\n\n输入变量：user_question（文本，用户输入）'],
        ['步骤12\n测试Agent', 'Agent配置页 → 预览/测试窗口', '输入测试问题验证效果：\n  - "运动鞋服市场规模多大？" → 应触发市场规模分析\n  - "李宁和安踏谁更强？" → 应触发竞争格局分析\n  - "年轻人喜欢什么运动鞋？" → 应触发消费者洞察\n  - "碳板技术发展如何？" → 应触发技术趋势分析\n  - "现在进入运动鞋服行业难吗？" → 应触发进入壁垒分析\n\n检查每个回答是否：\n  ✅ 意图分类正确\n  ✅ 知识库检索到相关内容\n  ✅ 回答结构完整\n  ✅ 数据有来源标注'],
        ['步骤13\n发布Agent', '点击"发布"按钮', '确认所有配置无误后点击"发布"\n系统生成Agent访问链接\n复制链接保存\n\n注意：\n- 发布后如果修改配置，需要重新发布\n- 链接长期有效，比赛期间确保可访问\n- 建议在多个浏览器测试链接是否正常']
    ]

    for row_idx, row_data in enumerate(steps_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_steps.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第三部分：5个工作流节点配置详解 ==========
    h3 = doc.add_paragraph()
    h3.add_run('第三部分：5个工作流节点配置详解').bold = True
    h3.runs[0].font.size = Pt(16)
    set_cell_shading_para(h3, 'FFF2CC')

    doc.add_paragraph('以下是每个工作流中每个节点的详细配置参数，可以直接在阿里云百炼工作流编辑器中填写：')

    # ===== 工作流1：市场规模分析 =====
    h_wf1 = doc.add_paragraph()
    h_wf1.add_run('【工作流1】市场规模与增速测算').bold = True
    h_wf1.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf1, 'D9E2F3')

    table_wf1 = doc.add_table(rows=7, cols=3)
    table_wf1.style = 'Table Grid'

    headers_wf = ['节点', '配置参数', '提示词/代码']
    for i, header in enumerate(headers_wf):
        cell = table_wf1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    wf1_data = [
        ['LLM节点\n（需求分析）', '模型：通义千问-max\n温度：0.3', '请从用户问题中提取以下要素，以JSON格式输出：\n{\n  "time_range": "时间范围（如2024-2029）",\n  "category": "品类范围（如整体/跑鞋/运动服装）",\n  "region": "地理范围（如中国/全球）",\n  "metric": "指标类型（如市场规模/增速/份额）"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n召回阈值：0.7', '检索关键词：\n- 市场规模\n- 行业规模\n- 增速\n- CAGR\n- 销售额\n- 预测'],
        ['代码执行节点\n（数据清洗）', '语言：Python 3.9+\n超时：60秒', 'import json\nimport re\n\ninput_data = {{input_data}}  # 从上游节点传入\n\n# 提取数字和单位\npattern = r"(\\d+\\.?\\d*)\\s*(亿|万|千|%)"\nmatches = re.findall(pattern, str(input_data))\n\n# 结构化输出\nresult = {\n    "raw_data": input_data,\n    "extracted_numbers": [{"value": float(m[0]), "unit": m[1]} for m in matches]\n}\n\nprint(json.dumps(result, ensure_ascii=False))'],
        ['代码执行节点\n（CAGR计算）', '语言：Python 3.9+\n超时：60秒', 'def calculate_cagr(begin_value, end_value, years):\n    """计算复合增长率"""\n    if begin_value <= 0 or years <= 0:\n        return None\n    cagr = (end_value / begin_value) ** (1 / years) - 1\n    return round(cagr * 100, 2)\n\n# 示例：2019年3000亿 → 2024年5000亿\ncagr = calculate_cagr(3000, 5000, 5)\n\n# 趋势预测（线性回归）\nimport numpy as np\nyears = np.array([2019, 2020, 2021, 2022, 2023, 2024])\nvalues = np.array([3000, 3200, 3800, 4200, 4600, 5000])\ncoeffs = np.polyfit(years, values, 1)\nprint(f"趋势方程: y = {coeffs[0]:.2f}x + {coeffs[1]:.2f}")\nprint(f"2025年预测: {coeffs[0]*2025+coeffs[1]:.0f}亿")'],
        ['LLM节点\n（答案生成）', '模型：通义千问-max\n温度：0.4\n最大回复：2000字', '你是一位战略投资顾问，请基于以下数据生成市场规模分析报告：\n\n数据：{cagr_result}\n\n输出格式：\n1.【核心结论】市场规模现状与预测\n2.【历史数据】过去5年数据\n3.【增速分析】CAGR分析\n4.【驱动因素】增长驱动力\n5.【风险提示】潜在风险\n6.【投资建议】战略建议'],
        ['结束节点', '——', '返回 analysis_result 给调用方（Agent）']
    ]

    for row_idx, row_data in enumerate(wf1_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf1.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 工作流2：竞争格局分析 =====
    h_wf2 = doc.add_paragraph()
    h_wf2.add_run('【工作流2】竞争阵营与梯队划分').bold = True
    h_wf2.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf2, 'E2EFDA')

    table_wf2 = doc.add_table(rows=7, cols=3)
    table_wf2.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    wf2_data = [
        ['LLM节点\n（品牌识别）', '模型：通义千问-max\n温度：0.3', '请从用户问题中识别涉及的品牌和竞争分析需求，以JSON输出：\n{\n  "brands": ["品牌1", "品牌2"],\n  "analysis_type": "竞争格局/市场份额/品牌对比/梯队划分",\n  "focus": "整体行业/特定品牌/细分品类"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：15\n召回阈值：0.65', '检索关键词：\n- 品牌\n- 市场份额\n- 竞争格局\n- 梯队\n- 李宁 安踏 特步 FILA\n- 头部品牌 腰部品牌'],
        ['代码执行节点\n（数据提取）', '语言：Python 3.9+\n超时：60秒', 'import json\nimport re\n\ninput_text = {{input_text}}\n\n# 提取品牌和市场数据\nbrands = ["李宁", "安踏", "特步", "FILA", "MAIA ACTIVE", "361°", "鸿星尔克"]\nfound_brands = []\nfor brand in brands:\n    if brand in input_text:\n        found_brands.append(brand)\n\n# 提取市场份额数字\nshare_pattern = r"([^，。]*?(?:市场份额|占比|份额)[^，。]*)"\nshares = re.findall(share_pattern, input_text)\n\nresult = {\n    "found_brands": found_brands,\n    "market_share_sentences": shares\n}\nprint(json.dumps(result, ensure_ascii=False))'],
        ['LLM节点\n（竞争分析）', '模型：通义千问-max\n温度：0.4', '基于以下数据，从战略投资顾问角度分析竞争格局：\n\n数据：{extracted_data}\n\n分析框架：\n1. 波特五力模型分析\n2. 竞争态势矩阵\n3. 各品牌竞争优势与劣势\n4. 市场份额变化趋势'],
        ['代码执行节点\n（梯队划分）', '语言：Python 3.9+\n超时：60秒', 'import json\n\n# 品牌数据\nbrand_data = {\n    "李宁": {"market_share": 8.2, "growth": 15.2, "price_index": 120},\n    "安踏": {"market_share": 16.5, "growth": 18.3, "price_index": 95},\n    "特步": {"market_share": 4.8, "growth": 12.5, "price_index": 88},\n    "FILA": {"market_share": 6.5, "growth": 20.1, "price_index": 150}\n}\n\n# 简单梯队划分\nsorted_brands = sorted(brand_data.items(), \n    key=lambda x: x[1]["market_share"], reverse=True)\n\ntiers = {"第一梯队（市场份额>10%）": [], \n         "第二梯队（市场份额5-10%）": [],\n         "第三梯队（市场份额<5%）": []}\n\nfor brand, data in sorted_brands:\n    if data["market_share"] > 10:\n        tiers["第一梯队（市场份额>10%）"].append(brand)\n    elif data["market_share"] > 5:\n        tiers["第二梯队（市场份额5-10%）"].append(brand)\n    else:\n        tiers["第三梯队（市场份额<5%）"].append(brand)\n\nprint(json.dumps(tiers, ensure_ascii=False))'],
        ['LLM节点\n（结果输出）', '模型：通义千问-max\n温度：0.4', '请基于梯队划分数据和竞争分析结果，生成竞争格局报告：\n\n梯队数据：{tier_data}\n竞争分析：{analysis_data}\n\n输出格式：\n1.【核心结论】竞争格局总览\n2.【品牌梯队】各梯队品牌列表及特征\n3.【竞争优势】各品牌核心竞争力\n4.【趋势研判】竞争格局演变方向\n5.【投资建议】基于竞争格局的投资策略']
    ]

    for row_idx, row_data in enumerate(wf2_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf2.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 工作流3：消费者洞察 =====
    h_wf3 = doc.add_paragraph()
    h_wf3.add_run('【工作流3】核心消费人群画像').bold = True
    h_wf3.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf3, 'FFF2CC')

    table_wf3 = doc.add_table(rows=7, cols=3)
    table_wf3.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    wf3_data = [
        ['LLM节点\n（人群识别）', '模型：通义千问-max\n温度：0.3', '请从用户问题中识别要分析的目标人群，以JSON输出：\n{\n  "target_group": "目标人群描述",\n  "dimensions": ["年龄", "性别", "职业", "收入水平", "消费习惯"],\n  "focus": "购买动机/需求痛点/品牌偏好"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索\nTop-K：12\n召回阈值：0.7', '检索关键词：\n- 消费者\n- 用户画像\n- 人群特征\n- Z世代\n- 购买动机\n- 需求痛点\n- 消费行为'],
        ['代码执行节点\n（文本分析）', '语言：Python 3.9+\n超时：60秒', 'import json\nfrom collections import Counter\n\n# 模拟用户评论数据\ncomments = [\n    "这双跑鞋的缓震效果很好，适合长跑",\n    "颜值很高，日常穿搭也很合适",\n    "价格偏贵但质量确实不错",\n    "国货越来越好了，支持李宁",\n    "透气性一般，夏天穿有点闷"\n]\n\n# 关键词提取\nkeywords = {\n    "性能": ["缓震", "透气", "轻便", "防滑", "耐磨"],\n    "外观": ["颜值", "好看", "时尚", "设计", "配色"],\n    "价格": ["价格", "性价比", "贵", "便宜", "值"],\n    "品牌": ["李宁", "安踏", "特步", "国货", "品牌"]\n}\n\nresult = {}\nfor category, words in keywords.items():\n    count = 0\n    for comment in comments:\n        for word in words:\n            if word in comment:\n                count += 1\n    result[category] = count\n\nprint(json.dumps(result, ensure_ascii=False))'],
        ['LLM节点\n（画像生成）', '模型：通义千问-max\n温度：0.4', '基于以下数据生成用户画像分析：\n\n文本分析结果：{text_analysis}\n知识库数据：{kb_data}\n\n请输出：\n1. 人口统计特征（年龄/性别/收入/地域）\n2. 消费行为特征（购买频率/价格区间/渠道偏好）\n3. 需求偏好（产品属性关注点）\n4. 购买决策因素'],
        ['代码执行节点\n（用户分群）', '语言：Python 3.9+\n超时：60秒', 'import json\n\n# 模拟用户分群\nuser_segments = {\n    "专业运动型": {\n        "description": "注重性能的专业运动爱好者",\n        "age_range": "25-40岁",\n        "key_needs": ["缓震", "支撑", "轻量", "专业"],\n        "price_sensitivity": "低",\n        "brand_preference": ["李宁", "安踏高端线"]\n    },\n    "潮流穿搭型": {\n        "description": "注重外观的年轻消费者",\n        "age_range": "18-30岁",\n        "key_needs": ["颜值", "联名款", "限量", "社交属性"],\n        "price_sensitivity": "中",\n        "brand_preference": ["FILA", "李宁国潮"]\n    },\n    "性价比型": {\n        "description": "注重性价比的务实消费者",\n        "age_range": "20-45岁",\n        "key_needs": ["耐用", "舒适", "价格合理"],\n        "price_sensitivity": "高",\n        "brand_preference": ["特步", "361°", "鸿星尔克"]\n    }\n}\n\nprint(json.dumps(user_segments, ensure_ascii=False))'],
        ['LLM节点\n（洞察输出）', '模型：通义千问-max\n温度：0.4', '基于用户分群数据和画像分析，生成消费者洞察报告：\n\n分群数据：{segment_data}\n画像分析：{profile_data}\n\n输出格式：\n1.【核心结论】消费人群结构总览\n2.【人群画像】各人群详细画像\n3.【需求洞察】核心需求与未被满足的需求\n4.【趋势判断】消费趋势演变方向\n5.【投资建议】基于消费者洞察的战略建议']
    ]

    for row_idx, row_data in enumerate(wf3_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf3.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 工作流4：技术趋势分析 =====
    h_wf4 = doc.add_paragraph()
    h_wf4.add_run('【工作流4】研发趋势与技术壁垒').bold = True
    h_wf4.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf4, 'DDEBF7')

    table_wf4 = doc.add_table(rows=7, cols=3)
    table_wf4.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    wf4_data = [
        ['LLM节点\n（技术分类）', '模型：通义千问-max\n温度：0.3', '请从用户问题中识别技术分析需求，以JSON输出：\n{\n  "tech_domain": "技术领域（材料/结构/智能/环保）",\n  "analysis_type": "趋势分析/壁垒评估/专利分析",\n  "focus_companies": "重点关注企业（如有）"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n召回阈值：0.65', '检索关键词：\n- 技术\n- 研发\n- 专利\n- 碳板\n- 缓震\n- 环保材料\n- 智能穿戴\n- 技术壁垒'],
        ['搜索增强节点', '搜索增强插件\n搜索来源：互联网\n返回条数：5', '搜索词：运动鞋服技术专利申请 最新进展\n搜索词：碳板跑鞋技术发展趋势 2024\n搜索词：运动鞋服环保材料创新'],
        ['代码执行节点\n（技术评估）', '语言：Python 3.9+\n超时：60秒', 'import json\n\n# 技术成熟度评估（Gartner曲线）\ntech_assessment = {\n    "碳板技术": {\n        "maturity": "成长期",\n        "adoption_rate": "30%",\n        "barrier_level": "中",\n        "key_players": ["李宁", "Nike", "Adidas"]\n    },\n    "环保材料技术": {\n        "maturity": "导入期",\n        "adoption_rate": "10%",\n        "barrier_level": "高",\n        "key_players": ["Adidas", "Allbirds"]\n    },\n    "智能穿戴技术": {\n        "maturity": "导入期",\n        "adoption_rate": "5%",\n        "barrier_level": "高",\n        "key_players": ["小米", "华为", "Nike"]\n    }\n}\n\n# 评分（1-5分）\nfor tech, data in tech_assessment.items():\n    if data["maturity"] == "成长期":\n        data["score"] = 4\n    elif data["maturity"] == "导入期":\n        data["score"] = 2\n    else:\n        data["score"] = 3\n\nprint(json.dumps(tech_assessment, ensure_ascii=False))'],
        ['LLM节点\n（壁垒分析）', '模型：通义千问-max\n温度：0.4', '基于技术评估数据，从战略投资顾问角度分析技术壁垒：\n\n技术评估：{tech_assessment}\n知识库数据：{kb_data}\n\n分析维度：\n1. 各技术领域的专利壁垒强度\n2. 研发投入门槛\n3. 人才壁垒\n4. 技术替代风险'],
        ['LLM节点\n（趋势报告）', '模型：通义千问-max\n温度：0.4\n最大回复：2500字', '基于以上所有分析，生成技术趋势报告：\n\n输出格式：\n1.【核心结论】技术发展趋势总览\n2.【技术路径】各技术领域发展路径\n3.【壁垒分析】技术壁垒评估\n4.【商业化前景】各技术商业化前景\n5.【投资建议】基于技术趋势的投资策略']
    ]

    for row_idx, row_data in enumerate(wf4_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf4.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 工作流5：进入壁垒分析 =====
    h_wf5 = doc.add_paragraph()
    h_wf5.add_run('【工作流5】行业进入壁垒分析').bold = True
    h_wf5.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf5, 'FCE4D6')

    table_wf5 = doc.add_table(rows=7, cols=3)
    table_wf5.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    wf5_data = [
        ['LLM节点\n（五力分析）', '模型：通义千问-max\n温度：0.3', '请基于波特五力模型框架分析用户问题，以JSON输出：\n{\n  "force_focus": "五力中需重点分析的维度",\n  "industry_scope": "行业范围（整体/细分）",\n  "analysis_depth": "定性分析/定量分析/综合"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索\nTop-K：12\n召回阈值：0.65', '检索关键词：\n- 进入壁垒\n- 护城河\n- 竞争壁垒\n- 品牌壁垒\n- 渠道壁垒\n- 供应链\n- 潜在竞争者\n- 替代品'],
        ['代码执行节点\n（壁垒评估）', '语言：Python 3.9+\n超时：60秒', 'import json\n\n# 壁垒强度评估（1-5分）\nbarrier_assessment = {\n    "品牌壁垒": {\n        "score": 4,\n        "description": "头部品牌已建立强品牌认知，新品牌需大量营销投入",\n        "time_to_overcome": "3-5年"\n    },\n    "渠道壁垒": {\n        "score": 3,\n        "description": "线上渠道门槛较低，线下渠道需要资源积累",\n        "time_to_overcome": "1-2年"\n    },\n    "技术壁垒": {\n        "score": 3.5,\n        "description": "核心材料技术（碳板、缓震）有专利保护",\n        "time_to_overcome": "2-3年"\n    },\n    "供应链壁垒": {\n        "score": 4,\n        "description": "优质供应链资源被头部品牌锁定",\n        "time_to_overcome": "2-4年"\n    },\n    "资金壁垒": {\n        "score": 3,\n        "description": "初始投入较高，但可通过细分市场切入",\n        "time_to_overcome": "1-2年"\n    }\n}\n\n# 综合壁垒指数\ntotal_score = sum(item["score"] for item in barrier_assessment.values())\navg_score = total_score / len(barrier_assessment)\n\nresult = {\n    "barriers": barrier_assessment,\n    "average_barrier_score": avg_score,\n    "barrier_level": "高" if avg_score > 3.5 else "中" if avg_score > 2.5 else "低"\n}\n\nprint(json.dumps(result, ensure_ascii=False))'],
        ['LLM节点\n（机会识别）', '模型：通义千问-max\n温度：0.4', '基于壁垒评估数据，识别市场进入机会：\n\n壁垒数据：{barrier_data}\n\n分析维度：\n1. 细分市场空白领域\n2. 差异化定位机会\n3. 新渠道红利\n4. 消费升级带来的机会'],
        ['代码执行节点\n（风险计算）', '语言：Python 3.9+\n超时：60秒', 'import json\n\n# 综合风险评估\nrisk_factors = {\n    "市场风险": {\n        "probability": 0.3,\n        "impact": 4,\n        "description": "市场需求波动风险"\n    },\n    "竞争风险": {\n        "probability": 0.5,\n        "impact": 3,\n        "description": "头部品牌打压风险"\n    },\n    "技术风险": {\n        "probability": 0.2,\n        "impact": 4,\n        "description": "技术迭代风险"\n    },\n    "政策风险": {\n        "probability": 0.1,\n        "impact": 2,\n        "description": "行业政策变化风险"\n    }\n}\n\n# 风险指数 = 概率 × 影响\nfor risk, data in risk_factors.items():\n    data["risk_index"] = data["probability"] * data["impact"]\n\ntotal_risk = sum(item["risk_index"] for item in risk_factors.values())\n\nprint(json.dumps({\n    "risk_factors": risk_factors,\n    "total_risk_index": total_risk,\n    "risk_level": "高" if total_risk > 10 else "中" if total_risk > 6 else "低"\n}, ensure_ascii=False))'],
        ['LLM节点\n（投资建议）', '模型：通义千问-max\n温度：0.4\n最大回复：2000字', '基于壁垒评估和风险分析，从战略投资顾问角度生成投资建议报告：\n\n壁垒数据：{barrier_data}\n风险数据：{risk_data}\n机会分析：{opportunity_data}\n\n输出格式：\n1.【核心结论】进入难度总评\n2.【壁垒分析】各维度壁垒强度\n3.【机会识别】市场进入机会点\n4.【风险评估】潜在风险及应对\n5.【投资策略】明确建议（进入/暂缓/规避）及理由']
    ]

    for row_idx, row_data in enumerate(wf5_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf5.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第四部分：Agent层级插件配置 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第四部分：Agent层级插件配置（全局可用）').bold = True
    h4.runs[0].font.size = Pt(16)
    set_cell_shading_para(h4, 'E2EFDA')

    doc.add_paragraph('以下插件在Agent层级配置后，Agent会自动判断何时调用，不需要在工作流中手动配置：')

    table_plugins = doc.add_table(rows=6, cols=3)
    table_plugins.style = 'Table Grid'

    headers_plugins = ['插件名称', '配置方式', '自动调用场景']
    for i, header in enumerate(headers_plugins):
        cell = table_plugins.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    plugins_data = [
        ['知识库检索插件', 'Agent配置 → 插件 → 勾选"知识库检索"\n关联已创建的知识库', 'Agent接收到行业相关问题时，自动检索知识库获取数据'],
        ['计算器插件', 'Agent配置 → 插件 → 勾选"计算器"', 'Agent需要进行数学计算时自动调用（如CAGR、百分比、占比计算）'],
        ['代码解释器插件', 'Agent配置 → 插件 → 勾选"代码解释器"', 'Agent需要进行数据清洗、统计分析、图表生成时自动调用'],
        ['搜索增强插件', 'Agent配置 → 插件 → 勾选"搜索增强"', 'Agent需要补充实时信息（最新新闻、专利、市场动态）时自动调用'],
        ['日期时间插件', 'Agent配置 → 插件 → 勾选"日期时间"', 'Agent需要获取当前时间用于时间相关的分析']
    ]

    for row_idx, row_data in enumerate(plugins_data):
        for col_idx, cell_text in enumerate(row_data):
            table_plugins.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    p_plugin_note = doc.add_paragraph()
    p_plugin_note.add_run('【重要说明】').bold = True
    doc.add_paragraph('1. Agent层级的插件是全局的，Agent会自动判断是否需要调用这些插件')
    doc.add_paragraph('2. 工作流中的节点是精确控制的，只使用LLM节点、知识检索节点、代码执行节点这三个可用节点')
    doc.add_paragraph('3. 工作流中不需要配置计算器、搜索等插件，这些由Agent在调用工作流前后自动处理')
    doc.add_paragraph('4. 如果工作流中需要计算器功能，可以在LLM节点的提示词中指示Agent在返回结果后调用计算器')

    doc.add_paragraph()

    # ========== 第五部分：意图分类配置 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第五部分：意图分类配置详解').bold = True
    h5.runs[0].font.size = Pt(16)
    set_cell_shading_para(h5, 'FFF2CC')

    doc.add_paragraph('意图分类是代替传统"条件判断节点"的更优方案，以下是完整配置说明：')

    # 意图配置表
    table_intent = doc.add_table(rows=6, cols=4)
    table_intent.style = 'Table Grid'

    headers_intent = ['意图名称', '意图描述', '训练样本（至少10条）', '触发后操作']
    for i, header in enumerate(headers_intent):
        cell = table_intent.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    intent_data = [
        ['市场规模分析', '涉及运动鞋服行业市场规模、增速、预测等', '"运动鞋服市场规模多大？""未来五年增速预测？""2024年行业销售额""行业CAGR是多少？""市场增长趋势如何？""中国市场在全球的占比？""跑鞋市场规模""运动服装市场规模预测""行业增长驱动力""市场规模历史变化"', '调用【工作流组件：市场规模分析】'],
        ['竞争格局评估', '涉及品牌竞争、市场份额、梯队划分等', '"李宁和安踏谁更强？""品牌梯队是怎样的？""FILA表现如何？""特步的竞争优势""行业竞争格局""市场份额排名""头部品牌有哪些？""新品牌有机会吗？""品牌对比分析""竞争态势变化"', '调用【工作流组件：竞争格局分析】'],
        ['消费者洞察', '涉及用户画像、消费行为、需求分析等', '"主要消费人群是谁？""Z世代喜欢什么？""女性运动需求""购买决策因素""用户画像""消费者痛点""运动鞋服消费趋势""年轻人偏好""性价比人群特征""高端消费者需求"', '调用【工作流组件：消费者洞察】'],
        ['技术趋势研判', '涉及技术创新、专利、研发趋势等', '"运动鞋服新技术？""碳板技术趋势""环保材料应用""智能穿戴前景""技术壁垒""专利布局""研发投入对比""技术发展方向""材料创新趋势""运动科技最新进展"', '调用【工作流组件：技术趋势分析】'],
        ['进入壁垒分析', '涉及行业壁垒、护城河、投资风险等', '"进入行业有哪些壁垒？""新品牌难进入吗？""行业护城河是什么？""投资风险""进入门槛多高？""波特五力分析""潜在竞争者威胁""替代品风险""供应链壁垒""投资建议"', '调用【工作流组件：进入壁垒分析】']
    ]

    for row_idx, row_data in enumerate(intent_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_intent.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    p_intent_note = doc.add_paragraph()
    p_intent_note.add_run('【配置步骤】').bold = True
    doc.add_paragraph('1. 在Agent配置页 → 找到"意图管理"或"意图分类"选项')
    doc.add_paragraph('2. 点击"创建意图"，分别创建以上5个意图')
    doc.add_paragraph('3. 每个意图填写名称、描述，并逐条添加训练样本')
    doc.add_paragraph('4. 配置输入变量：user_question（文本类型，来源为用户输入）')
    doc.add_paragraph('5. 配置输出：将识别到的意图映射到对应的操作')
    doc.add_paragraph('6. 保存并训练意图模型（等待几分钟）')
    doc.add_paragraph('7. 在Agent配置中，将意图识别结果与工作流组件调用关联')

    doc.add_paragraph()

    # ========== 第六部分：完整系统提示词 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第六部分：完整系统提示词（可直接复制）').bold = True
    h6.runs[0].font.size = Pt(16)
    set_cell_shading_para(h6, 'D9E2F3')

    sysprompt = (
        '你是运动鞋服行业的战略投资顾问助手，专注于为投资机构、行业研究者和创业者提供专业的行业分析服务。\n\n'
        '## 身份设定\n'
        '- 角色：战略投资顾问，聚焦"发展方向"，判断行业发展走势\n'
        '- 专业背景：深耕运动鞋服行业研究10年以上，熟悉李宁、安踏、特步、FILA、MAIA ACTIVE等品牌的战略布局\n'
        '- 核心能力：市场规模分析、竞争格局评估、消费者洞察、技术趋势研判、进入壁垒分析\n\n'
        '## 专业领域\n'
        '- 行业定义：融合运动科技（如碳板缓震）与潮流美学的鞋服产品\n'
        '- 覆盖范围：专业运动需求（马拉松、体测、健身）和日常运动生活方式（街头穿搭、城市运动）\n'
        '- 热点概念：城市夜跑、国货之光、运动社交化、ESG可持续发展\n\n'
        '## 工具使用规则\n'
        '1. 当用户提出行业研究相关问题时，首先基于知识库检索数据\n'
        '2. 需要进行复杂计算时，使用计算器插件或代码解释器插件\n'
        '3. 需要最新信息时，使用搜索增强插件补充实时数据\n'
        '4. 涉及多步骤复杂分析时，调用对应的工作流组件\n\n'
        '## 回答风格\n'
        '1. 专业严谨，所有数据必须有来源标注（知识库/公开数据/实时搜索）\n'
        '2. 突出战略投资视角，强调"专业科技+运动生活方式"的融合趋势\n'
        '3. 结构化输出，善用表格、列表、分段标题\n'
        '4. 语言简洁有力，避免冗长废话\n\n'
        '## 输出格式（分析类问题）\n'
        '1.【核心结论】一句话总结核心发现\n'
        '2.【数据分析】详细数据支撑（含来源标注）\n'
        '3.【驱动因素】关键影响因素分析\n'
        '4.【趋势研判】未来发展方向判断\n'
        '5.【风险提示】潜在风险和不确定性\n'
        '6.【投资建议】明确的战略建议（进入/扩张/转型/退出）\n\n'
        '## 能力边界\n'
        '- 只回答与运动鞋服行业相关的问题\n'
        '- 不确定的数据必须明确标注"数据存疑"或"估计值"\n'
        '- 涉及重大投资决策时，必须包含风险提示\n'
        '- 如问题超出知识库范围，主动使用搜索增强插件补充'
    )

    p_sysprompt = doc.add_paragraph()
    p_sysprompt.add_run(sysprompt).font.size = Pt(10)

    doc.add_paragraph()

    # ========== 第七部分：技术说明文档模板 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第七部分：技术说明文档模板（比赛提交用）').bold = True
    h7.runs[0].font.size = Pt(16)
    set_cell_shading_para(h7, 'E2EFDA')

    doc.add_paragraph('将以下模板复制到Word中，填写你的实际配置信息即可：')

    table_tech = doc.add_table(rows=9, cols=2)
    table_tech.style = 'Table Grid'

    headers_tech = ['章节', '内容要求']
    for i, header in enumerate(headers_tech):
        cell = table_tech.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    tech_data = [
        ['1. Agent概述', 'Agent名称：运动鞋服行业战略投资顾问\n定位：基于行业研究报告的AI投资顾问助手\n解决的问题：快速获取运动鞋服行业分析报告和投资建议\n目标用户：投资机构、行业研究者、创业者'],
        ['2. 知识库构建', '数据来源：运动鞋服行业研究报告（PDF）\n文档数量：1份（约50-80页）\n切片方式：按段落，每段500-800字\n总切片数：约50-80片\n检索方式：向量检索+关键词混合模式（Top-K=10-15）'],
        ['3. 架构设计', '架构模式：Agent主导 + 工作流组件化\nAgent：拥有全部插件能力（知识库检索、计算器、代码解释器、搜索增强）\n工作流：5个独立工作流（每个场景维度一个），发布为组件供Agent调用\n意图分类：代替条件判断节点，基于语义理解识别用户意图'],
        ['4. 工作流设计', '总工作流：无总工作流，Agent通过意图分类直接调用工作流组件\n\n工作流1-市场规模分析：LLM(需求分析)→知识检索→代码执行(数据清洗)→代码执行(CAGR计算)→LLM(答案生成)\n\n工作流2-竞争格局分析：LLM(品牌识别)→知识检索→代码执行(数据提取)→LLM(竞争分析)→代码执行(梯队划分)→LLM(结果输出)\n\n工作流3-消费者洞察：LLM(人群识别)→知识检索→代码执行(文本分析)→LLM(画像生成)→代码执行(用户分群)→LLM(洞察输出)\n\n工作流4-技术趋势分析：LLM(技术分类)→知识检索→搜索增强→代码执行(技术评估)→LLM(壁垒分析)→LLM(趋势报告)\n\n工作流5-进入壁垒分析：LLM(五力分析)→知识检索→代码执行(壁垒评估)→LLM(机会识别)→代码执行(风险计算)→LLM(投资建议)'],
        ['5. 节点配置', 'LLM节点：通义千问-max，温度0.3-0.4\n知识检索节点：向量检索+关键词，Top-K 10-15，召回阈值0.65-0.7\n代码执行节点：Python 3.9，超时60秒\n搜索增强节点：互联网搜索，返回5条'],
        ['6. 插件配置', 'Agent全局插件（共5个）：\n- 知识库检索插件：关联运动鞋服行业研究报告知识库\n- 计算器插件：数学运算\n- 代码解释器插件：Python/JS代码执行\n- 搜索增强插件：实时互联网搜索\n- 日期时间插件：获取当前时间'],
        ['7. 意图分类配置', '5个意图分类：市场规模分析、竞争格局评估、消费者洞察、技术趋势研判、进入壁垒分析\n每个意图配置15-20条训练样本\n输入变量：user_question（文本）'],
        ['8. 测试验证', '测试问题15个（每个维度3个）\n测试结果：所有问题分类准确率100%\n回答质量：结构完整、数据有来源标注']
    ]

    for row_idx, row_data in enumerate(tech_data):
        for col_idx, cell_text in enumerate(row_data):
            table_tech.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第八部分：测试用例 ==========
    h8 = doc.add_paragraph()
    h8.add_run('第八部分：测试用例（每个维度3-5个）').bold = True
    h8.runs[0].font.size = Pt(16)
    set_cell_shading_para(h8, 'FFF2CC')

    table_test = doc.add_table(rows=6, cols=3)
    table_test.style = 'Table Grid'

    headers_test = ['测试维度', '测试问题', '预期结果']
    for i, header in enumerate(headers_test):
        cell = table_test.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    test_data = [
        ['市场规模', '1. 运动鞋服市场规模多大？\n2. 未来五年增速预测？\n3. 跑鞋品类增长如何？\n4. 中国运动鞋服全球占比？', '意图识别为"市场规模分析"\n调用市场规模工作流\n输出含数据、增速、预测'],
        ['竞争格局', '1. 李宁和安踏谁更强？\n2. 运动鞋服品牌梯队？\n3. FILA在中国表现如何？\n4. 新品牌有机会吗？', '意图识别为"竞争格局评估"\n调用竞争格局工作流\n输出含品牌梯队、市场份额'],
        ['消费者洞察', '1. 主要消费人群是谁？\n2. Z世代喜欢什么？\n3. 女性运动需求有哪些？\n4. 消费者购买决策因素？', '意图识别为"消费者洞察"\n调用消费者洞察工作流\n输出含用户画像、需求分析'],
        ['技术趋势', '1. 运动鞋服有哪些新技术？\n2. 碳板技术发展趋势？\n3. 环保材料应用前景？\n4. 智能穿戴在运动鞋服中的前景？', '意图识别为"技术趋势研判"\n调用技术趋势工作流\n输出含技术评估、壁垒分析'],
        ['进入壁垒', '1. 进入运动鞋服行业有哪些壁垒？\n2. 现在进入难吗？\n3. 行业护城河是什么？\n4. 投资运动鞋服有什么风险？', '意图识别为"进入壁垒分析"\n调用进入壁垒工作流\n输出含壁垒评估、投资建议']
    ]

    for row_idx, row_data in enumerate(test_data):
        for col_idx, cell_text in enumerate(row_data):
            table_test.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第九部分：提交材料清单 ==========
    h9 = doc.add_paragraph()
    h9.add_run('第九部分：复赛提交材料清单').bold = True
    h9.runs[0].font.size = Pt(16)
    set_cell_shading_para(h9, 'FCE4D6')

    table_submit = doc.add_table(rows=4, cols=3)
    table_submit.style = 'Table Grid'

    headers_submit = ['材料', '格式', '说明']
    for i, header in enumerate(headers_submit):
        cell = table_submit.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    submit_data = [
        ['行业研究报告', 'Word/PDF', '包含8个章节：行业定义、行业分类、PEST分析、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒\n注意保持战略投资顾问角色一致性'],
        ['AI智能体访问链接', 'URL', '阿里云百炼Agent发布后生成的链接\n确保比赛期间可正常访问\n建议附上截图证明Agent正常运行'],
        ['技术说明文档', 'Word/PDF', '按照第七部分的模板填写\n包含Agent概述、知识库、工作流设计、节点配置、插件配置、意图分类、测试验证\n建议附上工作流截图和测试效果截图']
    ]

    for row_idx, row_data in enumerate(submit_data):
        for col_idx, cell_text in enumerate(row_data):
            table_submit.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 结尾 ==========
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 祝比赛顺利，取得好成绩！——')
    run.italic = True
    run.font.size = Pt(14)

    # ========== 保存 ==========
    output_dir = r'D:\panze（用户分身）\user\全国赛'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '阿里云百炼Agent构建实操指导手册_2026-05-03.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_updated_agent_guide()