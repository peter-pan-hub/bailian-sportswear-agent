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

def create_hybrid_agent_guide():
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
    run = subtitle2.add_run('（混合架构版：外Agent路由 + 主工作流调度 + 子工作流内嵌Agent调用插件）')
    run.font.size = Pt(12)
    run.italic = True
    doc.add_paragraph()

    # ========== 第一部分：混合架构概述 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：混合架构概述（必读）').bold = True
    h1.runs[0].font.size = Pt(16)
    set_cell_shading_para(h1, 'D9E2F3')

    doc.add_paragraph('本手册采用"外Agent + 主工作流 + 子工作流内嵌Agent"混合架构，核心设计理念如下：')

    arch_items = [
        '外Agent（总入口）：只负责意图分类+路由，不调用任何插件，不做任何分析',
        '主工作流（路由器）：接收Agent的意图分类结果，通过条件判断路由到对应子工作流',
        '子工作流（分析器）：每个场景维度一个独立工作流，需要插件的关键节点嵌入Agent',
        '内嵌Agent（插件执行器）：只在需要插件的节点出现，调用特定插件完成任务'
    ]
    for item in arch_items:
        p = doc.add_paragraph(item, style='List Bullet')

    doc.add_paragraph()

    # 完整的架构图
    p_arch = doc.add_paragraph()
    p_arch.add_run('【完整调用链路】').bold = True

    arch_text = (
        '用户提问\n'
        '    ↓\n'
        '┌─────────────────────────────────────────────────┐\n'
        '│  外Agent（总入口）                              │\n'
        '│    ├── 意图分类（LLM识别5种问题类型）           │\n'
        '│    ├── 不调用任何插件                           │\n'
        '│    ├── 不处理任何分析任务                       │\n'
        '│    └── 只负责路由到主工作流                     │\n'
        '└──────────────────┬──────────────────────────────┘\n'
        '                   ↓\n'
        '┌─────────────────────────────────────────────────┐\n'
        '│  主工作流（路由调度器）                         │\n'
        '│    开始 → 条件判断（匹配意图）→                 │\n'
        '│    ├── 意图1 → 调用【组件：市场规模分析】       │\n'
        '│    ├── 意图2 → 调用【组件：竞争格局分析】       │\n'
        '│    ├── 意图3 → 调用【组件：消费者洞察】         │\n'
        '│    ├── 意图4 → 调用【组件：技术趋势分析】       │\n'
        '│    └── 意图5 → 调用【组件：进入壁垒分析】       │\n'
        '└──────────────────┬──────────────────────────────┘\n'
        '                   ↓（5个子工作流并行）\n'
        '┌─────────────────────────────────────────────────┐\n'
        '│  子工作流1：市场规模分析（内嵌Agent）           │\n'
        '│    开始 → LLM(需求分析) → 知识检索 →           │\n'
        '│    【内嵌Agent → 调用代码解释器 → CAGR计算】    │\n'
        '│    → LLM(答案生成) → 结束                       │\n'
        '├─────────────────────────────────────────────────┤\n'
        '│  子工作流2：竞争格局分析（内嵌Agent）           │\n'
        '│    开始 → LLM(品牌识别) → 知识检索 →           │\n'
        '│    【内嵌Agent → 调用代码解释器 → 梯队划分】    │\n'
        '│    → LLM(结果输出) → 结束                       │\n'
        '├─────────────────────────────────────────────────┤\n'
        '│  子工作流3：消费者洞察（纯节点，无内嵌Agent）    │\n'
        '│    开始 → LLM → 知识检索 → LLM生成画像 → 结束  │\n'
        '├─────────────────────────────────────────────────┤\n'
        '│  子工作流4：技术趋势分析（内嵌Agent）           │\n'
        '│    开始 → LLM(技术分类) → 知识检索 →           │\n'
        '│    【内嵌Agent → 调用搜索增强 → 最新动态】      │\n'
        '│    → LLM(趋势报告) → 结束                       │\n'
        '├─────────────────────────────────────────────────┤\n'
        '│  子工作流5：进入壁垒分析（纯节点，无内嵌Agent）  │\n'
        '│    开始 → LLM → 知识检索 → LLM → 结束          │\n'
        '└──────────────────┬──────────────────────────────┘\n'
        '                   ↓\n'
        '    外Agent整合所有子工作流结果 → 返回用户'
    )
    p_arch_text = doc.add_paragraph()
    p_arch_text.add_run(arch_text).font.size = Pt(9)

    doc.add_paragraph()

    # 为什么要用这种架构
    p_why = doc.add_paragraph()
    p_why.add_run('【为什么用这种架构？】').bold = True

    why_items = [
        '工作流内无法直接使用插件（如计算器、代码解释器、搜索增强等）',
        '但Agent里可以使用所有插件。因此：在需要插件的地方嵌入Agent',
        '外Agent不做分析 → 避免Agent跟工作流抢任务，Agent只做路由',
        '主工作流做路由 → 子工作流可以独立复用，架构清晰可扩展'
    ]
    for item in why_items:
        p = doc.add_paragraph(item, style='List Bullet')

    doc.add_paragraph()

    # ========== 第二部分：阿里云百炼操作全流程 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：阿里云百炼操作全流程（创建顺序）').bold = True
    h2.runs[0].font.size = Pt(16)
    set_cell_shading_para(h2, 'E2EFDA')

    doc.add_paragraph('按以下顺序创建，先创建子工作流再创建主工作流，最后创建外Agent：')

    table_steps = doc.add_table(rows=16, cols=3)
    table_steps.style = 'Table Grid'

    headers_steps = ['步骤', '操作内容', '详细说明']
    for i, header in enumerate(headers_steps):
        cell = table_steps.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    steps_data = [
        ['1\n登录平台', '访问阿里云百炼', '打开浏览器 → 访问 https://bailian.console.aliyun.com\n使用阿里云账号登录\n新用户有免费额度，足够比赛使用'],
        ['2\n创建知识库', '左侧菜单 → 知识库 → 创建知识库', '名称：运动鞋服行业研究报告\n描述：包含运动鞋服行业市场规模、竞争格局、消费者洞察等数据\n上传你的行业研究报告PDF文件\n等待自动切片处理（约1-3分钟）'],
        ['3\n创建子工作流1\n（市场规模）', '左侧菜单 → 工作流 → 创建工作流', '工作流名称：市场规模分析\n触发方式：手动触发（由主工作流调用）\n\n节点配置（详见第三部分）：\n开始 → LLM(需求分析) → 知识检索 → 内嵌Agent(代码解释器) → LLM(答案生成) → 结束\n\n创建后 → 发布为组件'],
        ['4\n创建子工作流2\n（竞争格局）', '重复步骤3', '工作流名称：竞争格局分析\n\n节点配置：\n开始 → LLM(品牌识别) → 知识检索 → 内嵌Agent(代码解释器) → LLM(结果输出) → 结束\n\n创建后 → 发布为组件'],
        ['5\n创建子工作流3\n（消费者洞察）', '重复步骤3', '工作流名称：消费者洞察\n\n节点配置（纯节点，无内嵌Agent）：\n开始 → LLM(人群识别) → 知识检索 → LLM(画像生成) → 结束\n\n创建后 → 发布为组件'],
        ['6\n创建子工作流4\n（技术趋势）', '重复步骤3', '工作流名称：技术趋势分析\n\n节点配置：\n开始 → LLM(技术分类) → 知识检索 → 内嵌Agent(搜索增强) → LLM(趋势报告) → 结束\n\n创建后 → 发布为组件'],
        ['7\n创建子工作流5\n（进入壁垒）', '重复步骤3', '工作流名称：进入壁垒分析\n\n节点配置（纯节点，无内嵌Agent）：\n开始 → LLM(五力分析) → 知识检索 → LLM(投资建议) → 结束\n\n创建后 → 发布为组件'],
        ['8\n创建主工作流\n（路由调度）', '左侧菜单 → 工作流 → 创建工作流', '工作流名称：主工作流-行业分析路由\n\n节点配置：\n【开始节点】接收外Agent传入的 intent_type\n【条件判断节点】匹配5个意图\n【组件节点×5】引用发布的子工作流组件\n【结束节点】返回结果\n\n创建后 → 发布为组件'],
        ['9\n创建外Agent', '左侧菜单 → 智能体 → 创建智能体应用', '应用名称：运动鞋服行业战略投资顾问\n选择模型：通义千问-max\n\n注意：这个Agent只做路由，不调用任何插件'],
        ['10\n配置外Agent\n提示词', 'Agent配置页 → 系统提示词', '见第四部分的系统提示词模板'],
        ['11\n关联主工作流\n到外Agent', 'Agent配置 → 工作流', '点击"关联工作流" → 选择"主工作流-行业分析路由"\n配置输入变量映射：\n  - user_question → 传入主工作流\n\nAgent将自动路由用户问题到主工作流'],
        ['12\n配置意图分类', 'Agent配置 → 意图管理', '见第五部分的意图分类配置表\n输入变量：user_question\n训练样本：每个意图10-20条\n映射动作：触发主工作流'],
        ['13\n测试Agent', 'Agent配置页 → 预览', '测试5个意图是否能正确路由\n检查每个回复是否完整\n确保内嵌Agent能正确调用插件'],
        ['14\n发布主工作流\n+各子工作流', '每个工作流 → 发布', '先发布5个子工作流为组件\n再发布主工作流为组件\n更新外Agent中的工作流关联'],
        ['15\n发布Agent', '点击"发布"按钮', '确认所有配置无误后点击"发布"\n生成Agent访问链接\n复制链接保存用于比赛提交']
    ]

    for row_idx, row_data in enumerate(steps_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_steps.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第三部分：节点配置详解（新增主工作流+5子工作流） ==========
    h3 = doc.add_paragraph()
    h3.add_run('第三部分：主工作流 + 5个子工作流节点配置详解').bold = True
    h3.runs[0].font.size = Pt(16)
    set_cell_shading_para(h3, 'FFF2CC')

    doc.add_paragraph('所有工作流均在阿里云百炼工作流编辑器中配置。配置完成后发布为组件。')

    # ===== 先配置主工作流 =====
    h_main = doc.add_paragraph()
    h_main.add_run('【主工作流】路由调度器（外Agent → 主工作流 → 子工作流）').bold = True
    h_main.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_main, 'D9E2F3')

    doc.add_paragraph('主工作流是连接外Agent和各子工作流的桥梁，负责根据意图分类结果路由到对应的子工作流组件。')

    table_main = doc.add_table(rows=5, cols=3)
    table_main.style = 'Table Grid'

    headers_main = ['节点', '配置参数', '详细说明']
    for i, header in enumerate(headers_main):
        cell = table_main.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    main_data = [
        ['开始节点', '输入变量：\nintent_type（字符串）\nuser_question（字符串）', '接收外Agent传入的意图分类结果和用户原始问题\nintent_type 取值：market_size / competition / consumer / technology / barrier'],
        ['条件判断节点', '匹配字段：intent_type\n匹配规则：精确匹配', '5个分支：\n  分支1：intent_type == "market_size" → 组件节点1\n  分支2：intent_type == "competition" → 组件节点2\n  分支3：intent_type == "consumer" → 组件节点3\n  分支4：intent_type == "technology" → 组件节点4\n  分支5：intent_type == "barrier" → 组件节点5\n  默认：返回 "无法识别的分析类型"'],
        ['组件节点×5', '引用组件：对应子工作流\n输入映射：传入 user_question\n输出映射：接收 sub_workflow_result', '组件节点1 → 市场规模分析\n组件节点2 → 竞争格局分析\n组件节点3 → 消费者洞察\n组件节点4 → 技术趋势分析\n组件节点5 → 进入壁垒分析'],
        ['结束节点', '输出变量：\nfinal_result（字符串）', '将子工作流返回的结果传递给外Agent']
    ]

    for row_idx, row_data in enumerate(main_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_main.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 子工作流1：市场规模分析（内嵌Agent） =====
    h_wf1 = doc.add_paragraph()
    h_wf1.add_run('【子工作流1】市场规模分析（内嵌Agent → 调用代码解释器）').bold = True
    h_wf1.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf1, 'E2EFDA')

    table_wf1 = doc.add_table(rows=7, cols=3)
    table_wf1.style = 'Table Grid'

    headers_wf = ['节点', '配置参数', '提示词/代码']
    for i, header in enumerate(headers_wf):
        cell = table_wf1.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    wf1_data = [
        ['LLM节点\n（需求分析）', '模型：通义千问-max\n温度：0.3', '请从用户问题中提取以下要素，以JSON格式输出：\n{\n  "time_range": "时间范围（如2024-2029）",\n  "category": "品类范围（如整体/跑鞋/运动服装）",\n  "region": "地理范围（如中国/全球）",\n  "metric": "指标类型（如市场规模/增速/份额）"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n召回阈值：0.7', '检索关键词：\n- 市场规模\n- 行业规模\n- 增速\n- CAGR\n- 销售额\n- 预测'],
        ['内嵌Agent节点\n（数据分析）\n← 核心创新', '内嵌Agent名称：市场规模计算助手\n\n绑定插件（必须勾选）：\n  ✅ 代码解释器插件\n  ✅ 计算器插件\n\n不绑定其他插件\n\n模型：通义千问-max\n温度：0.3\n最大回复：1500字', '【内嵌Agent系统提示词】\n\n你是一个【市场规模计算助手】，只专注于数据分析和计算任务。\n\n## 可用工具\n- 代码解释器：用于Python代码执行、CAGR计算、趋势预测\n- 计算器：用于简单的数值计算\n\n## 任务说明\n基于输入的市场规模数据：\n1. 使用代码解释器计算CAGR复合增长率\n2. 使用代码解释器做线性回归趋势预测\n3. 输出结构化计算结果\n\n## 输出格式\n{\n  "cagr": "CAGR值（百分比）",\n  "trend_equation": "趋势方程",\n  "prediction": "未来预测值",\n  "data_summary": "数据摘要"\n}\n\n## 注意\n- 只做数据计算，不要回答行业分析问题\n- 使用代码解释器输出准确数字\n- 如果数据不足，说明缺少哪些数据'],
        ['LLM节点\n（答案生成）', '模型：通义千问-max\n温度：0.4\n最大回复：2000字', '你是一位战略投资顾问，请基于以下数据生成市场规模分析报告：\n\n需求分析：{requirement_analysis}\n检索数据：{retrieved_data}\n计算结果：{agent_calculation}\n\n输出格式：\n1.【核心结论】市场规模现状与未来预测\n2.【历史数据】过去5年关键数据\n3.【增速分析】CAGR增长率分析\n4.【驱动因素】增长驱动力\n5.【风险提示】潜在风险\n6.【投资建议】基于市场规模的战略建议'],
        ['结束节点', '——', '返回 workflow_result 给主工作流']
    ]

    for row_idx, row_data in enumerate(wf1_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf1.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 子工作流2：竞争格局分析（内嵌Agent） =====
    h_wf2 = doc.add_paragraph()
    h_wf2.add_run('【子工作流2】竞争格局分析（内嵌Agent → 调用代码解释器）').bold = True
    h_wf2.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf2, 'D9E2F3')

    table_wf2 = doc.add_table(rows=7, cols=3)
    table_wf2.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf2.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    wf2_data = [
        ['LLM节点\n（品牌识别）', '模型：通义千问-max\n温度：0.3', '请从用户问题中识别涉及的品牌和竞争分析需求，以JSON输出：\n{\n  "brands": ["品牌1", "品牌2"],\n  "analysis_type": "竞争格局/市场份额/品牌对比/梯队划分",\n  "focus": "整体行业/特定品牌/细分品类"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：15\n召回阈值：0.65', '检索关键词：\n- 品牌\n- 市场份额\n- 竞争格局\n- 梯队\n- 李宁 安踏 特步 FILA\n- 头部品牌 腰部品牌'],
        ['内嵌Agent节点\n（梯队划分）\n← 核心创新', '内嵌Agent名称：竞争格局计算助手\n\n绑定插件（必须勾选）：\n  ✅ 代码解释器插件\n  ✅ 计算器插件\n\n不绑定其他插件\n\n模型：通义千问-max\n温度：0.3', '【内嵌Agent系统提示词】\n\n你是一个【竞争格局计算助手】，专注于品牌梯队划分和市场份额计算。\n\n## 可用工具\n- 代码解释器：用于Python执行品牌数据聚类、梯队划分\n- 计算器：用于市场份额占比计算\n\n## 任务说明\n基于品牌市场份额数据：\n1. 使用代码解释器按市场份额排序\n2. 划分品牌梯队（第一/第二/第三梯队）\n3. 计算市场份额占比\n\n## 代码示例（参考）\n```python\nbrands = [{"name":"安踏","share":16.5},"name":"李宁","share":8.2}]\nsorted_brands = sorted(brands, key=lambda x: x["share"], reverse=True)\ntiers = {"第一梯队(>10%)": [], "第二梯队(5-10%)": [], "第三梯队(<5%)": []}\nfor b in sorted_brands:\n    if b["share"] > 10:\n        tiers["第一梯队(>10%)"].append(b["name"])\n    elif b["share"] > 5:\n        tiers["第二梯队(5-10%)"].append(b["name"])\n    else:\n        tiers["第三梯队(<5%)"].append(b["name"])\nprint(tiers)\n```\n\n## 输出格式\n{\n  "tiers": {"梯队名": ["品牌列表"]},\n  "market_share_summary": "各品牌市场份额摘要",\n  "herfindahl_index": "行业集中度HHI指数（如可计算）"\n}'],
        ['LLM节点\n（结果输出）', '模型：通义千问-max\n温度：0.4', '基于梯队划分数据和竞争分析结果，生成竞争格局报告：\n\n梯队数据：{tier_data}\n分析数据：{analysis_data}\n\n输出格式：\n1.【核心结论】竞争格局总览\n2.【品牌梯队】各梯队品牌列表及特征\n3.【竞争优势】各品牌核心竞争力\n4.【趋势研判】竞争格局演变方向\n5.【投资建议】基于竞争格局的投资策略'],
        ['结束节点', '——', '返回 workflow_result 给主工作流']
    ]

    for row_idx, row_data in enumerate(wf2_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf2.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 子工作流3：消费者洞察（纯节点） =====
    h_wf3 = doc.add_paragraph()
    h_wf3.add_run('【子工作流3】消费者洞察（纯节点，无需内嵌Agent）').bold = True
    h_wf3.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf3, 'FFF2CC')

    doc.add_paragraph('✅ 消费者洞察不需要调用插件，LLM+知识检索即可完成，因此无内嵌Agent。')

    table_wf3 = doc.add_table(rows=6, cols=3)
    table_wf3.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf3.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    wf3_data = [
        ['LLM节点\n（人群识别）', '模型：通义千问-max\n温度：0.3', '请从用户问题中提取消费者洞察需求，以JSON输出：\n{\n  "target_group": "目标人群（如Z世代/女性/运动爱好者）",\n  "focus": "消费偏好/购买决策/品牌认知/使用场景",\n  "depth": "基础画像/深度洞察/行为分析"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：12\n召回阈值：0.7', '检索关键词：\n- 消费者\n- 用户画像\n- Z世代\n- 女性运动\n- 消费偏好\n- 购买决策\n- 消费趋势'],
        ['LLM节点\n（画像生成）', '模型：通义千问-max\n温度：0.5\n最大回复：2000字', '基于以下数据生成消费者画像分析：\n\n人群识别：{group_identification}\n检索数据：{retrieved_data}\n\n输出格式：\n1.【核心结论】目标人群总览\n2.【人口特征】年龄、性别、地域分布\n3.【消费偏好】品牌偏好、价格区间、购买渠道\n4.【决策因素】影响购买的关键因素\n5.【行为特征】购买频率、使用场景、社交影响\n6.【趋势洞察】消费趋势变化'],
        ['结束节点', '——', '返回 workflow_result 给主工作流']
    ]

    for row_idx, row_data in enumerate(wf3_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf3.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 子工作流4：技术趋势分析（内嵌Agent） =====
    h_wf4 = doc.add_paragraph()
    h_wf4.add_run('【子工作流4】技术趋势分析（内嵌Agent → 调用搜索增强）').bold = True
    h_wf4.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf4, 'E2EFDA')

    table_wf4 = doc.add_table(rows=7, cols=3)
    table_wf4.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf4.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    wf4_data = [
        ['LLM节点\n（技术分类）', '模型：通义千问-max\n温度：0.3', '请从用户问题中提取技术趋势分析需求，以JSON输出：\n{\n  "technology_area": "技术领域（材料/智能穿戴/制造工艺/环保技术）",\n  "focus": "发展趋势/技术壁垒/应用现状/未来前景",\n  "time_horizon": "短期(1-2年)/中期(3-5年)/长期(5年以上)"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：10\n召回阈值：0.7', '检索关键词：\n- 技术\n- 材料\n- 碳板\n- 环保\n- 智能\n- 专利\n- 研发'],
        ['内嵌Agent节点\n（搜索增强）\n← 核心创新', '内嵌Agent名称：技术趋势搜索助手\n\n绑定插件（必须勾选）：\n  ✅ 搜索增强插件（必选，用来搜索最新技术动态）\n  ✅ 代码解释器插件\n\n不绑定其他插件\n\n模型：通义千问-max\n温度：0.4\n最大回复：2000字', '【内嵌Agent系统提示词】\n\n你是一个【技术趋势搜索助手】，专注于搜索最新的行业技术动态。\n\n## 可用工具\n- 搜索增强插件：用于搜索互联网上的最新技术新闻、专利信息、研究论文\n- 代码解释器：用于数据分析\n\n## 任务说明\n基于输入的技术分类信息：\n1. 使用搜索增强插件搜索以下内容：\n   - 运动鞋服行业最新技术突破\n   - 相关领域专利动态\n   - 新材料应用案例\n   - 智能穿戴技术进展\n2. 整理搜索结果\n3. 标注信息来源\n\n## 输出格式\n{\n  "latest_developments": [{"technology": "技术名称", "description": "描述", "source": "来源"}],\n  "patent_news": "专利动态摘要",\n  "application_cases": "应用案例",\n  "search_timestamp": "搜索时间"\n}\n\n## 注意\n- 确保搜索到的最新信息是2024-2026年的\n- 标注每个信息的来源链接\n- 如果搜索不到相关信息，需明确说明'],
        ['LLM节点\n（趋势报告）', '模型：通义千问-max\n温度：0.4\n最大回复：2500字', '基于以下数据生成技术趋势报告：\n\n技术分类：{technology_classification}\n知识库数据：{retrieved_data}\n最新动态：{agent_search_results}\n\n输出格式：\n1.【核心结论】技术发展总览\n2.【关键技术】各项技术现状分析\n3.【发展趋势】技术演进路线图\n4.【技术壁垒】现有技术壁垒\n5.【应用前景】商业化前景\n6.【投资建议】基于技术趋势的投资策略'],
        ['结束节点', '——', '返回 workflow_result 给主工作流']
    ]

    for row_idx, row_data in enumerate(wf4_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf4.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ===== 子工作流5：进入壁垒分析（纯节点） =====
    h_wf5 = doc.add_paragraph()
    h_wf5.add_run('【子工作流5】进入壁垒分析（纯节点，无需内嵌Agent）').bold = True
    h_wf5.runs[0].font.size = Pt(14)
    set_cell_shading_para(h_wf5, 'FCE4D6')

    doc.add_paragraph('✅ 进入壁垒分析不需要调用插件，LLM+知识检索即可完成，因此无内嵌Agent。')

    table_wf5 = doc.add_table(rows=6, cols=3)
    table_wf5.style = 'Table Grid'

    for i, header in enumerate(headers_wf):
        cell = table_wf5.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    wf5_data = [
        ['LLM节点\n（五力分析）', '模型：通义千问-max\n温度：0.3', '请从用户问题中提取进入壁垒分析需求，以JSON输出：\n{\n  "barrier_type": "所有壁垒/特定壁垒（资金/技术/品牌/渠道/政策）",\n  "focus": "进入难度/风险因素/成功关键/投资机会",\n  "perspective": "新进入者/现有竞争者/投资者"\n}'],
        ['知识检索节点', '知识库：运动鞋服行业研究报告\n检索类型：向量检索+关键词\nTop-K：12\n召回阈值：0.7', '检索关键词：\n- 进入壁垒\n- 行业壁垒\n- 门槛\n- 护城河\n- 竞争壁垒\n- 入场成本\n- 新进入者'],
        ['LLM节点\n（投资建议）', '模型：通义千问-max\n温度：0.4\n最大回复：2000字', '基于以下数据生成进入壁垒分析报告：\n\n五力分析需求：{five_forces_analysis}\n检索数据：{retrieved_data}\n\n分析框架（波特五力）：\n1. 供应商议价能力\n2. 购买者议价能力\n3. 新进入者威胁\n4. 替代品威胁\n5. 行业内部竞争\n\n输出格式：\n1.【核心结论】进入壁垒总体评估\n2.【五力分析】每个维度的详细分析\n3.【壁垒量化】各壁垒的重要程度评估\n4.【机会识别】可能的突破点\n5.【风险提示】投资风险\n6.【投资建议】战略进入建议'],
        ['结束节点', '——', '返回 workflow_result 给主工作流']
    ]

    for row_idx, row_data in enumerate(wf5_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_wf5.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第四部分：外Agent配置 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第四部分：外Agent配置详解').bold = True
    h4.runs[0].font.size = Pt(16)
    set_cell_shading_para(h4, 'D9E2F3')

    doc.add_paragraph('外Agent是整个系统的总入口，但它的角色是"路由器"而非"分析员"。')

    p_agent_role = doc.add_paragraph()
    p_agent_role.add_run('【外Agent的核心原则】').bold = True

    agent_rules = [
        '❌ 不调用任何插件 — 因为所有插件能力都在内嵌Agent中',
        '❌ 不直接回答问题 — 所有分析任务交给工作流处理',
        '✅ 只做意图分类 — 判断用户问的是哪个维度',
        '✅ 只做路由 — 将用户问题传给主工作流处理',
        '✅ 只做结果整合 — 把工作流返回的结果格式化输出给用户'
    ]
    for rule in agent_rules:
        doc.add_paragraph(rule, style='List Bullet')

    doc.add_paragraph()

    # 系统提示词
    p_prompt = doc.add_paragraph()
    p_prompt.add_run('【外Agent系统提示词】').bold = True

    system_prompt_text = (
        '你是运动鞋服行业战略投资顾问系统的【总调度员】。\n\n'
        '## 你的角色\n'
        '- 你是一个智能路由系统，不是行业分析师\n'
        '- 你本身不具备行业分析能力\n'
        '- 你的工作是识别用户需求，然后将任务分配给专业分析模块\n\n'
        '## 工作流程\n'
        '1. 当用户提问时，立即判断问题属于哪个分析维度\n'
        '2. 将问题传给主工作流处理\n'
        '3. 工作流返回结果后，直接呈现给用户\n'
        '4. 不要尝试自己回答问题\n\n'
        '## 5个分析维度\n'
        '1. 市场规模分析 — 涉及行业规模、增速、预测等问题\n'
        '2. 竞争格局评估 — 涉及品牌对比、市场份额、梯队划分等问题\n'
        '3. 消费者洞察 — 涉及用户画像、消费偏好、购买行为等问题\n'
        '4. 技术趋势研判 — 涉及技术发展、专利、新材料等问题\n'
        '5. 进入壁垒分析 — 涉及行业门槛、五力分析、投资风险等问题\n\n'
        '## 输出格式\n'
        '直接呈现工作流返回的结构化分析报告，不做额外修饰。'
    )
    p_prompt_text = doc.add_paragraph()
    p_prompt_text.add_run(system_prompt_text).font.size = Pt(10)

    doc.add_paragraph()

    # 插件配置
    p_plugins = doc.add_paragraph()
    p_plugins.add_run('【外Agent插件配置】— 全部关闭').bold = True

    table_plugins = doc.add_table(rows=6, cols=3)
    table_plugins.style = 'Table Grid'

    headers_plugin = ['插件', '状态', '说明']
    for i, header in enumerate(headers_plugin):
        cell = table_plugins.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    plugin_data = [
        ['知识库检索插件', '❌ 关闭', '外Agent不检索知识库，交给工作流处理'],
        ['计算器插件', '❌ 关闭', '外Agent不做计算，交给内嵌Agent处理'],
        ['代码解释器插件', '❌ 关闭', '外Agent不执行代码，交给内嵌Agent处理'],
        ['搜索增强插件', '❌ 关闭', '外Agent不搜索，交给内嵌Agent处理'],
        ['日期时间插件', '❌ 关闭', '不需要']
    ]

    for row_idx, row_data in enumerate(plugin_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_plugins.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第五部分：意图分类配置 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第五部分：意图分类配置').bold = True
    h5.runs[0].font.size = Pt(16)
    set_cell_shading_para(h5, 'FFF2CC')

    doc.add_paragraph('在外Agent中配置意图分类，用于自动识别用户问题属于哪个分析维度：')

    doc.add_paragraph('配置位置：Agent配置 → 意图管理')

    intent_config_items = [
        '输入变量：user_question（文本类型，接收用户输入）',
        '输出变量：intent_type（文本类型，传递到主工作流）',
        '匹配逻辑：LLM语义理解（非关键词匹配）'
    ]
    for item in intent_config_items:
        doc.add_paragraph(item, style='List Bullet')

    doc.add_paragraph()

    table_intent = doc.add_table(rows=6, cols=4)
    table_intent.style = 'Table Grid'

    headers_intent = ['意图名称', '意图描述', '训练样本（各10-20条）', '映射动作']
    for i, header in enumerate(headers_intent):
        cell = table_intent.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    intent_data = [
        ['market_size\n市场规模分析', '用户询问行业\n规模、增速、\n预测等问题', '"运动鞋服市场规模多大？"\n"未来五年增速预测是多少？"\n"2024年行业销售额是多少？"\n"运动鞋服市场增长趋势如何？"\n"行业CAGR是多少？"\n"中国运动鞋服市场空间有多大？"\n"2025年预计行业规模？"\n"过去三年市场增速如何？"\n"跑步鞋细分市场规模？"\n"运动服装市场占比？"', '触发主工作流\nintent_type =\n"market_size"'],
        ['competition\n竞争格局评估', '用户询问品牌\n对比、市场份\n额、梯队等问题', '"李宁和安踏谁的市场份额更大？"\n"运动鞋服品牌梯队是怎样的？"\n"FILA在中国市场表现如何？"\n"特步的竞争优势是什么？"\n"行业竞争格局如何？"\n"安踏为什么能领先？"\n"国产品牌和外资品牌对比？"\n"运动鞋服行业集中度？"\n"哪些品牌在增长最快？"\n"头部品牌的市场策略？"', '触发主工作流\nintent_type =\n"competition"'],
        ['consumer\n消费者洞察', '用户询问消费\n人群、偏好、\n画像等问题', '"运动鞋服的主要消费人群是谁？"\n"Z世代喜欢什么样的运动鞋服？"\n"女性运动者的需求有哪些？"\n"消费者购买决策因素是什么？"\n"用户画像是什么样的？"\n"年轻人买运动鞋看重什么？"\n"中高端消费者偏好？"\n"运动鞋服的消费趋势？"\n"不同年龄段消费差异？"\n"线上和线下购买比例？"', '触发主工作流\nintent_type =\n"consumer"'],
        ['technology\n技术趋势研判', '用户询问技术\n发展、新材料\n、创新等问题', '"运动鞋服有哪些新技术？"\n"碳板技术的发展趋势是什么？"\n"环保材料在运动鞋服中的应用？"\n"智能穿戴在运动鞋服中的前景？"\n"行业技术壁垒有哪些？"\n"运动鞋中底技术对比？"\n"3D打印在运动鞋中的应用？"\n"可持续材料发展趋势？"\n"运动服装面料技术创新？"\n"哪些技术正在改变行业？"', '触发主工作流\nintent_type =\n"technology"'],
        ['barrier\n进入壁垒分析', '用户询问行业\n门槛、风险、\n投资等问题', '"进入运动鞋服行业有哪些壁垒？"\n"新品牌进入运动鞋服市场难吗？"\n"运动鞋服行业的护城河是什么？"\n"投资运动鞋服行业有什么风险？"\n"行业进入门槛高吗？"\n"现在开运动品牌店还有机会吗？"\n"运动鞋服行业的盈利模式？"\n"供应链壁垒有哪些？"\n"品牌建设需要多少投入？"\n"电商渠道的进入门槛？"', '触发主工作流\nintent_type =\n"barrier"']
    ]

    for row_idx, row_data in enumerate(intent_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_intent.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第六部分：内嵌Agent配置汇总 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第六部分：内嵌Agent配置汇总（核心创新点）').bold = True
    h6.runs[0].font.size = Pt(16)
    set_cell_shading_para(h6, 'E2EFDA')

    doc.add_paragraph('以下是3个内嵌Agent的配置一览表，配置时直接参考：')

    table_agent = doc.add_table(rows=4, cols=5)
    table_agent.style = 'Table Grid'

    headers_agent = ['属性', 'Agent1：市场规模计算', 'Agent2：竞争格局计算', 'Agent3：技术趋势搜索']
    for i, header in enumerate(headers_agent):
        cell = table_agent.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    agent_config_data = [
        ['所属工作流', '子工作流1：市场规模分析', '子工作流2：竞争格局分析', '子工作流4：技术趋势分析'],
        ['绑定的插件', '✅ 代码解释器\n✅ 计算器', '✅ 代码解释器\n✅ 计算器', '✅ 搜索增强\n✅ 代码解释器'],
        ['核心任务', 'CAGR计算、趋势预测\n输出结构化数据', '品牌排序、梯队划分\n输出梯队表', '搜索最新技术动态\n输出最新信息摘要']
    ]

    for row_idx, row_data in enumerate(agent_config_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_agent.rows[row_idx + 1].cells[col_idx]
            cell.text = cell_text
            cell.paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # ========== 第七部分：变量传递说明 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第七部分：变量传递链路说明（重要！）').bold = True
    h7.runs[0].font.size = Pt(16)
    set_cell_shading_para(h7, 'FFF2CC')

    doc.add_paragraph('正确的变量传递是系统正常工作的关键。以下是完整的变量传递链路：')

    var_text = (
        '链路1：外Agent → 主工作流\n'
        '  外Agent输出：intent_type（如 "market_size"）\n'
        '  主工作流输入：intent_type\n'
        '  作用：主工作流根据intent_type路由到对应子工作流\n\n'
        '链路2：主工作流 → 子工作流\n'
        '  主工作流传入：user_question（用户原始问题）\n'
        '  子工作流输入：user_question\n'
        '  作用：子工作流里的LLM节点根据问题进行分析\n\n'
        '链路3：子工作流内节点传递\n'
        '  LLM(需求分析) → 输出 requirement_analysis\n'
        '  知识检索 → 输出 retrieved_data\n'
        '  内嵌Agent → 输出 agent_calculation（或 agent_search_results）\n'
        '  LLM(答案生成) → 使用以上3个变量生成最终报告\n'
        '  结束节点 → 输出 worklow_result\n\n'
        '链路4：子工作流 → 主工作流 → 外Agent\n'
        '  子工作流输出：workflow_result\n'
        '  主工作流传回：final_result\n'
        '  外Agent展示：直接呈现 final_result 给用户'
    )
    p_var = doc.add_paragraph()
    p_var.add_run(var_text).font.size = Pt(10)

    doc.add_paragraph()

    # ========== 第八部分：测试与验证 ==========
    h8 = doc.add_paragraph()
    h8.add_run('第八部分：测试与验证').bold = True
    h8.runs[0].font.size = Pt(16)
    set_cell_shading_para(h8, 'FCE4D6')

    table_test = doc.add_table(rows=6, cols=4)
    table_test.style = 'Table Grid'

    headers_test = ['测试维度', '测试问题', '预期结果', '验证要点']
    for i, header in enumerate(headers_test):
        cell = table_test.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    test_data = [
        ['市场规模', '"运动鞋服2024年市场规模多少？"', '触发意图分类 → 路由到主工作流 → 调用子工作流1 → 内嵌Agent计算CAGR → 返回结构化报告', '✅ 意图识别为market_size\n✅ 内嵌Agent调用了代码解释器\n✅ 报告包含CAGR和趋势预测\n✅ 数据来源标注'],
        ['竞争格局', '"安踏和李宁谁更强？"', '触发意图分类 → 路由到主工作流 → 调用子工作流2 → 内嵌Agent做梯队划分 → 返回品牌对比报告', '✅ 意图识别为competition\n✅ 内嵌Agent执行了Python排序\n✅ 报告包含梯队划分表\n✅ 有市场份额数据支撑'],
        ['消费者洞察', '"现在年轻人喜欢什么样的运动鞋？"', '触发意图分类 → 路由到主工作流 → 调用子工作流3 → LLM直接生成画像（无内嵌Agent）', '✅ 意图识别为consumer\n✅ 工作流3正确处理（无需插件）\n✅ 报告包含用户画像\n✅ 有数据支撑'],
        ['技术趋势', '"运动鞋碳板技术发展如何？"', '触发意图分类 → 路由到主工作流 → 调用子工作流4 → 内嵌Agent搜索最新动态 → 返回技术报告', '✅ 意图识别为technology\n✅ 内嵌Agent调用了搜索增强\n✅ 报告包含最新动态\n✅ 搜索信息有来源标注'],
        ['进入壁垒', '"现在进入运动鞋服行业难吗？"', '触发意图分类 → 路由到主工作流 → 调用子工作流5 → LLM直接做五力分析（无内嵌Agent）', '✅ 意图识别为barrier\n✅ 工作流5正确处理（无需插件）\n✅ 报告包含五力分析\n✅ 有风险提示']
    ]

    for row_idx, row_data in enumerate(test_data):
        for col_idx, cell_text in enumerate(row_data):
            table_test.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第九部分：复赛提交材料清单 ==========
    h9 = doc.add_paragraph()
    h9.add_run('第九部分：复赛提交材料清单').bold = True
    h9.runs[0].font.size = Pt(16)
    set_cell_shading_para(h9, 'D9E2F3')

    table_submit = doc.add_table(rows=4, cols=3)
    table_submit.style = 'Table Grid'

    headers_submit = ['材料', '格式', '说明']
    for i, header in enumerate(headers_submit):
        cell = table_submit.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    submit_data = [
        ['行业研究报告', 'Word/PDF', '包含8个章节：行业定义、行业分类、PEST分析、市场规模、竞争格局、消费者洞察、技术趋势、进入壁垒\n保持战略投资顾问角色一致性'],
        ['AI智能体访问链接', 'URL', '阿里云百炼Agent发布后生成的链接\n确保比赛期间可正常访问\n建议附上截图证明Agent正常运行'],
        ['技术说明文档', 'Word/PDF', '按照第八部分的模板填写\n包含Agent概述、知识库、工作流设计（主+子）、内嵌Agent配置、变量传递链路、测试验证\n建议附上架构图和测试截图']
    ]

    for row_idx, row_data in enumerate(submit_data):
        for col_idx, cell_text in enumerate(row_data):
            table_submit.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 技术说明文档模板 ==========
    h_additional = doc.add_paragraph()
    h_additional.add_run('附录：技术说明文档编写模板').bold = True
    h_additional.runs[0].font.size = Pt(16)
    set_cell_shading_para(h_additional, 'E2EFDA')

    doc.add_paragraph('复赛需要提交技术说明文档，建议按以下模板填写：')

    table_template = doc.add_table(rows=10, cols=2)
    table_template.style = 'Table Grid'

    headers_template = ['章节', '内容要点']
    for i, header in enumerate(headers_template):
        cell = table_template.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    template_data = [
        ['1. 系统概述', '系统名称、定位（战略投资顾问）、适用行业（运动鞋服）、技术路线（阿里云百炼）'],
        ['2. 架构设计', '混合架构：外Agent路由 + 主工作流调度 + 子工作流内嵌Agent\n附架构图\n说明为什么选择这种架构（解决工作流无法直接使用插件的问题）'],
        ['3. 知识库构建', '数据来源、文档数量、切片策略、检索参数（向量检索+关键词混合，Top-K=10，召回阈值0.7）'],
        ['4. 外Agent配置', '系统提示词、意图分类配置（5个意图各10-20条训练样本）、插件配置（全部关闭）\n工作流关联配置'],
        ['5. 主工作流设计', '条件判断路由、5个组件节点引用、变量映射\n附工作流截图'],
        ['6. 子工作流设计（重点）', '5个子工作流的节点链\n重点说明3个内嵌Agent的位置、绑定的插件、系统提示词\n附每个工作流的截图'],
        ['7. 变量传递链路', '从外Agent到主工作流到子工作流到内嵌Agent的完整变量传递\n重点说明输入输出映射关系'],
        ['8. 测试验证', '5个维度的测试结果\n每个维度至少一个测试案例\n测试效果截图\n说明测试中遇到的问题及解决方案'],
        ['9. 创新点总结', '混合架构创新（工作流内嵌Agent解决插件问题）\n意图分类代替条件判断\n组件化设计']
    ]

    for row_idx, row_data in enumerate(template_data):
        for col_idx, cell_text in enumerate(row_data):
            table_template.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 结尾 ==========
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 祝比赛顺利，混合架构发挥最大作用！——')
    run.italic = True
    run.font.size = Pt(14)

    # ========== 保存 ==========
    output_dir = r'D:\panze（用户分身）\user\全国赛'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '阿里云百炼Agent构建_混合架构版_2026-05-07.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_hybrid_agent_guide()
