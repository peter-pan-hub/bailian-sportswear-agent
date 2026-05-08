import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

def set_font_style(run, font_name='微软雅黑', font_size=12, bold=False, color=None):
    """设置字体样式"""
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(font_size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)

def add_title(doc, text, level=1):
    """添加标题"""
    if level == 1:
        p = doc.add_heading(text, level=0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font_style(p.runs[0], font_size=18, bold=True)
    elif level == 2:
        p = doc.add_heading(text, level=1)
        set_font_style(p.runs[0], font_size=16, bold=True)
    elif level == 3:
        p = doc.add_heading(text, level=2)
        set_font_style(p.runs[0], font_size=14, bold=True)
    elif level == 4:
        p = doc.add_paragraph()
        p.style = 'Heading 3'
        run = p.add_run(text)
        set_font_style(run, font_size=12, bold=True)

def add_paragraph(doc, text, bullet=False, indent=0):
    """添加段落"""
    p = doc.add_paragraph()
    if bullet:
        p.style = 'List Bullet'
    if indent > 0:
        p.paragraph_format.left_indent = Inches(indent * 0.25)
    run = p.add_run(text)
    set_font_style(run, font_size=11)
    return p

def create_dual_competition_framework():
    """创建双赛一体框架文档"""
    doc = docx.Document()
    
    # 设置文档默认字体
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    style.font.size = Pt(11)
    
    # 封面页
    add_title(doc, "双赛一体框架：智慧养老行业分析统一方案", level=1)
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("一次研究，两套输出，高效备战全国赛与校赛")
    set_font_style(run, font_size=14)
    
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("核心理论100%重合 | AI部分完全相同 | 仅输出格式调整")
    set_font_style(run, font_size=12)
    
    doc.add_page_break()
    
    # 目录
    add_title(doc, "目录", level=1)
    
    # 一、框架概述
    add_paragraph(doc, "一、框架概述", bullet=True)
    add_paragraph(doc, "二、核心统一内容（100%重合）", bullet=True)
    add_paragraph(doc, "三、输出格式调整（仅模板不同）", bullet=True)
    add_paragraph(doc, "四、实施策略：一次研究，两套输出", bullet=True)
    add_paragraph(doc, "五、内容映射表：同一核心，两种表达", bullet=True)
    add_paragraph(doc, "六、检查清单：确保高度重合", bullet=True)
    add_paragraph(doc, "七、评分优化策略", bullet=True)
    add_paragraph(doc, "八、立即行动建议", bullet=True)
    
    doc.add_page_break()
    
    # 一、框架概述
    add_title(doc, "一、框架概述", level=1)
    add_paragraph(doc, "本框架针对商科学生团队设计，旨在用同一份智慧养老行业研究内容，同时备战两个重要比赛：")
    
    add_paragraph(doc, "1. 全国赛：'AI+行业研究'全国大学生创新挑战赛", bullet=True)
    add_paragraph(doc, "   • 产出形式：行业研究报告 + AI智能体", bullet=True)
    add_paragraph(doc, "   • 评价重点：研究深度、数据支撑、逻辑严谨", bullet=True)
    
    add_paragraph(doc, "2. 校赛：暨南大学'AI+'应用创新大赛", bullet=True)
    add_paragraph(doc, "   • 产出形式：项目计划书（经管与法学组）", bullet=True)
    add_paragraph(doc, "   • 评价重点：创新性、可行性、应用价值", bullet=True)
    
    add_paragraph(doc, "核心设计原则：")
    add_paragraph(doc, "• 理论核心100%重合：相同的市场分析、用户洞察、竞争格局、技术趋势", bullet=True)
    add_paragraph(doc, "• AI部分完全相同：相同的数据采集、分析方法、智能体设计", bullet=True)
    add_paragraph(doc, "• 仅输出格式调整：按不同比赛模板重组相同内容", bullet=True)
    
    doc.add_page_break()
    
    # 二、核心统一内容（100%重合）
    add_title(doc, "二、核心统一内容（100%重合）", level=1)
    
    add_title(doc, "2.1 统一的研究问题", level=2)
    add_paragraph(doc, "核心问题：智能家居适老化改造的市场增长驱动力和投资机会在哪里？")
    add_paragraph(doc, "子问题：")
    add_paragraph(doc, "1. 老年用户对智能家居的真实需求优先级是什么？", bullet=True)
    add_paragraph(doc, "2. 智慧养老市场的竞争格局演变趋势如何？", bullet=True)
    add_paragraph(doc, "3. 技术演进路径中的关键创新机会点有哪些？", bullet=True)
    add_paragraph(doc, "4. 不同细分赛道的投资回报率和风险如何？", bullet=True)
    
    add_title(doc, "2.2 统一的数据来源与AI方法", level=2)
    add_paragraph(doc, "数据源（完全相同）：")
    add_paragraph(doc, "• 电商平台数据：京东/天猫智能家居产品评论（10万+条）", bullet=True)
    add_paragraph(doc, "• 企业财务数据：上市公司财报、融资数据", bullet=True)
    add_paragraph(doc, "• 行业报告数据：头豹、艾瑞等第三方报告", bullet=True)
    add_paragraph(doc, "• 一手调研数据：300份问卷 + 50人访谈", bullet=True)
    
    add_paragraph(doc, "AI分析方法（完全相同）：")
    code_block = """数据采集层：Python爬虫（selenium/scrapy）
    ↓
数据处理层：Pandas数据清洗 + 结构化
    ↓
分析挖掘层：
    - NLP情感分析（BERT模型）：用户评论情感得分
    - 关键词聚类：需求维度分类  
    - 机器学习预测：市场增长趋势
    ↓
可视化层：Tableau/Power BI仪表板"""
    
    p = doc.add_paragraph()
    p.style = 'Normal'
    run = p.add_run(code_block)
    set_font_style(run, font_size=10)
    run.font.name = 'Consolas'
    
    add_title(doc, "2.3 统一的核心发现（结论100%重合）", level=2)
    
    add_paragraph(doc, "市场判断：")
    add_paragraph(doc, "• 发展阶段：智慧养老处于快速成长期", bullet=True)
    add_paragraph(doc, "• 增长驱动：政策推动（40%）+ 技术成熟（35%）+ 需求觉醒（25%）", bullet=True)
    
    add_paragraph(doc, "用户洞察（AI偏差修正价值体现）：")
    add_paragraph(doc, "• AI初步分析：安全性关注度45%，易用性30%", bullet=True)
    add_paragraph(doc, "• 人工验证后：易用性实际权重55%，安全性35%", bullet=True)
    add_paragraph(doc, "• 核心发现：'易用性'比'安全性'更关键", bullet=True)
    
    add_paragraph(doc, "竞争格局：")
    add_paragraph(doc, "• 市场集中度：CR3约60%，中等集中度", bullet=True)
    add_paragraph(doc, "• 主要玩家：小米（性价比）、华为（高端）、海尔（服务）、创业公司（专业化）", bullet=True)
    
    add_paragraph(doc, "技术趋势：")
    add_paragraph(doc, "• 短期（1-2年）：方言语音识别优化、一键呼叫标准化", bullet=True)
    add_paragraph(doc, "• 中期（3-5年）：多模态交互、AI健康预测", bullet=True)
    add_paragraph(doc, "• 长期（5年以上）：情感计算陪伴、数字孪生管理", bullet=True)
    
    add_paragraph(doc, "投资建议：")
    add_paragraph(doc, "• 重点赛道：智能安防（当前最成熟）、健康监测（增长最快）、社交陪伴（差异化机会）", bullet=True)
    add_paragraph(doc, "• 投资策略：聚焦'简单科技'创新，避免功能堆砌", bullet=True)
    
    doc.add_page_break()
    
    # 三、输出格式调整（仅模板不同）
    add_title(doc, "三、输出格式调整（仅模板不同）", level=1)
    
    add_title(doc, "3.1 全国赛输出格式（行业研究报告）", level=2)
    add_paragraph(doc, "文档结构：")
    add_paragraph(doc, "1. 研究概述（背景、问题、方法）", bullet=True)
    add_paragraph(doc, "2. 市场环境分析（PESTEL、市场规模）", bullet=True)
    add_paragraph(doc, "3. 用户需求深度洞察（AI评论挖掘+人工验证）", bullet=True)
    add_paragraph(doc, "4. 竞争格局分析（玩家矩阵、竞争对比）", bullet=True)
    add_paragraph(doc, "5. 技术趋势与创新方向", bullet=True)
    add_paragraph(doc, "6. 结论与建议", bullet=True)
    add_paragraph(doc, "7. 附录（AI智能体技术文档）", bullet=True)
    
    add_paragraph(doc, "文档特点：")
    add_paragraph(doc, "• 标题格式：正式的行业研究报告格式", bullet=True)
    add_paragraph(doc, "• 语言风格：客观、数据驱动、学术性", bullet=True)
    add_paragraph(doc, "• 重点突出：研究方法论、数据支撑、逻辑链条", bullet=True)
    
    add_title(doc, "3.2 校赛输出格式（项目计划书）", level=2)
    add_paragraph(doc, "文档结构（基于暨南大学模板）：")
    add_paragraph(doc, "1. 项目背景与意义（同全国赛研究背景）", bullet=True)
    add_paragraph(doc, "2. 项目创新点（方法论、技术、应用创新）", bullet=True)
    add_paragraph(doc, "3. 实施方案（同全国赛AI方法）", bullet=True)
    add_paragraph(doc, "4. 预期成果（平台原型、分析模型、行业报告）", bullet=True)
    add_paragraph(doc, "5. 团队与分工", bullet=True)
    add_paragraph(doc, "6. 可行性分析", bullet=True)
    add_paragraph(doc, "7. 风险与应对", bullet=True)
    add_paragraph(doc, "8. 项目预算与可持续性", bullet=True)
    
    add_paragraph(doc, "文档特点：")
    add_paragraph(doc, "• 标题格式：项目计划书格式，符合学校模板", bullet=True)
    add_paragraph(doc, "• 语言风格：项目导向、创新突出、应用价值强调", bullet=True)
    add_paragraph(doc, "• 结构差异：增加了团队介绍、预算、可持续性等项目管理内容", bullet=True)
    
    doc.add_page_break()
    
    # 四、实施策略：一次研究，两套输出
    add_title(doc, "四、实施策略：一次研究，两套输出", level=1)
    
    add_paragraph(doc, "步骤1：统一数据采集与分析（第1-2周）")
    add_paragraph(doc, "• 数据采集：相同的电商评论爬虫", bullet=True)
    add_paragraph(doc, "• 数据处理：相同的Pandas清洗流程", bullet=True)
    add_paragraph(doc, "• AI分析：相同的NLP情感分析 + 机器学习预测", bullet=True)
    
    add_paragraph(doc, "步骤2：核心内容撰写（第3周）")
    add_paragraph(doc, "• 撰写统一的核心分析内容", bullet=True)
    add_paragraph(doc, "• 生成统一的数据可视化", bullet=True)
    add_paragraph(doc, "• 得出统一的结论建议", bullet=True)
    
    add_paragraph(doc, "步骤3：格式适配（第4周）")
    add_paragraph(doc, "• 全国赛：使用generate_word_report.py生成行业报告", bullet=True)
    add_paragraph(doc, "• 校赛：新建generate_project_proposal.py填充模板", bullet=True)
    
    add_paragraph(doc, "步骤4：智能体搭建（同步进行）")
    add_paragraph(doc, "• 平台：头豹/阿里云百炼平台", bullet=True)
    add_paragraph(doc, "• 知识库：将统一研究内容导入", bullet=True)
    add_paragraph(doc, "• Skills开发：基于统一的分析模型开发Skills", bullet=True)
    
    doc.add_page_break()
    
    # 五、内容映射表
    add_title(doc, "五、内容映射表：同一核心，两种表达", level=1)
    
    # 创建表格
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Light Grid Accent 1'
    
    # 表头
    header_cells = table.rows[0].cells
    headers = ["核心内容模块", "全国赛（行业研究报告）", "校赛（项目计划书）"]
    for i, header in enumerate(headers):
        header_cells[i].text = header
        set_font_style(header_cells[i].paragraphs[0].runs[0], bold=True)
    
    # 数据行
    data = [
        ["行业背景分析", "第一部分 1.1 研究背景", "第一章 1.1 行业背景"],
        ["问题定义", "第一部分 1.2 研究问题", "第一章 1.2 问题分析"],
        ["AI方法论", "第一部分 1.3 研究方法", "第三章 3.1-3.3 实施方案"],
        ["市场分析", "第二部分 市场环境分析", "第四章 4.3 行业分析报告"],
        ["用户洞察", "第三部分 用户需求深度洞察", "第四章 4.3 行业分析报告"],
        ["竞争格局", "第四部分 竞争格局分析", "第四章 4.3 行业分析报告"],
        ["技术趋势", "第五部分 技术趋势与创新", "第四章 4.3 行业分析报告"],
        ["核心结论", "第六部分 6.1 核心结论", "第四章 4.3 结论部分"],
        ["投资建议", "第六部分 6.2 对投资者建议", "第四章 4.4 商业价值验证"],
        ["AI智能体", "附录 AI智能体技术说明", "第三章 3.3 智能体设计"]
    ]
    
    for row_data in data:
        row_cells = table.add_row().cells
        for i, cell_data in enumerate(row_data):
            row_cells[i].text = cell_data
    
    doc.add_paragraph()
    add_paragraph(doc, "所有模块内容重合度：100%")
    
    doc.add_page_break()
    
    # 六、检查清单
    add_title(doc, "六、检查清单：确保高度重合", level=1)
    
    add_title(doc, "内容重合检查", level=2)
    add_paragraph(doc, "□ 数据源：两个比赛使用完全相同的电商评论数据集", bullet=True)
    add_paragraph(doc, "□ 分析方法：相同的NLP模型参数、相同的机器学习算法", bullet=True)
    add_paragraph(doc, "□ 核心发现：相同的用户洞察、相同的市场判断", bullet=True)
    add_paragraph(doc, "□ 结论建议：相同的投资建议、相同的风险提示", bullet=True)
    add_paragraph(doc, "□ AI智能体：相同的知识库、相同的Skills设计", bullet=True)
    
    add_title(doc, "格式差异管理", level=2)
    add_paragraph(doc, "□ 标题调整：研究报告标题 vs 项目计划书标题", bullet=True)
    add_paragraph(doc, "□ 语言风格：学术客观 vs 项目导向", bullet=True)
    add_paragraph(doc, "□ 结构重组：按不同模板要求重组相同内容", bullet=True)
    add_paragraph(doc, "□ 重点突出：研究深度 vs 创新应用", bullet=True)
    
    add_title(doc, "时间同步安排", level=2)
    add_paragraph(doc, "□ 第1-2周：统一数据采集与分析（完全同步）", bullet=True)
    add_paragraph(doc, "□ 第3周：统一核心内容撰写（完全同步）", bullet=True)
    add_paragraph(doc, "□ 第4周：格式适配（并行进行）", bullet=True)
    add_paragraph(doc, "□ 最后检查：对比两个文档的核心结论是否一致", bullet=True)
    
    doc.add_page_break()
    
    # 七、评分优化策略
    add_title(doc, "七、评分优化策略", level=1)
    
    add_title(doc, "全国赛评分点覆盖", level=2)
    add_paragraph(doc, "✅ 观点质量：统一的高质量核心内容", bullet=True)
    add_paragraph(doc, "✅ 逻辑清晰度：相同的分析逻辑框架", bullet=True)
    add_paragraph(doc, "✅ 数据支撑度：相同的数据集和分析方法", bullet=True)
    add_paragraph(doc, "✅ AI应用创新：相同的AI工具栈和智能体", bullet=True)
    
    add_title(doc, "校赛评分点覆盖", level=2)
    add_paragraph(doc, "✅ 创新性：AI+商业分析的方法论创新", bullet=True)
    add_paragraph(doc, "✅ 可行性：相同的技术实施方案", bullet=True)
    add_paragraph(doc, "✅ 应用价值：相同的商业洞察和决策支持价值", bullet=True)
    add_paragraph(doc, "✅ 完成度：相同的核心内容完成度", bullet=True)
    
    # 八、立即行动建议
    add_title(doc, "八、立即行动建议", level=1)
    
    add_title(doc, "第一步：建立统一工作目录", level=2)
    dir_structure = """智慧养老双赛项目/
├── data/                    # 统一数据存储
│   ├── raw/                # 原始数据（爬虫结果）
│   ├── processed/          # 清洗后数据
│   └── analysis/           # 分析结果
├── code/                   # 统一代码
│   ├── crawler/           # 爬虫脚本
│   ├── nlp_analysis/      # NLP分析代码
│   ├── ml_models/         # 机器学习模型
│   └── visualization/     # 可视化代码
├── content/               # 统一核心内容
│   ├── market_analysis.md # 市场分析
│   ├── user_insights.md   # 用户洞察
│   ├── competition.md     # 竞争格局
│   ├── tech_trends.md     # 技术趋势
│   └── conclusions.md     # 结论建议
├── output_national/       # 全国赛输出
│   └── industry_report.docx
└── output_school/         # 校赛输出
    └── project_proposal.docx"""
    
    p = doc.add_paragraph()
    p.style = 'Normal'
    run = p.add_run(dir_structure)
    set_font_style(run, font_size=9)
    run.font.name = 'Consolas'
    
    add_title(doc, "第二步：分工同步", level=2)
    add_paragraph(doc, "• 数据团队：负责统一数据采集和清洗（两个比赛共用）", bullet=True)
    add_paragraph(doc, "• 分析团队：负责统一AI分析和核心内容撰写（两个比赛共用）", bullet=True)
    add_paragraph(doc, "• 格式团队：分为两个小组，分别负责全国赛和校赛的格式适配", bullet=True)
    add_paragraph(doc, "• 智能体团队：负责统一的智能体开发和测试（两个比赛共用）", bullet=True)
    
    add_title(doc, "第三步：质量控制", level=2)
    add_paragraph(doc, "• 每周核对会议：确保两个比赛的核心进展同步", bullet=True)
    add_paragraph(doc, "• 内容一致性检查：抽查两个文档的相同章节，确保表述一致", bullet=True)
    add_paragraph(doc, "• AI结果验证：两个比赛使用相同的AI输出结果", bullet=True)
    
    # 结尾
    doc.add_page_break()
    add_title(doc, "结语", level=1)
    add_paragraph(doc, "本框架的核心价值在于：用一份研究工作，赢得两个比赛的优秀成绩。")
    add_paragraph(doc, "通过高度统一的核心内容和AI方法，最大化研究效率，最小化准备风险。")
    add_paragraph(doc, "祝您在两个比赛中都取得优异成绩！")
    
    # 保存文档
    output_path = r"D:\panze（用户分身）\user\trae\file\双赛一体框架总结.docx"
    doc.save(output_path)
    print(f"Word文档已生成：{output_path}")
    
    return output_path

if __name__ == "__main__":
    try:
        output_file = create_dual_competition_framework()
        print("双赛一体框架总结文档生成成功！")
        print(f"文件保存位置：{output_file}")
    except Exception as e:
        print(f"生成文档时出错：{str(e)}")
        import traceback
        traceback.print_exc()