import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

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
        set_font_style(p.runs[0], font_size=16, bold=True)
    elif level == 2:
        p = doc.add_heading(text, level=1)
        set_font_style(p.runs[0], font_size=14, bold=True)
    elif level == 3:
        p = doc.add_heading(text, level=2)
        set_font_style(p.runs[0], font_size=12, bold=True)

def add_paragraph(doc, text, bullet=False):
    """添加段落"""
    p = doc.add_paragraph()
    if bullet:
        p.style = 'List Bullet'
    run = p.add_run(text)
    set_font_style(run, font_size=12)
    return p

def add_table(doc, data, headers):
    """添加表格"""
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Light Grid Accent 1'
    
    # 添加表头
    header_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        header_cells[i].text = header
        set_font_style(header_cells[i].paragraphs[0].runs[0], bold=True)
    
    # 添加数据行
    for row_data in data:
        row_cells = table.add_row().cells
        for i, cell_data in enumerate(row_data):
            row_cells[i].text = str(cell_data)

def create_word_report():
    """创建Word报告"""
    doc = docx.Document()
    
    # 设置文档默认字体
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    style.font.size = Pt(12)
    
    # 封面页
    add_title(doc, "智慧养老行业研究整体框架", level=1)
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("AI+行业研究比赛参赛报告")
    set_font_style(run, font_size=14)
    
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("研究方向：智能家居适老化改造")
    set_font_style(run, font_size=12)
    
    doc.add_page_break()
    
    # 第一部分：研究概述
    add_title(doc, "第一部分：研究概述", level=1)
    
    add_title(doc, "1.1 研究背景", level=2)
    add_paragraph(doc, "• 人口老龄化现状：中国65岁以上人口占比、增长速度、区域分布")
    add_paragraph(doc, "• 政策推动：'十四五'国家老龄事业发展和养老服务体系规划、适老化改造政策")
    add_paragraph(doc, "• 技术成熟度：AI、IoT、大数据等技术在养老领域的应用成熟度")
    add_paragraph(doc, "• 市场觉醒：从'被动养老'到'主动享老'的消费观念转变")
    
    add_title(doc, "1.2 研究问题（聚焦智能家居适老化改造）", level=2)
    add_paragraph(doc, "核心问题：智能家居适老化改造的市场增长驱动力是什么？")
    add_paragraph(doc, "子问题：")
    add_paragraph(doc, "1. 老年用户对智能家居的真实需求是什么？（功能性需求 vs 情感性需求）", bullet=True)
    add_paragraph(doc, "2. 现有智能家居产品的适老化设计存在哪些技术瓶颈？", bullet=True)
    add_paragraph(doc, "3. 智慧养老市场的竞争格局如何？谁是主要玩家？", bullet=True)
    add_paragraph(doc, "4. 技术演进路径是怎样的？未来3-5年的创新机会在哪里？", bullet=True)
    
    add_title(doc, "1.3 研究方法", level=2)
    add_paragraph(doc, "数据来源：")
    add_paragraph(doc, "• 一手数据：老年用户问卷调查（300份）、社区访谈（50人）、线下门店调研（10家）", bullet=True)
    add_paragraph(doc, "• 二手数据：电商平台评论（京东/天猫智能家居产品，至少10000条）、行业报告、企业财报", bullet=True)
    
    add_paragraph(doc, "AI工具应用：")
    add_paragraph(doc, "• Python爬虫抓取电商平台销售数据和用户评论", bullet=True)
    add_paragraph(doc, "• NLP情感分析（分析老年用户评论，提取高频关键词、情感倾向）", bullet=True)
    add_paragraph(doc, "• 机器学习预测未来技术演进趋势", bullet=True)
    
    add_paragraph(doc, "人机协同机制：双轨验证流程")
    add_paragraph(doc, "AI产出 → 人工复核 → 修正偏差 → 形成洞察", bullet=True)
    
    doc.add_page_break()
    
    # 第二部分：市场环境分析
    add_title(doc, "第二部分：市场环境分析", level=1)
    
    add_title(doc, "2.1 宏观环境（PESTEL分析）", level=2)
    add_paragraph(doc, "• 政治：适老化改造补贴政策、智慧养老试点城市、标准制定")
    add_paragraph(doc, "• 经济：老年人口消费能力、子女为父母购买智能产品的意愿、下沉市场潜力")
    add_paragraph(doc, "• 社会：空巢老人比例、代际居住模式变化、数字鸿沟问题")
    add_paragraph(doc, "• 技术：AI语音交互成熟度、传感器技术成本下降、5G+IoT融合")
    add_paragraph(doc, "• 环境：节能环保要求、适老化改造的绿色标准")
    add_paragraph(doc, "• 法律：数据隐私保护、产品质量标准、老年人权益保障")
    
    add_title(doc, "2.2 市场规模与增长", level=2)
    add_paragraph(doc, "• 全球市场规模：2023-2028年复合增长率预测")
    add_paragraph(doc, "• 中国市场规模：智能家居适老化细分市场（智能安防、智能照明、智能健康监测）")
    
    add_paragraph(doc, "增长驱动力分析：")
    add_paragraph(doc, "• 需求端：老年人口增长、消费能力提升、安全意识增强", bullet=True)
    add_paragraph(doc, "• 供给端：技术进步、成本下降、产品多样化", bullet=True)
    add_paragraph(doc, "• 政策端：补贴政策、标准完善、试点推广", bullet=True)
    
    doc.add_page_break()
    
    # 第三部分：用户需求深度洞察
    add_title(doc, "第三部分：用户需求深度洞察（亮点章节）", level=1)
    
    add_title(doc, "3.1 定量分析：AI评论挖掘（冠军案例模式）", level=2)
    add_paragraph(doc, "• 数据采集：Python爬虫抓取京东/天猫'智能门锁'、'智能摄像头'、'智能灯具'等产品评论（10万+条）")
    add_paragraph(doc, "• NLP分析：")
    add_paragraph(doc, "  - 情感分析：正面/负面评论比例，情感得分趋势", bullet=True)
    add_paragraph(doc, "  - 关键词聚类：按'安全性'、'易用性'、'功能性'、'价格'等维度分类", bullet=True)
    add_paragraph(doc, "  - 词云图生成：高频提及词汇可视化", bullet=True)
    add_paragraph(doc, "• AI初步发现：算法显示老年用户最关注'安全性'（占比45%）、'易用性'（占比30%）")
    
    add_title(doc, "3.2 定性验证：线下访谈（人工修正AI偏差）", level=2)
    add_paragraph(doc, "• 访谈对象：50位60岁以上老年人（分城市/农村、独居/与子女同住）")
    add_paragraph(doc, "• 访谈发现（修正AI结论）：")
    add_paragraph(doc, "  - 关键洞察1：AI显示最关注'安全性'，但访谈发现'操作的简单性'才是购买决策的关键", bullet=True)
    add_paragraph(doc, "  - 关键洞察2：老年人对'语音控制'接受度高于'手机App控制'", bullet=True)
    add_paragraph(doc, "  - 关键洞察3：子女购买决策中，'远程监控功能'是重要考量因素", bullet=True)
    
    add_paragraph(doc, "• 深层需求挖掘：")
    add_paragraph(doc, "  - 不仅仅是功能需求，更是'不被时代抛弃'的情感需求", bullet=True)
    add_paragraph(doc, "  - '适老化'不等于'低科技'，而是'高科技+易操作'", bullet=True)
    
    add_title(doc, "3.3 用户画像构建", level=2)
    add_paragraph(doc, "• 用户类型分类：")
    add_paragraph(doc, "  1. 科技接受型（占比20%）：主动学习，愿意尝试新科技", bullet=True)
    add_paragraph(doc, "  2. 子女主导型（占比50%）：由子女购买和安装，被动使用", bullet=True)
    add_paragraph(doc, "  3. 保守观望型（占比30%）：担心操作复杂，持观望态度", bullet=True)
    
    add_paragraph(doc, "• 各类型核心诉求：")
    add_paragraph(doc, "  - 科技接受型：功能齐全、可扩展性", bullet=True)
    add_paragraph(doc, "  - 子女主导型：远程监控、报警功能", bullet=True)
    add_paragraph(doc, "  - 保守观望型：一键操作、无需维护", bullet=True)
    
    doc.add_page_break()
    
    # 第四部分：竞争格局分析
    add_title(doc, "第四部分：竞争格局分析", level=1)
    
    add_title(doc, "4.1 主要玩家矩阵", level=2)
    add_paragraph(doc, "• 传统家电巨头：海尔、美的（全屋智能解决方案）")
    add_paragraph(doc, "• 互联网科技公司：小米、华为（生态链优势）")
    add_paragraph(doc, "• 专业安防企业：海康威视、大华（安防技术积累）")
    add_paragraph(doc, "• 创业公司：专注适老化设计的垂直领域玩家")
    
    add_title(doc, "4.2 竞争维度对比（表格形式）", level=2)
    table_data = [
        ["小米", "性价比", "生态链整合", "线上为主", "一般"],
        ["华为", "高端定位", "鸿蒙系统", "线上线下结合", "较好"],
        ["海尔", "中高端", "家电联动", "线下服务网络", "较好"],
        ["创业公司", "差异化定价", "专注适老化设计", "社区合作", "优秀"]
    ]
    add_table(doc, table_data, ["企业", "价格策略", "技术特点", "渠道优势", "适老化程度"])
    
    add_title(doc, "4.3 市场份额与趋势预判", level=2)
    add_paragraph(doc, "• 当前格局：CR3约60%，市场集中度中等")
    add_paragraph(doc, "• 趋势预判：")
    add_paragraph(doc, "  - 短期内（1-2年）：价格战加剧，基础功能普及", bullet=True)
    add_paragraph(doc, "  - 中期（3-5年）：服务模式创新，从卖产品到卖服务", bullet=True)
    add_paragraph(doc, "  - 长期（5年以上）：AI个性化服务，predictive maintenance", bullet=True)
    
    doc.add_page_break()
    
    # 第五部分：技术趋势与创新方向
    add_title(doc, "第五部分：技术趋势与创新方向", level=1)
    
    add_title(doc, "5.1 现有技术瓶颈", level=2)
    add_paragraph(doc, "• 交互障碍：语音识别方言准确率低、触屏操作对老年人不友好")
    add_paragraph(doc, "• 数据孤岛：不同品牌设备无法互联互通")
    add_paragraph(doc, "• 隐私安全：摄像头数据泄露风险、老年人隐私保护意识弱")
    add_paragraph(doc, "• 维护困难：远程故障诊断和维修服务不完善")
    
    add_title(doc, "5.2 技术演进路径", level=2)
    add_paragraph(doc, "• 短期（1-2年）：")
    add_paragraph(doc, "  - 方言语音识别优化", bullet=True)
    add_paragraph(doc, "  - 一键呼叫功能标准化", bullet=True)
    add_paragraph(doc, "  - 跌倒检测算法精度提升", bullet=True)
    
    add_paragraph(doc, "• 中期（3-5年）：")
    add_paragraph(doc, "  - 多模态交互（语音+手势+表情）", bullet=True)
    add_paragraph(doc, "  - AI健康预测（基于日常行为数据）", bullet=True)
    add_paragraph(doc, "  - 区块链数据隐私保护", bullet=True)
    
    add_paragraph(doc, "• 长期（5年以上）：")
    add_paragraph(doc, "  - 情感计算AI陪伴", bullet=True)
    add_paragraph(doc, "  - 脑机接口简化操作", bullet=True)
    add_paragraph(doc, "  - 数字孪生家庭健康管理", bullet=True)
    
    add_title(doc, "5.3 创新机会识别", level=2)
    add_paragraph(doc, "• 产品创新：模块化设计（按需添加功能）、无感式监测（不穿戴设备）")
    add_paragraph(doc, "• 服务创新：订阅制服务（月付模式）、家庭数字管家（AI+人工结合）")
    add_paragraph(doc, "• 模式创新：保险+智能设备捆绑销售、政府采购+企业运营")
    
    doc.add_page_break()
    
    # 第六部分：结论与建议
    add_title(doc, "第六部分：结论与建议", level=1)
    
    add_title(doc, "6.1 核心结论", level=2)
    add_paragraph(doc, "• 市场阶段判断：智慧养老处于快速成长期，智能家居适老化改造是当前最成熟的细分市场")
    add_paragraph(doc, "• 核心驱动因素：政策推动 + 技术成熟 + 需求觉醒 三重驱动")
    add_paragraph(doc, "• 最大机会点：'简单科技'——不是降低科技含量，而是让高科技变得简单易用")
    add_paragraph(doc, "• AI偏差修正价值：本研究的核心亮点——发现了'易用性'比'安全性'更关键的用户洞察")
    
    add_title(doc, "6.2 对从业者/投资者的建议", level=2)
    add_paragraph(doc, "观点：建议企业聚焦'易用性创新'，而非单纯的功能堆砌")
    
    add_paragraph(doc, "依据：")
    add_paragraph(doc, "1. 用户研究发现，老年人放弃使用智能设备的主要原因是'操作太复杂'", bullet=True)
    add_paragraph(doc, "2. 子女为父母购买时，最看重'父母是否能独立使用'", bullet=True)
    add_paragraph(doc, "3. 现有产品在功能上已趋同，差异化竞争在于用户体验", bullet=True)
    
    add_paragraph(doc, "行动方案：")
    add_paragraph(doc, "1. 产品层面：开发'老年人模式'（大字体、大图标、简化菜单）", bullet=True)
    add_paragraph(doc, "2. 服务层面：提供'上门教学服务'（购买后3次免费上门教学）", bullet=True)
    add_paragraph(doc, "3. 渠道层面：与社区养老中心合作，开展体验式营销", bullet=True)
    add_paragraph(doc, "4. 技术层面：投资方言语音识别、无感式交互技术", bullet=True)
    
    add_title(doc, "6.3 研究局限与后续方向", level=2)
    add_paragraph(doc, "局限性：")
    add_paragraph(doc, "1. 样本区域局限（主要覆盖一二线城市）", bullet=True)
    add_paragraph(doc, "2. 产品类型有限（聚焦智能安防和健康监测）", bullet=True)
    add_paragraph(doc, "3. 技术预测基于当前趋势，可能受技术突破影响", bullet=True)
    
    add_paragraph(doc, "后续研究方向：")
    add_paragraph(doc, "1. 农村智慧养老市场研究", bullet=True)
    add_paragraph(doc, "2. AI情感陪伴机器人的商业化路径", bullet=True)
    add_paragraph(doc, "3. 跨代数字鸿沟的解决方案", bullet=True)
    
    doc.add_page_break()
    
    # 第七部分：AI智能体设计
    add_title(doc, "第七部分：AI智能体设计（复赛重点）", level=1)
    
    add_title(doc, "7.1 智能体定位", level=2)
    add_paragraph(doc, "• 名称：'适老科技顾问'智能体")
    add_paragraph(doc, "• 定位：为子女和老年人提供智能家居适老化改造建议")
    add_paragraph(doc, "• 解决问题：解决'不知道选什么产品'、'不知道怎么用'的痛点")
    
    add_title(doc, "7.2 知识库构建", level=2)
    add_paragraph(doc, "• 数据来源：本研究的所有数据 + 行业报告 + 产品说明书")
    add_paragraph(doc, "• 数据处理：结构化产品参数、用户评价、价格信息")
    add_paragraph(doc, "• 知识图谱：构建'产品-功能-用户需求'关联图谱")
    
    add_title(doc, "7.3 Skills设计", level=2)
    add_paragraph(doc, "1. 产品推荐Skill：基于用户预算、房屋类型、老人需求推荐产品组合", bullet=True)
    add_paragraph(doc, "2. 安装指导Skill：提供分步骤安装指导视频和文字说明", bullet=True)
    add_paragraph(doc, "3. 问题解答Skill：回答常见使用问题（如'忘记密码怎么办'）", bullet=True)
    add_paragraph(doc, "4. 适老化评估Skill：评估家庭环境的适老化程度，提出改造建议", bullet=True)
    
    add_title(doc, "7.4 Workflow设计", level=2)
    add_paragraph(doc, "用户输入 → 需求分析 → 知识库查询 → 产品匹配 → 方案生成 → 输出建议")
    add_paragraph(doc, "         ↓")
    add_paragraph(doc, "     人工复核（双轨验证）→ 修正优化 → 最终输出")
    
    doc.add_page_break()
    
    # 第八部分：研究执行计划
    add_title(doc, "第八部分：研究执行计划", level=1)
    
    add_title(doc, "8.1 时间线（4周）", level=2)
    add_paragraph(doc, "• 第1周：数据采集（爬虫抓取评论、设计问卷、联系访谈对象）")
    add_paragraph(doc, "• 第2周：数据分析（NLP情感分析、问卷数据处理、访谈整理）")
    add_paragraph(doc, "• 第3周：报告撰写 + 智能体搭建")
    add_paragraph(doc, "• 第4周：测试优化 + 路演准备")
    
    add_title(doc, "8.2 团队分工（4人）", level=2)
    add_paragraph(doc, "1. 队长/行业专家：负责整体框架、报告撰写、政策研究", bullet=True)
    add_paragraph(doc, "2. 数据专家：负责爬虫开发、数据清洗、NLP分析", bullet=True)
    add_paragraph(doc, "3. 技术专家：负责智能体搭建、Workflow设计、技术趋势研究", bullet=True)
    add_paragraph(doc, "4. 用户研究员：负责问卷设计、访谈执行、用户洞察提炼", bullet=True)
    
    add_title(doc, "8.3 风险控制", level=2)
    add_paragraph(doc, "• 数据风险：电商平台反爬虫 → 准备多个数据源备选")
    add_paragraph(doc, "• 调研风险：老年人不愿接受访谈 → 通过社区居委会协助")
    add_paragraph(doc, "• 技术风险：智能体搭建平台不稳定 → 提前熟悉平台，准备本地备份")
    
    doc.add_page_break()
    
    # 第九部分：预期成果与创新点
    add_title(doc, "第九部分：预期成果与创新点", level=1)
    
    add_title(doc, "9.1 预期成果", level=2)
    add_paragraph(doc, "1. 行业研究报告：50-80页，包含完整数据支撑和深度洞察", bullet=True)
    add_paragraph(doc, "2. AI智能体：'适老科技顾问'可实际运行的智能体", bullet=True)
    add_paragraph(doc, "3. 技术说明文件：规范的Workflow和Skills文档", bullet=True)
    add_paragraph(doc, "4. 数据资料包：所有原始数据和清洗后数据", bullet=True)
    
    add_title(doc, "9.2 核心创新点", level=2)
    add_paragraph(doc, "1. 方法创新：完全复刻冠军队伍的'双轨验证机制'，但应用在智慧养老领域", bullet=True)
    add_paragraph(doc, "2. 洞察创新：发现'易用性'比'安全性'更关键的适老化设计原则", bullet=True)
    add_paragraph(doc, "3. 应用创新：将AI智能体从'信息查询'升级为'个性化方案生成'", bullet=True)
    add_paragraph(doc, "4. 形式创新：路演计划使用AI生成视频展示适老化改造前后对比", bullet=True)
    
    # 保存文档
    output_path = r"D:\panze（用户分身）\user\trae\file\智慧养老行业研究框架.docx"
    doc.save(output_path)
    print(f"Word文档已生成：{output_path}")
    
    return output_path

if __name__ == "__main__":
    try:
        output_file = create_word_report()
        print("文档生成成功！")
        print(f"文件保存位置：{output_file}")
    except Exception as e:
        print(f"生成文档时出错：{str(e)}")
        import traceback
        traceback.print_exc()