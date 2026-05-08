import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os
from datetime import datetime

def add_heading(doc, text, level=1):
    """添加标题"""
    heading = doc.add_heading(text, level=level)
    return heading

def add_paragraph(doc, text, bold=False, italic=False, font_size=12):
    """添加段落"""
    para = doc.add_paragraph()
    run = para.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(font_size)
    return para

def add_table(doc, data, headers=None):
    """添加表格"""
    rows = len(data)
    cols = len(data[0]) if rows > 0 else 0
    
    table = doc.add_table(rows=rows + (1 if headers else 0), cols=cols)
    table.style = 'Light Grid Accent 1'
    
    # 添加表头
    if headers:
        for i, header in enumerate(headers):
            cell = table.cell(0, i)
            cell.text = header
            for paragraph in cell.paragraphs:
                paragraph.runs[0].bold = True
    
    # 添加数据
    start_row = 1 if headers else 0
    for i in range(rows):
        for j in range(cols):
            cell = table.cell(start_row + i, j)
            cell.text = str(data[i][j])
    
    return table

def create_cause_analysis_report():
    """创建原因分析报告"""
    
    # 创建文档
    doc = docx.Document()
    
    # 标题
    title = doc.add_heading('信宜市金融供给与产业需求适配性不足的原因分析报告', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 基本信息
    add_paragraph(doc, f"生成时间：{datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}", bold=True)
    add_paragraph(doc, f"分析依据：信宜市供需适配度模型分析结果（2016-2025年）", bold=True)
    add_paragraph(doc, "="*80, bold=False)
    
    # 一、模型分析结论回顾
    add_heading(doc, "一、模型分析结论回顾", level=1)
    
    add_paragraph(doc, "基于供需适配度模型对信宜市2016-2025年的分析，主要结论如下：", bold=True)
    
    conclusion_data = [
        ["分析维度", "主要结论", "对适配性的影响"],
        ["时势分析", "适配性呈现先上升后下降趋势：2016-2020年上升（F增长快于D），2021-2025年下降（D增长快于F）", "动态适配性不稳定，存在阶段性失衡"],
        ["相关性检验", "F与D显著正相关（r=0.8559），但回归方程斜率0.8144<1", "整体适配度不足，金融供给对产业需求的响应不足"],
        ["弹性系数分析", "平均弹性系数0.7876（良性协同），但年度波动剧烈，存在过度反应、反向变动和反应迟钝年份", "金融供给响应不稳定，资源配置存在波动风险"],
        ["诊断矩阵分析", "2016-2025年分布：第一象限（良性互动）5年，第三象限（发展滞后）4年，第四象限（资金冗余/错配）2年", "适配类型分布不均，存在供给短板和资金错配问题"]
    ]
    
    add_table(doc, conclusion_data[1:], headers=conclusion_data[0])
    
    # 二、原因分析框架
    add_heading(doc, "二、原因分析框架", level=1)
    add_paragraph(doc, "基于模型分析结论，从金融供给端、产业需求端、外部环境三个维度进行系统性原因分析，并补充制度协调与市场机制两个重要视角。", bold=False)
    
    # 三、金融供给端原因分析
    add_heading(doc, "三、金融供给端原因分析", level=1)
    
    financial_causes = [
        {
            "原因": "金融机构权限有限与决策链条过长",
            "具体表现": "①权限上收导致贷款决策链条拉长、信息传递失真；②风险错配：决策权与信息优势分离；③激励错配：收益向上集中、风险向下压实",
            "政策依据": "《金融支持县域经济增长的实证分析》（金融研究，2020）指出县域金融机构权限有限是制约金融供给的关键因素",
            "对适配性的影响": "导致基层金融机构供给能力不足，金融资源难以精准配置到当地产业需求"
        },
        {
            "原因": "贷款审批标准过严与信贷配给",
            "具体表现": "①对企业财务指标要求严格；②抵押担保门槛高；③对企业规模和行业偏好限制；④信用记录零容忍",
            "政策依据": "茂名市普惠金融改革实施方案（2025）指出传统金融服务在县域以下'最后一公里'遭遇梗阻，农户贷款难、抵押物不足",
            "对适配性的影响": "中小企业难以获得贷款，造成'有需求无供给'的结构性矛盾"
        },
        {
            "原因": "金融产品单一与创新不足",
            "具体表现": "①传统信贷产品为主，缺乏特色化产品；②对'轻资产、高风险、长周期'产业支持不足；③数字金融产品覆盖率低",
            "政策依据": "信宜市政协提案答复（2025）显示，信宜农商银行积极对接三华李全产业链，但产业链贷款余额仅2.36亿元，覆盖有限",
            "对适配性的影响": "难以满足多样化产业需求，特别是农业特色产业和科技型企业的特殊融资需求"
        },
        {
            "原因": "金融服务覆盖率与可得性不足",
            "具体表现": "①金融机构网点分布不均；②金融服务'最后一公里'问题突出；③金融科技应用程度不足",
            "政策依据": "2025年农村金融服务需求与供给匹配度分析报告指出，金融机构覆盖面与实际需求不匹配，部分农村地区金融服务薄弱",
            "对适配性的影响": "产业需求主体难以便捷获取金融服务，降低供需匹配效率"
        }
    ]
    
    for i, cause in enumerate(financial_causes, 1):
        add_heading(doc, f"3.{i} {cause['原因']}", level=2)
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"对适配性的影响：{cause['对适配性的影响']}", bold=True)
        add_paragraph(doc, "")
    
    # 四、产业需求端原因分析
    add_heading(doc, "四、产业需求端原因分析", level=1)
    
    demand_causes = [
        {
            "原因": "中小企业融资需求与金融供给不匹配",
            "具体表现": "①中小企业规模小、资产轻，难以达到传统信贷标准；②融资需求'短、小、频、急'；③信用记录不完善",
            "政策依据": "杨涛《提升科技金融的精准性与适配性》（2025）指出，科技企业'轻资产、高风险、长周期'特性与传统金融体系不匹配",
            "对适配性的影响": "导致中小企业融资困难，制约产业发展壮大"
        },
        {
            "原因": "产业升级与转型需求特殊",
            "具体表现": "①传统农业向现代农业转型需要长期资金支持；②产业技术升级需要风险投资；③绿色产业发展需要绿色金融产品",
            "政策依据": "茂名市财政局关于乡村产业体系建设的建议答复（2025）强调，需要创新供应链金融产品支持特色农业全产业链",
            "对适配性的影响": "传统金融产品难以满足产业升级的特殊需求，形成供需错配"
        },
        {
            "原因": "农业特色产业融资需求复杂",
            "具体表现": "①生产周期长、风险高；②缺乏标准化抵押物；③产业链各环节融资需求差异大",
            "政策依据": "信宜市重点发展三华李、北梭甜柿、怀乡鸡等特色产业，品牌价值达159.3亿元，但产业链金融服务仍需加强",
            "对适配性的影响": "标准化金融产品难以适应特色产业需求，制约产业规模化发展"
        },
        {
            "原因": "企业信用体系不完善",
            "具体表现": "①信用信息分散、不完整；②信用评级体系不健全；③信用信息共享机制缺乏",
            "政策依据": "茂名市普惠金融改革实施方案提出建设普惠金融数字信用服务平台，横向打通102个业务系统",
            "对适配性的影响": "增加金融机构风险识别成本，加剧信息不对称问题"
        }
    ]
    
    for i, cause in enumerate(demand_causes, 1):
        add_heading(doc, f"4.{i} {cause['原因']}", level=2)
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"对适配性的影响：{cause['对适配性的影响']}", bold=True)
        add_paragraph(doc, "")
    
    # 五、外部环境原因分析
    add_heading(doc, "五、外部环境原因分析", level=1)
    
    environment_causes = [
        {
            "原因": "宏观经济政策变化影响",
            "具体表现": "①货币政策调整影响信贷总量；②产业政策变化影响需求结构；③监管政策趋严影响金融创新",
            "政策依据": "中央经济工作会议（2025）强调'创新科技金融服务'，但政策落地存在时滞和区域差异",
            "对适配性的影响": "政策环境不确定性增加金融供给的波动性"
        },
        {
            "原因": "区域经济结构制约",
            "具体表现": "①县域经济以农业为主，产业附加值低；②工业化程度不高，产业集群效应弱；③城镇化水平低，经济集聚度不足",
            "政策依据": "茂名市作为广东农业第一大市，涉农人口超过400万，但城乡发展不平衡问题突出",
            "对适配性的影响": "经济结构制约金融资源的有效配置和规模效应发挥"
        },
        {
            "原因": "金融监管环境与风险防控",
            "具体表现": "①监管指标要求严格，限制金融创新；②风险防控压力大，金融机构风险规避倾向强；③风险分担机制不完善",
            "政策依据": "茂名市推动'政银保担'四方协同机制，通过政府贴息、保险承保、担保降费等方式分散风险",
            "对适配性的影响": "严格的监管环境抑制金融供给的灵活性和创新性"
        },
        {
            "原因": "信用体系建设滞后",
            "具体表现": "①信用信息平台不完善；②信用评价标准不统一；③信用信息共享机制不健全",
            "政策依据": "茂名市建设普惠金融数字信用服务平台，汇聚涉农数据，但全面覆盖仍需时间",
            "对适配性的影响": "增加交易成本，降低金融资源配置效率"
        }
    ]
    
    for i, cause in enumerate(environment_causes, 1):
        add_heading(doc, f"5.{i} {cause['原因']}", level=2)
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"对适配性的影响：{cause['对适配性的影响']}", bold=True)
        add_paragraph(doc, "")
    
    # 六、其他重要视角分析
    add_heading(doc, "六、其他重要视角分析", level=1)
    
    other_perspectives = [
        {
            "视角": "制度与政策协调角度",
            "分析": "①跨部门政策协调不足，金融政策、产业政策、财政政策缺乏有效衔接；②政策落地'最后一公里'问题突出；③政策评估和调整机制不完善",
            "建议": "建立金融工作联席会议机制，加强政策统筹协调"
        },
        {
            "视角": "市场机制角度",
            "分析": "①信息不对称问题严重，金融机构难以准确评估企业风险；②风险定价机制不完善，难以覆盖高风险项目；③担保和保险市场不发达，风险分散能力不足",
            "建议": "发展多层次资本市场，完善风险分担机制"
        },
        {
            "视角": "技术与创新角度",
            "分析": "①金融科技应用不足，数字化服务水平低；②数据要素价值未充分发挥；③创新人才缺乏，创新能力不足",
            "建议": "加强金融科技基础设施建设，培养复合型人才"
        }
    ]
    
    for perspective in other_perspectives:
        add_heading(doc, f"6. {perspective['视角']}", level=2)
        add_paragraph(doc, f"分析：{perspective['分析']}")
        add_paragraph(doc, f"建议：{perspective['建议']}", bold=True)
        add_paragraph(doc, "")
    
    # 七、综合分析结论
    add_heading(doc, "七、综合分析结论", level=1)
    
    conclusions = [
        "1. 信宜市金融供给与产业需求适配性不足是系统性、多维度问题，需要综合施策",
        "2. 金融供给端主要问题是权限有限、标准过严、产品单一、覆盖不足，制约供给能力",
        "3. 产业需求端主要问题是中小企业融资难、产业升级需求特殊、信用体系不完善",
        "4. 外部环境主要受政策变化、经济结构、监管环境、信用体系等因素制约",
        "5. 制度协调和市场机制问题进一步加剧了供需错配的矛盾",
        "6. 需要从政策协同、产品创新、科技赋能、机制完善等多方面提升适配性"
    ]
    
    for conclusion in conclusions:
        add_paragraph(doc, conclusion, bold=True)
    
    # 八、政策建议
    add_heading(doc, "八、政策建议", level=1)
    
    recommendations = [
        ("深化金融机构改革", "扩大县级金融机构权限，优化决策链条，完善激励约束机制"),
        ("创新金融产品服务", "开发特色产业链金融产品，推广供应链金融，发展数字金融"),
        ("完善信用信息体系", "加快建设普惠金融数字信用平台，完善信用评价和共享机制"),
        ("加强政策协调配合", "建立金融工作联席会议制度，促进金融、产业、财政政策协同"),
        ("健全风险分担机制", "发展'政银保担'多方合作模式，完善担保和保险体系"),
        ("推进金融科技应用", "利用大数据、人工智能等技术提升金融服务效率和覆盖面")
    ]
    
    for i, (title, content) in enumerate(recommendations, 1):
        add_heading(doc, f"8.{i} {title}", level=2)
        add_paragraph(doc, content)
    
    # 保存文档
    output_dir = r"D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\原因分析报告"
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(output_dir, f"信宜市适配性不足原因分析报告_{timestamp}.docx")
    
    doc.save(output_path)
    print(f"原因分析报告已生成：{output_path}")
    
    # 生成摘要文件
    summary_path = os.path.join(output_dir, f"报告摘要_{timestamp}.txt")
    with open(summary_path, 'w', encoding='utf-8') as f:
        f.write("信宜市金融供给与产业需求适配性不足原因分析报告摘要\n")
        f.write("="*80 + "\n")
        f.write(f"生成时间：{datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}\n")
        f.write(f"报告文件：{output_path}\n\n")
        
        f.write("主要分析维度：\n")
        f.write("1. 金融供给端：4个主要原因\n")
        f.write("2. 产业需求端：4个主要原因\n")
        f.write("3. 外部环境：4个主要原因\n")
        f.write("4. 其他视角：3个重要补充\n")
        f.write("5. 政策建议：6条具体措施\n\n")
        
        f.write("核心结论：适配性不足是系统性、多维度问题，需要综合施策解决。\n")
    
    print(f"报告摘要已生成：{summary_path}")
    return output_path

def main():
    print("开始生成信宜市适配性不足原因分析报告...")
    try:
        report_path = create_cause_analysis_report()
        print(f"\n报告生成成功！")
        print(f"文件路径：{report_path}")
        print(f"文件大小：{os.path.getsize(report_path) / 1024:.1f} KB")
    except Exception as e:
        print(f"生成报告时出错：{e}")

if __name__ == "__main__":
    main()