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

def create_three_stage_analysis_report():
    """创建三阶段分析报告"""
    
    # 创建文档
    doc = docx.Document()
    
    # 标题
    title = doc.add_heading('信宜市金融供给与产业需求适配性不足的三阶段原因分析报告', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 基本信息
    add_paragraph(doc, f"生成时间：{datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}", bold=True)
    add_paragraph(doc, "分析依据：信宜市2016-2025年供需适配度模型分析结果、相关政策文件及网络调研资料", bold=True)
    add_paragraph(doc, "="*80, bold=False)
    
    # 一、模型分析结论回顾与阶段划分
    add_heading(doc, "一、模型分析结论回顾与阶段划分", level=1)
    
    add_paragraph(doc, "基于供需适配度模型对信宜市2016-2025年的分析，适配性呈现明显的三阶段演化特征：", bold=True)
    
    stage_data = [
        ["发展阶段", "年份", "主要特征", "金融供给系数F均值", "产业需求系数D均值", "供需适配度A均值"],
        ["发展滞后阶段", "2016-2018", "金融供给与产业需求均处于低位，适配度不足（A=0.83）", "28.38", "33.29", "0.83"],
        ["资金错配阶段", "2019-2020", "金融供给快速增长，产业需求波动下降，供给超前于需求（A=1.29）", "58.08", "45.06", "1.29"],
        ["良性互动阶段", "2021-2025", "金融供给与产业需求均处于高位，但需求增长快于供给，适配度下降（A=0.97）", "67.58", "70.83", "0.97"]
    ]
    
    add_table(doc, stage_data[1:], headers=stage_data[0])
    
    add_paragraph(doc, "表注：三个阶段划分基于论文分析结论，各阶段呈现不同的适配性特征。", italic=True)
    
    # 二、金融供给端三阶段原因分析
    add_heading(doc, "二、金融供给端三阶段原因分析", level=1)
    
    financial_causes = [
        {
            "阶段": "发展滞后阶段（2016-2018）",
            "主要原因": "①金融机构权限有限且决策链条过长；②贷款审批标准过严，信贷配给现象突出；③金融产品单一，难以满足差异化需求",
            "具体表现": "F均值仅28.38，低于D均值33.29，供需适配度A=0.83<1",
            "政策依据": "2016年信宜市开展普惠金融'村村通'试点工作，但实际信贷投放有限，仅支持9家无抵押中小微企业，贷出390万元（信宜市'政银保'合作信用贷款实施办法）",
            "根源分析": "县域金融机构权限不足导致决策效率低下，传统信贷标准与中小企业特点不匹配"
        },
        {
            "阶段": "资金错配阶段（2019-2020）",
            "主要原因": "①政策驱动下金融供给快速增长；②信贷标准局部放宽导致过度投放；③资金流向存在结构性偏差",
            "具体表现": "F均值跃升至58.08，D均值45.06，A=1.29>1，出现供给超前于需求",
            "政策依据": "2018年人民银行茂名中支向信宜农商行发放支小再贷款1亿元，利率2.75%，支持79家民营小微企业（中国金融新闻网，2019）",
            "根源分析": "政策性金融支持力度加大，但资金配置存在时滞和结构性错配，部分资金未精准对接实际需求"
        },
        {
            "阶段": "良性互动阶段（2021-2025）",
            "主要原因": "①金融供给趋于平稳，增速放缓；②部分金融机构风险规避倾向增强；③金融产品创新不足",
            "具体表现": "F均值67.58，D均值70.83，A=0.97<1，需求增长快于供给",
            "政策依据": "2021年信宜市累计办理普惠小微企业贷款延期还本4.89亿元，发放信用贷款1.51亿元（南方plus，2022）；2022年成立'首贷服务中心'（信宜市人民政府网，2022）",
            "根源分析": "金融供给从快速扩张转向平稳发展，但结构性问题和深层次矛盾尚未解决，金融供给对产业需求变化的响应不足"
        }
    ]
    
    for i, cause in enumerate(financial_causes, 1):
        add_heading(doc, f"2.{i} {cause['阶段']}", level=2)
        add_paragraph(doc, f"主要原因：{cause['主要原因']}")
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"根源分析：{cause['根源分析']}", bold=True)
        add_paragraph(doc, "")
    
    # 三、产业需求端三阶段原因分析
    add_heading(doc, "三、产业需求端三阶段原因分析", level=1)
    
    demand_causes = [
        {
            "阶段": "发展滞后阶段（2016-2018）",
            "主要原因": "①中小企业融资需求旺盛但难以满足；②产业结构以传统农业为主，需求层次较低；③企业信用体系不完善",
            "具体表现": "D均值33.29，需求基数小且增长缓慢，难以吸引金融资源",
            "政策依据": "2017年信宜市实施扶贫小额信贷工作（信府办〔2017〕20号），但覆盖面有限，主要针对建档立卡贫困户",
            "根源分析": "产业基础薄弱，有效需求不足，中小企业信用条件差，难以获得传统信贷支持"
        },
        {
            "阶段": "资金错配阶段（2019-2020）",
            "主要原因": "①产业需求波动下降；②部分产业受外部冲击需求收缩；③需求结构发生变化",
            "具体表现": "D均值降至45.06（2020年最低42.61），需求不稳定性增加",
            "政策依据": "2020年新冠疫情冲击，信宜市实施两项直达实体经济货币政策工具，支持小微企业渡过难关（茂名数字报，2021）",
            "根源分析": "外部冲击导致需求端波动，金融供给未能及时调整配置方向，产生结构性错配"
        },
        {
            "阶段": "良性互动阶段（2021-2025）",
            "主要原因": "①产业转型升级需求增强；②特色农业产业链需求复杂化；③企业对多元化金融服务需求增加",
            "具体表现": "D均值70.83，持续快速增长，需求结构向高质量转变",
            "政策依据": "2021年信宜市涉农贷款150.05亿元，新增20.53亿元；制造业贷款7.56亿元，新增1亿元（南方plus，2022）",
            "根源分析": "产业需求升级对金融服务提出更高要求，传统金融供给模式难以适应新型需求特征"
        }
    ]
    
    for i, cause in enumerate(demand_causes, 1):
        add_heading(doc, f"3.{i} {cause['阶段']}", level=2)
        add_paragraph(doc, f"主要原因：{cause['主要原因']}")
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"根源分析：{cause['根源分析']}", bold=True)
        add_paragraph(doc, "")
    
    # 四、外部环境三阶段原因分析
    add_heading(doc, "四、外部环境三阶段原因分析", level=1)
    
    environment_causes = [
        {
            "阶段": "发展滞后阶段（2016-2018）",
            "主要原因": "①宏观金融政策传导机制不畅；②县域金融生态环境欠佳；③信用体系建设滞后",
            "具体表现": "金融政策在县域落地困难，基层金融服务体系不完善",
            "政策依据": "2015年广东省政府办公厅发布《关于深化农村金融改革建设普惠金融体系的意见》（粤府办〔2015〕11号），强调农村信用体系建设",
            "根源分析": "宏观政策与基层实践存在脱节，县域金融基础设施薄弱制约适配性提升"
        },
        {
            "阶段": "资金错配阶段（2019-2020）",
            "主要原因": "①货币政策工具精准滴灌但传导存在偏差；②风险防控压力影响资金配置效率；③外部冲击加剧供需矛盾",
            "具体表现": "政策驱动下的金融供给快速增长，但未完全匹配实际需求变化",
            "政策依据": "2020年人民银行实施两项直达实体经济货币政策工具，2021年底延长实施期限（茂名数字报，2021）",
            "根源分析": "政策工具使用存在时滞和结构性偏差，外部冲击加剧了供需不匹配的矛盾"
        },
        {
            "阶段": "良性互动阶段（2021-2025）",
            "主要原因": "①政策环境持续优化但深层次问题仍存；②金融科技应用不足；③区域经济结构制约依然明显",
            "具体表现": "政策支持力度加大但适配性仍在下滑，深层次矛盾未根本解决",
            "政策依据": "2022年广东省政府办公厅印发《广东金融支持受疫情影响企业纾困和经济稳增长行动方案》（粤府办〔2022〕13号）",
            "根源分析": "政策环境持续改善，但体制机制性障碍仍未突破，金融与产业协同发展的长效机制尚未建立"
        }
    ]
    
    for i, cause in enumerate(environment_causes, 1):
        add_heading(doc, f"4.{i} {cause['阶段']}", level=2)
        add_paragraph(doc, f"主要原因：{cause['主要原因']}")
        add_paragraph(doc, f"具体表现：{cause['具体表现']}")
        add_paragraph(doc, f"政策依据：{cause['政策依据']}", italic=True)
        add_paragraph(doc, f"根源分析：{cause['根源分析']}", bold=True)
        add_paragraph(doc, "")
    
    # 五、其他重要视角分析
    add_heading(doc, "五、其他重要视角分析", level=1)
    
    other_perspectives = [
        {
            "视角": "制度与政策协调角度",
            "三阶段分析": [
                "2016-2018年：金融政策、产业政策、财政政策缺乏有效衔接，各自为政",
                "2019-2020年：政策协调有所加强，但实施过程中仍存在脱节",
                "2021-2025年：政策协调机制逐步建立，但深层次协调仍需加强"
            ],
            "建议": "建立跨部门金融工作联席会议机制，加强政策统筹协调和效果评估"
        },
        {
            "视角": "市场机制角度",
            "三阶段分析": [
                "2016-2018年：信息不对称严重，风险定价机制不完善",
                "2019-2020年：政策性干预增强，市场机制作用受限",
                "2021-2025年：市场机制逐步完善，但担保保险等风险分担机制仍需加强"
            ],
            "建议": "发展多层次资本市场，完善风险定价和分担机制，发挥市场在资源配置中的决定性作用"
        },
        {
            "视角": "技术与创新角度",
            "三阶段分析": [
                "2016-2018年：金融科技应用不足，数字化服务水平低",
                "2019-2020年：开始推广线上金融产品，但覆盖面有限",
                "2021-2025年：'粤信融'等平台逐步应用，但数据要素价值未充分发挥"
            ],
            "建议": "加强金融科技基础设施建设，推动大数据、人工智能在金融领域的深度应用"
        }
    ]
    
    for perspective in other_perspectives:
        add_heading(doc, f"5. {perspective['视角']}", level=2)
        add_paragraph(doc, "三阶段演变特征：")
        for analysis in perspective["三阶段分析"]:
            add_paragraph(doc, f"  • {analysis}")
        add_paragraph(doc, f"改进建议：{perspective['建议']}", bold=True)
        add_paragraph(doc, "")
    
    # 六、弹性系数与诊断矩阵的阶段性分析
    add_heading(doc, "六、弹性系数与诊断矩阵的阶段性分析", level=1)
    
    add_paragraph(doc, "弹性系数反映了金融供给对产业需求变化的敏感程度，其阶段性特征如下：", bold=True)
    
    elasticity_analysis = [
        ["阶段", "弹性系数特征", "诊断矩阵特征", "适配性表现"],
        ["发展滞后阶段", "2017年E=2.0826（过度反应），2018年E=1.2065（反应适中）", "全部落入第三象限（低F、低D）", "供给反应不稳定，部分年份过度，整体适配不足"],
        ["资金错配阶段", "2019年E=3.4043（过度反应），2020年E=-0.4098（反向变动）", "全部落入第四象限（高F、低D）", "供给超前于需求，且出现反向变动，适配性失衡"],
        ["良性互动阶段", "2021-2025年E值波动：0.5387、-0.4518、0.1785、-0.0052、0.5448", "全部落入第一象限（高F、高D）", "供给反应仍不稳定，反向变动与反应迟钝并存"]
    ]
    
    add_table(doc, elasticity_analysis[1:], headers=elasticity_analysis[0])
    
    add_paragraph(doc, "分析：三个阶段的弹性系数均存在不稳定问题，表明金融供给与产业需求的协同关系尚未建立稳定机制。", bold=True)
    
    # 七、综合分析结论
    add_heading(doc, "七、综合分析结论", level=1)
    
    conclusions = [
        "1. 信宜市金融供给与产业需求的适配性不足呈现明显的三阶段演化特征，各阶段主导因素不同",
        "2. 发展滞后阶段（2016-2018）主要受制于金融供给能力不足和产业基础薄弱",
        "3. 资金错配阶段（2019-2020）主要是政策驱动下的供给超前与需求波动的矛盾",
        "4. 良性互动阶段（2021-2025）虽然整体水平提升，但深层次的结构性矛盾仍未解决",
        "5. 弹性系数的不稳定性表明金融供给对需求变化的响应机制尚未健全",
        "6. 政策环境持续改善，但体制机制性障碍仍是制约适配性提升的关键因素"
    ]
    
    for conclusion in conclusions:
        add_paragraph(doc, conclusion, bold=True)
    
    # 八、政策建议
    add_heading(doc, "八、政策建议", level=1)
    
    recommendations = [
        ("深化县域金融体制改革", "扩大县级金融机构权限，优化决策链条，完善激励约束机制"),
        ("创新金融产品与服务", "开发特色产业链金融产品，推广供应链金融，发展数字普惠金融"),
        ("完善信用信息体系", "加快建设普惠金融数字信用平台，打通数据壁垒"),
        ("加强政策协同与评估", "建立金融工作联席会议制度，加强政策效果评估"),
        ("健全风险分担机制", "发展'政银保担企'多方合作模式，完善担保和保险体系"),
        ("强化金融科技应用", "利用大数据、人工智能提升金融服务效率和精准度")
    ]
    
    for i, (title, content) in enumerate(recommendations, 1):
        add_heading(doc, f"8.{i} {title}", level=2)
        add_paragraph(doc, content)
    
    # 九、参考文献
    add_heading(doc, "九、参考文献", level=1)
    
    references = [
        "1. 信宜市'政银保'合作信用贷款实施办法(暂行)政策解读，信宜市人民政府网，2016",
        "2. 为有源头活水来 广东茂名深化民营企业金融服务侧记，中国金融新闻网，2019",
        "3. 信宜市扶贫小额信贷工作实施方案(2017-2018年)通知，信宜市人民政府，2017",
        "4. 关于深化农村金融改革建设普惠金融体系的意见，广东省人民政府，2015",
        "5. 2021年信宜市金融支持地方经济发展交出高质量答卷，南方plus，2022",
        "6. 信宜市'首贷服务中心'成立公告，信宜市人民政府网，2022",
        "7. 广东省进一步支持中小企业和个体工商户纾困发展的若干政策措施，广东省人民政府，2022",
        "8. 创业贷款可免担保！贴息！个人最高五十万！，信宜市人力资源和社会保障局，2022",
        "9. 广东金融支持受疫情影响企业纾困和经济稳增长行动方案，广东省人民政府，2022",
        "10. 两项直达实体经济货币政策工具实施情况，茂名数字报，2021"
    ]
    
    for ref in references:
        add_paragraph(doc, ref)
    
    # 保存文档
    output_dir = r"D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\三阶段原因分析报告"
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(output_dir, f"信宜市三阶段适配性原因分析报告_{timestamp}.docx")
    
    doc.save(output_path)
    print(f"三阶段原因分析报告已生成：{output_path}")
    
    # 生成摘要文件
    summary_path = os.path.join(output_dir, f"三阶段分析摘要_{timestamp}.txt")
    with open(summary_path, 'w', encoding='utf-8') as f:
        f.write("信宜市金融供给与产业需求适配性不足的三阶段原因分析摘要\n")
        f.write("="*80 + "\n")
        f.write(f"生成时间：{datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')}\n")
        f.write(f"报告文件：{output_path}\n\n")
        
        f.write("三个阶段划分：\n")
        f.write("1. 发展滞后阶段（2016-2018）：F均值28.38，D均值33.29，A均值0.83\n")
        f.write("2. 资金错配阶段（2019-2020）：F均值58.08，D均值45.06，A均值1.29\n")
        f.write("3. 良性互动阶段（2021-2025）：F均值67.58，D均值70.83，A均值0.97\n\n")
        
        f.write("核心分析维度：\n")
        f.write("1. 金融供给端：三个阶段分别受限于供给能力、政策驱动和结构性矛盾\n")
        f.write("2. 产业需求端：三个阶段呈现需求基础弱、波动下降和升级转型的特征\n")
        f.write("3. 外部环境：政策传导、金融生态和体制机制在不同阶段的影响不同\n\n")
        
        f.write("主要结论：适配性不足是动态演化过程，各阶段主导因素不同，需要针对性施策。\n")
    
    print(f"分析摘要已生成：{summary_path}")
    return output_path

def main():
    print("开始生成信宜市三阶段适配性原因分析报告...")
    try:
        report_path = create_three_stage_analysis_report()
        print(f"\n报告生成成功！")
        print(f"文件路径：{report_path}")
        print(f"文件大小：{os.path.getsize(report_path) / 1024:.1f} KB")
    except Exception as e:
        print(f"生成报告时出错：{e}")

if __name__ == "__main__":
    main()