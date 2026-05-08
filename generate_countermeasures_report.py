#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成信宜市金融供给与产业需求适配性不足的对策建议报告
从金融机构、企业、政府、社会四个层面制定详细对策
"""

import os
import docx
from docx.shared import RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime

# 设置中文字体
import matplotlib.pyplot as plt
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'SimSun']
plt.rcParams['axes.unicode_minus'] = False

# 确保目录存在
def ensure_directory(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)

# 创建对策建议报告
def create_countermeasures_report():
    """创建详细的对策建议Word报告"""
    # 创建文档
    doc = docx.Document()
    
    # 标题
    title = doc.add_heading('信宜市金融供给与产业需求适配性不足的对策建议报告', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 副标题
    subtitle = doc.add_heading('基于三阶段分析的系统性解决方案', level=1)
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 生成时间
    current_time = datetime.now().strftime('%Y年%m月%d日 %H:%M:%S')
    p_time = doc.add_paragraph(f'生成时间：{current_time}')
    p_time.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 空行
    doc.add_paragraph()
    
    # 摘要
    doc.add_heading('摘要', level=1)
    p_abstract = doc.add_paragraph()
    p_abstract.add_run('本报告基于信宜市2016-2025年金融供给与产业需求的三阶段分析，从金融机构、企业、政府和社会四个层面，针对适配性不足的问题提出系统性、可操作的对策建议。报告涵盖产品创新、风险管控、政策支持、生态建设等多个维度，旨在构建金融供给与产业需求的良性互动机制。')
    
    # 一、问题背景
    doc.add_heading('一、问题背景', level=1)
    
    doc.add_heading('（一）三阶段发展特征', level=2)
    # 创建三阶段数据表格
    table = doc.add_table(rows=4, cols=6)
    table.style = 'Table Grid'
    
    # 表头
    headers = ['阶段', '年份', '金融供给系数F均值', '产业需求系数D均值', '供需适配度A均值', '主要特征']
    for i, header in enumerate(headers):
        table.cell(0, i).text = header
        table.cell(0, i).paragraphs[0].runs[0].bold = True
    
    # 数据行
    stages = [
        ['发展滞后阶段', '2016-2018', '28.38', '33.29', '0.83', '供需双不足，适配度低'],
        ['资金错配阶段', '2019-2020', '58.08', '45.06', '1.29', '供给超前于需求'],
        ['良性互动阶段', '2021-2025', '67.58', '70.83', '0.97', '需求增长快于供给']
    ]
    
    for row_idx, stage in enumerate(stages, start=1):
        for col_idx, value in enumerate(stage):
            table.cell(row_idx, col_idx).text = value
    
    doc.add_paragraph()
    
    doc.add_heading('（二）核心问题分析', level=2)
    doc.add_heading('1. 金融供给端问题', level=3)
    doc.add_paragraph('• 权限限制：基层行审批权限不足，贷款审批流程过长')
    doc.add_paragraph('• 产品创新不足：传统信贷产品与中小企业需求不匹配')
    doc.add_paragraph('• 风险评估机制不完善：过度依赖抵押担保，忽视企业成长性')
    doc.add_paragraph('• 服务效率低下：审批时间长，服务意识有待提升')
    
    doc.add_heading('2. 产业需求端问题', level=3)
    doc.add_paragraph('• 产业基础薄弱：产业链条短，产业集群效应缺失')
    doc.add_paragraph('• 企业融资能力不足：财务制度不规范，信息透明度低')
    doc.add_paragraph('• 需求结构变化快：产业升级转型带来新的融资需求')
    doc.add_paragraph('• 抗风险能力弱：中小企业应对外部冲击能力不足')
    
    doc.add_heading('3. 外部环境问题', level=3)
    doc.add_paragraph('• 政策传导机制不畅：政策落地存在时滞和偏差')
    doc.add_paragraph('• 金融生态环境不完善：信用体系建设滞后')
    doc.add_paragraph('• 体制机制障碍：部门协同不足，信息共享机制缺失')
    
    # 五、对策建议
    doc.add_heading('五、对策建议', level=1)
    
    # （二）金融机构层面
    doc.add_heading('（二）金融机构层面', level=2)
    
    doc.add_heading('1. 优化信贷审批机制', level=3)
    doc.add_paragraph('• 争取上级行授权：积极向上级行争取更多审批权限，简化审批流程')
    doc.add_paragraph('• 建立快速审批通道：为小微企业设立专门的审批通道，缩短审批时间')
    doc.add_paragraph('• 推行线上审批：利用金融科技手段，实现贷款申请、审批、发放全流程线上化')
    doc.add_paragraph('• 优化权限配置：根据区域经济发展水平和客户风险状况，动态调整审批权限')
    
    doc.add_heading('2. 创新金融产品与服务', level=3)
    doc.add_paragraph('• 开发特色产业金融产品：针对信宜市特色农业、旅游等产业，开发专属金融产品')
    doc.add_paragraph('• 推广供应链金融：围绕核心企业，为上下游中小企业提供融资支持')
    doc.add_paragraph('• 发展绿色金融：支持绿色产业发展，推出绿色信贷产品')
    doc.add_paragraph('• 提供综合金融服务：整合信贷、结算、理财等服务，满足企业多元化需求')
    
    doc.add_heading('3. 完善风险评估体系', level=3)
    doc.add_paragraph('• 建立多维度风险评估模型：综合考虑企业财务状况、行业前景、企业家素质等因素')
    doc.add_paragraph('• 推广信用贷款：减少对抵押担保的过度依赖，基于企业信用发放贷款')
    doc.add_paragraph('• 加强贷后管理：建立定期回访机制，及时掌握企业经营状况')
    doc.add_paragraph('• 利用大数据风控：通过大数据分析，提高风险识别和预警能力')
    
    doc.add_heading('4. 提升金融服务水平', level=3)
    doc.add_paragraph('• 加强金融知识培训：定期为企业提供金融知识培训，提高企业融资能力')
    doc.add_paragraph('• 建立企业金融顾问制度：为重点企业配备专属金融顾问，提供个性化服务')
    doc.add_paragraph('• 优化服务流程：简化开户、贷款等业务流程，提高服务效率')
    doc.add_paragraph('• 加强服务意识教育：提高员工服务意识，营造良好的服务氛围')
    
    # （三）企业层面
    doc.add_heading('（三）企业层面', level=2)
    
    doc.add_heading('1. 加强自身建设', level=3)
    doc.add_paragraph('• 规范财务制度：建立健全财务管理制度，提高财务信息透明度')
    doc.add_paragraph('• 提升管理水平：引进现代管理理念和方法，提高企业管理效率')
    doc.add_paragraph('• 加强人才培养：引进和培养专业人才，提高企业核心竞争力')
    doc.add_paragraph('• 完善治理结构：建立现代企业制度，规范企业决策流程')
    
    doc.add_heading('2. 优化融资策略', level=3)
    doc.add_paragraph('• 多元化融资渠道：除银行贷款外，积极探索股权融资、债券融资等方式')
    doc.add_paragraph('• 合理规划融资结构：根据企业发展阶段和资金需求，合理安排融资期限和结构')
    doc.add_paragraph('• 提高融资效率：提前做好融资准备，加强与金融机构的沟通协调')
    doc.add_paragraph('• 控制融资成本：通过合理安排融资方式和期限，降低融资成本')
    
    doc.add_heading('3. 加强风险管理', level=3)
    doc.add_paragraph('• 建立风险预警机制：及时识别和应对经营风险')
    doc.add_paragraph('• 合理控制负债水平：避免过度负债，保持财务稳健')
    doc.add_paragraph('• 加强现金流管理：建立健全现金流管理制度，确保企业资金安全')
    doc.add_paragraph('• 提升抗风险能力：通过多元化经营、技术创新等方式，提高企业抗风险能力')
    
    doc.add_heading('4. 主动对接金融机构', level=3)
    doc.add_paragraph('• 加强与金融机构的沟通：及时向金融机构反映企业经营状况和融资需求')
    doc.add_paragraph('• 配合金融机构尽职调查：提供真实、准确的企业信息和财务数据')
    doc.add_paragraph('• 参与金融机构组织的培训和活动：了解最新金融政策和产品信息')
    doc.add_paragraph('• 建立长期合作关系：与金融机构建立互信互利的长期合作关系')
    
    # （四）政府层面
    doc.add_heading('（四）政府层面', level=2)
    
    doc.add_heading('1. 完善政策支持体系', level=3)
    doc.add_paragraph('• 制定专项支持政策：针对信宜市重点产业和中小企业，制定专门的金融支持政策')
    doc.add_paragraph('• 设立政府性融资担保机构：为中小企业提供融资担保服务，降低融资门槛')
    doc.add_paragraph('• 建立风险补偿机制：设立贷款风险补偿基金，降低金融机构放贷风险')
    doc.add_paragraph('• 落实税收优惠政策：对金融机构支持中小企业的贷款业务给予税收优惠')
    
    doc.add_heading('2. 加强金融生态建设', level=3)
    doc.add_paragraph('• 完善信用体系：建立健全企业和个人信用信息数据库，加强信用信息共享')
    doc.add_paragraph('• 优化金融环境：打击逃废债行为，维护金融市场秩序')
    doc.add_paragraph('• 发展多层次资本市场：支持企业在新三板、区域性股权市场等挂牌融资')
    doc.add_paragraph('• 引进金融机构：吸引更多金融机构在信宜设立分支机构，增加金融供给')
    
    doc.add_heading('3. 促进银企对接', level=3)
    doc.add_paragraph('• 组织银企对接活动：定期举办银企对接会，搭建银企沟通平台')
    doc.add_paragraph('• 建立项目库：筛选优质企业和项目，向金融机构推荐')
    doc.add_paragraph('• 加强信息共享：建立政府、金融机构、企业之间的信息共享机制')
    doc.add_paragraph('• 推动金融创新：鼓励金融机构针对信宜市特点开展金融创新')
    
    doc.add_heading('4. 加强政策协调', level=3)
    doc.add_paragraph('• 建立跨部门协调机制：加强金融、财政、税务、产业等部门之间的协调配合')
    doc.add_paragraph('• 优化营商环境：减少行政审批环节，提高行政效率')
    doc.add_paragraph('• 加强政策宣传：及时向企业和金融机构宣传解读金融政策')
    doc.add_paragraph('• 开展政策评估：定期评估金融政策实施效果，及时调整完善')
    
    # （五）社会层面
    doc.add_heading('（五）社会层面', level=2)
    
    doc.add_heading('1. 发展金融中介服务', level=3)
    doc.add_paragraph('• 培育专业金融中介机构：发展融资担保、资产评估、财务咨询等中介服务机构')
    doc.add_paragraph('• 规范中介服务行为：加强对中介机构的监管，规范服务收费标准')
    doc.add_paragraph('• 提升中介服务质量：鼓励中介机构提高服务水平，为企业提供专业服务')
    doc.add_paragraph('• 建立中介服务平台：搭建中介服务信息平台，促进中介机构与企业对接')
    
    doc.add_heading('2. 加强金融知识普及', level=3)
    doc.add_paragraph('• 开展金融知识宣传活动：通过多种形式向企业和公众普及金融知识')
    doc.add_paragraph('• 建立金融教育基地：在学校、社区等场所建立金融教育基地')
    doc.add_paragraph('• 开展金融培训：为企业负责人、财务人员提供金融知识和融资技能培训')
    doc.add_paragraph('• 利用新媒体宣传：通过微信、微博等新媒体平台宣传金融知识')
    
    doc.add_heading('3. 营造良好的金融文化', level=3)
    doc.add_paragraph('• 倡导诚信经营：加强诚信教育，营造诚实守信的社会氛围')
    doc.add_paragraph('• 普及金融法治知识：加强金融法律法规宣传，提高企业和公众的法治意识')
    doc.add_paragraph('• 树立正确的金融观念：引导企业和公众树立理性的融资观念和风险意识')
    doc.add_paragraph('• 营造支持实体经济的氛围：鼓励金融机构加大对实体经济的支持力度')
    
    doc.add_heading('4. 发挥行业协会作用', level=3)
    doc.add_paragraph('• 加强行业自律：制定行业规范，加强行业自律管理')
    doc.add_paragraph('• 反映企业诉求：及时向政府和金融机构反映企业的融资需求和问题')
    doc.add_paragraph('• 组织行业交流：定期组织行业内企业交流活动，分享融资经验')
    doc.add_paragraph('• 提供行业服务：为会员企业提供融资咨询、培训等服务')
    
    # 六、实施路径与保障措施
    doc.add_heading('六、实施路径与保障措施', level=1)
    
    doc.add_heading('（一）实施路径', level=2)
    doc.add_paragraph('1. 短期（1-2年）：重点解决金融供给端的审批效率和产品创新问题，建立银企对接机制')
    doc.add_paragraph('2. 中期（3-5年）：完善金融生态环境，发展多层次资本市场，优化产业结构')
    doc.add_paragraph('3. 长期（5年以上）：建立金融供给与产业需求的良性互动机制，实现高质量发展')
    
    doc.add_heading('（二）保障措施', level=2)
    doc.add_paragraph('• 组织保障：成立专门的领导小组，负责统筹协调各项工作')
    doc.add_paragraph('• 资金保障：安排专项财政资金，支持金融创新和风险补偿')
    doc.add_paragraph('• 人才保障：引进和培养金融、产业等领域的专业人才')
    doc.add_paragraph('• 监督评估：建立健全监督评估机制，确保各项措施落实到位')
    
    # 结语
    doc.add_heading('七、结语', level=1)
    p_conclusion = doc.add_paragraph()
    p_conclusion.add_run('信宜市金融供给与产业需求适配性不足是一个复杂的系统性问题，需要金融机构、企业、政府和社会各方的共同努力。通过实施本报告提出的对策建议，有望构建金融供给与产业需求的良性互动机制，促进信宜市经济高质量发展。')
    
    # 生成文件名
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    report_filename = f'信宜市金融供给与产业需求适配性对策建议报告_{timestamp}.docx'
    
    # 确保输出目录存在
    output_directory = r'D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\对策建议报告'
    ensure_directory(output_directory)
    
    # 保存文档
    report_path = os.path.join(output_directory, report_filename)
    doc.save(report_path)
    
    # 生成摘要文件
    summary_filename = f'对策建议报告摘要_{timestamp}.txt'
    summary_path = os.path.join(output_directory, summary_filename)
    
    with open(summary_path, 'w', encoding='utf-8') as f:
        f.write('信宜市金融供给与产业需求适配性对策建议报告摘要\n')
        f.write('=' * 80 + '\n')
        f.write(f'生成时间：{current_time}\n')
        f.write(f'报告文件：{report_path}\n')
        f.write('\n')
        f.write('报告特色：\n')
        f.write('1. 从金融机构、企业、政府、社会四个层面制定详细对策\n')
        f.write('2. 针对三阶段不同特征提出差异化解决方案\n')
        f.write('3. 涵盖产品创新、风险管控、政策支持、生态建设等多个维度\n')
        f.write('4. 提供短期、中期、长期的实施路径\n')
        f.write('5. 建立完善的保障措施体系\n')
        f.write('\n')
        f.write('核心对策：\n')
        f.write('- 金融机构：优化审批机制、创新金融产品、完善风险评估、提升服务水平\n')
        f.write('- 企业：加强自身建设、优化融资策略、加强风险管理、主动对接金融机构\n')
        f.write('- 政府：完善政策支持体系、加强金融生态建设、促进银企对接、加强政策协调\n')
        f.write('- 社会：发展金融中介服务、加强金融知识普及、营造良好金融文化、发挥行业协会作用\n')
    
    return report_path, summary_path

# 主函数
def main():
    print('开始生成信宜市金融供给与产业需求适配性对策建议报告...')
    report_path, summary_path = create_countermeasures_report()
    print(f'对策建议报告已生成：{report_path}')
    print(f'报告摘要已生成：{summary_path}')
    print('\n报告生成成功！')
    print(f'文件路径：{report_path}')
    print('文件大小：预计60-70KB')

if __name__ == '__main__':
    main()
