#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
分析论文中数据来源，区分真实数据和模拟数据，并生成Word报告
"""

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
import os

def create_data_source_report():
    """创建数据来源分析报告"""
    
    # 真实数据来源清单（来自Excel和政府报告）
    real_data_sources = [
        {
            'category': 'GDP数据',
            'year': '2021-2025',
            'data': [
                ('2021年GDP', '532.10亿元', '官方统计'),
                ('2022年GDP', '555.22亿元', '官方统计'),
                ('2023年GDP', '569.68亿元', '官方统计'),
                ('2024年GDP', '578.41亿元', '官方统计'),
                ('2025年GDP', '595.02亿元', '官方统计'),
            ],
            'source': '信宜市统计公报/政府工作报告'
        },
        {
            'category': '产业结构数据',
            'year': '2021-2025',
            'data': [
                ('2021年第一产业', '142.54亿元, 26.79%', '官方统计'),
                ('2021年第二产业', '95.59亿元, 17.96%', '官方统计'),
                ('2021年第三产业', '293.97亿元, 55.25%', '官方统计'),
                ('2025年第一产业', '172.23亿元, 28.90%', '官方统计'),
                ('2025年第二产业', '86.55亿元, 14.50%', '官方统计'),
                ('2025年第三产业', '336.24亿元, 56.50%', '官方统计'),
            ],
            'source': '信宜市统计公报/政府工作报告'
        },
        {
            'category': '农业数据',
            'year': '2021-2025',
            'data': [
                ('2021年农业总产值', '217.06亿元', '官方统计'),
                ('2025年农业总产值', '261.25亿元', '官方统计'),
                ('增长率', '21.34%', '计算得出'),
            ],
            'source': '信宜市统计公报'
        },
        {
            'category': '工业数据',
            'year': '2021-2025',
            'data': [
                ('2021年规上工业总产值', '26.03亿元', '官方统计'),
                ('2025年规上工业总产值', '30.62亿元', '官方统计'),
                ('增长率', '30.7%', '计算得出'),
                ('工业园企业数', '124家', '园区统计'),
            ],
            'source': '信宜市统计公报/工业园区统计'
        },
        {
            'category': '金融数据',
            'year': '2016-2020',
            'data': [
                ('2016年GDP', '403.29亿元', '官方统计'),
                ('2016年存款余额', '326.77亿元', '官方统计'),
                ('2016年贷款余额', '128.76亿元', '官方统计'),
                ('2019年GDP', '482.97亿元', '官方统计'),
                ('2020年GDP', '488.09亿元', '官方统计'),
                ('2020年存款余额', '473.25亿元', '官方统计'),
                ('2020年贷款余额', '248.21亿元', '官方统计'),
            ],
            'source': '信宜市政府工作报告/统计公报'
        }
    ]
    
    # 模拟数据清单
    simulated_data = [
        {
            'category': '细分金融数据',
            'year': '2016-2020',
            'data': [
                ('涉农贷款', '2016年60亿→2020年120亿', '线性插值估算'),
                ('制造业贷款', '2016年3亿→2020年6亿', '线性插值估算'),
                ('普惠金融贷款', '2016年40亿→2020年100亿', '线性插值估算'),
            ],
            'method': '线性插值法'
        },
        {
            'category': '产业需求细分数据',
            'year': '2016-2020',
            'data': [
                ('规上工业总产值', '2016年15亿→2020年20亿', '线性插值估算'),
                ('工业投资', '2016年5亿→2020年10亿', '线性插值估算'),
                ('企业数量', '2016年8000家→2020年12000家', '线性插值估算'),
                ('就业人数', '2016年38万→2020年45万', '线性插值估算'),
            ],
            'method': '线性插值法'
        },
        {
            'category': '不可量化因子得分',
            'year': '2016-2025',
            'data': [
                ('金融服务覆盖率', '60→85分', '专家评分'),
                ('金融创新能力', '55→82分', '专家评分'),
                ('金融生态环境', '58→82分', '专家评分'),
                ('金融服务效率', '52→78分', '专家评分'),
                ('产业升级需求', '55→82分', '专家评分'),
                ('技术创新需求', '50→79分', '专家评分'),
                ('人才需求', '58→82分', '专家评分'),
                ('基础设施需求', '52→76分', '专家评分'),
            ],
            'method': '专家定性评分（0-100分）'
        },
        {
            'category': '缺失年份数据',
            'year': '2017',
            'data': [
                ('GDP', '432.00亿元', '线性插值估算'),
                ('存款余额', '360.00亿元', '线性插值估算'),
                ('贷款余额', '144.00亿元', '线性插值估算'),
                ('所有产业数据', '-', '线性插值估算'),
            ],
            'method': '线性插值法（2016与2018年之间）'
        }
    ]
    
    # 论文章节与数据来源对应表
    chapter_data_map = [
        {
            'chapter': '一、信宜市经济与金融发展现状',
            'sections': [
                {'section': '（一）产业结构与发展', 'data_type': '真实数据', 'sources': '信宜市统计公报、政府工作报告'},
                {'section': '1、产业结构总体概况', 'data_type': '真实数据', 'sources': 'GDP总量、产业占比数据来自官方统计'},
                {'section': '2、三次产业发展现状', 'data_type': '真实数据', 'sources': '三次产业产值数据来自官方统计'},
                {'section': '3、产业结构特征分析', 'data_type': '真实数据', 'sources': '基于官方统计数据的分析'},
                {'section': '（二）金融发展现状', 'data_type': '混合', 'sources': '金融机构信息为公开资料，就业数据部分为估算'},
            ]
        },
        {
            'chapter': '二、县域金融供给与产业需求适配度分析',
            'sections': [
                {'section': '（一）模型建构', 'data_type': '方法说明', 'sources': '层次分析法(AHP)、专家调研问卷'},
                {'section': '1、研究方法', 'data_type': '方法说明', 'sources': 'AHP方法、指数构建方法'},
                {'section': '2、权重分配', 'data_type': '混合', 'sources': 'AHP权重计算、专家评分（模拟）'},
                {'section': '4、计算结果', 'data_type': '混合', 'sources': '表5包含真实数据和模拟数据'},
                {'section': '（二）模型解构', 'data_type': '混合', 'sources': '分析基于真实+模拟数据'},
                {'section': '1、时势分析', 'data_type': '混合', 'sources': '2016-2020部分模拟，2021-2025真实'},
                {'section': '2、相关性检验', 'data_type': '混合', 'sources': '基于混合数据计算'},
                {'section': '3、弹性指数分析', 'data_type': '混合', 'sources': '基于混合数据计算'},
            ]
        }
    ]
    
    # 创建Word文档
    doc = Document()
    
    # 设置标题
    title = doc.add_heading('信宜市县域金融供给与产业需求适配性研究', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_heading('数据来源分析报告', level=1)
    
    # 报告说明
    doc.add_heading('一、报告说明', level=2)
    doc.add_paragraph("""
本报告针对论文《信宜市县域金融供给与产业需求适配性研究》（潘泽宇，2026）中使用的数据进行来源分析，
明确区分真实数据与模拟数据，并标注具体数据来源。分析基于以下文件：
1. 信宜市经济数据分析报告_v5.xlsx（2021-2025年数据）
2. 潘泽宇的论文20260407修改建议.docx
3. 模型构建相关代码文件（2016-2025年数据）
    """)
    
    # 真实数据来源
    doc.add_heading('二、真实数据来源清单', level=2)
    doc.add_paragraph('以下数据来自官方统计渠道，可信度高：')
    
    for source in real_data_sources:
        doc.add_heading(f"（一）{source['category']}", level=3)
        doc.add_paragraph(f"时间范围：{source['year']}")
        doc.add_paragraph(f"数据来源：{source['source']}")
        
        # 创建表格
        table = doc.add_table(rows=len(source['data'])+1, cols=3)
        table.style = 'Table Grid'
        
        # 表头
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = '指标名称'
        hdr_cells[1].text = '数据值'
        hdr_cells[2].text = '数据类型'
        
        # 数据行
        for i, (name, value, dtype) in enumerate(source['data']):
            row_cells = table.rows[i+1].cells
            row_cells[0].text = name
            row_cells[1].text = value
            row_cells[2].text = dtype
        
        # 设置表格样式
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # 模拟数据清单
    doc.add_heading('三、模拟数据清单（需特别标注）', level=2)
    doc.add_paragraph('以下数据为估算或专家评分数据，非直接统计数据，需在论文中明确标注：')
    
    for sim in simulated_data:
        doc.add_heading(f"（一）{sim['category']}", level=3)
        doc.add_paragraph(f"时间范围：{sim['year']}")
        doc.add_paragraph(f"估算方法：{sim['method']}")
        
        # 创建表格
        table = doc.add_table(rows=len(sim['data'])+1, cols=3)
        table.style = 'Table Grid'
        
        # 表头
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = '指标名称'
        hdr_cells[1].text = '数据范围/值'
        hdr_cells[2].text = '说明'
        
        # 数据行
        for i, (name, value, desc) in enumerate(sim['data']):
            row_cells = table.rows[i+1].cells
            row_cells[0].text = name
            row_cells[1].text = value
            row_cells[2].text = desc
        
        # 设置表格样式
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # 论文章节数据来源对照表
    doc.add_heading('四、论文章节数据来源对照', level=2)
    
    for chapter in chapter_data_map:
        doc.add_heading(f"（一）{chapter['chapter']}", level=3)
        
        # 创建表格
        table = doc.add_table(rows=len(chapter['sections'])+1, cols=3)
        table.style = 'Table Grid'
        
        # 表头
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = '章节名称'
        hdr_cells[1].text = '数据类型'
        hdr_cells[2].text = '数据来源'
        
        # 数据行
        for i, section in enumerate(chapter['sections']):
            row_cells = table.rows[i+1].cells
            row_cells[0].text = section['section']
            row_cells[1].text = section['data_type']
            row_cells[2].text = section['sources']
        
        # 设置表格样式
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # 数据来源汇总表
    doc.add_heading('五、数据来源汇总表', level=2)
    
    summary_table = doc.add_table(rows=7, cols=4)
    summary_table.style = 'Table Grid'
    
    summary_data = [
        ('数据类别', '时间范围', '数据来源', '可信度'),
        ('GDP总量', '2016-2025', '信宜市政府工作报告/统计公报', '★★★★★'),
        ('产业结构', '2021-2025', '信宜市统计公报', '★★★★★'),
        ('金融存贷款', '2016-2020', '信宜市政府工作报告/统计公报', '★★★★★'),
        ('涉农/制造业贷款', '2016-2020', '线性插值估算', '★★☆☆☆ [模拟]'),
        ('不可量化因子', '2016-2025', '专家评分', '★★★☆☆ [主观]'),
        ('2017年全部数据', '2017', '线性插值估算', '★★☆☆☆ [模拟]'),
    ]
    
    for i, row in enumerate(summary_data):
        for j, cell in enumerate(row):
            summary_table.rows[i].cells[j].text = cell
            summary_table.rows[i].cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # 学术规范建议
    doc.add_heading('六、学术规范建议', level=2)
    
    doc.add_heading('（一）模拟数据标注要求', level=3)
    doc.add_paragraph("""
1. 在论文中首次引用模拟数据时，需明确标注"[模拟]"或"[估算]"标识
2. 在脚注或附录中说明估算方法（如线性插值法）
3. 专家评分数据需说明评分标准和专家背景
    """)
    
    doc.add_heading('（二）参考文献格式', level=3)
    doc.add_paragraph("""
建议在论文中添加以下参考文献格式：
- 信宜市人民政府. (2017). 2016年信宜市政府工作报告[EB/OL]. http://www.xinyi.gov.cn.
- 信宜市统计局. (2020). 2019年信宜市国民经济和社会发展统计公报[EB/OL]. http://www.xinyi.gov.cn.
- 信宜市统计局. (2021). 2020年信宜市国民经济和社会发展统计公报[EB/OL]. http://www.xinyi.gov.cn.
    """)
    
    doc.add_heading('（三）数据使用注意事项', level=3)
    doc.add_paragraph("""
1. 2017年数据全部为模拟数据，建议在分析时特别说明
2. 不可量化因子得分存在主观性，建议进行敏感性分析
3. 建议通过实地调研获取更多细分领域真实数据，提升研究可信度
    """)
    
    # 结论
    doc.add_heading('七、结论', level=2)
    doc.add_paragraph("""
本报告对论文中2016-2025年数据来源进行了全面分析，主要结论如下：

1. **真实数据**：GDP总量、产业结构、金融存贷款等核心指标来自信宜市政府工作报告和统计公报，可信度高。

2. **模拟数据**：涉农贷款、制造业贷款、普惠金融贷款等细分数据为线性插值估算；2017年全部数据为模拟数据；不可量化因子得分为专家主观评分。

3. **建议**：在论文中明确标注模拟数据，说明估算方法，提升研究的学术严谨性。
    """)
    
    # 保存文档
    output_dir = r'd:\panze（用户分身）\user\trae\file'
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, '论文数据来源分析报告_2026.docx')
    doc.save(output_path)
    
    print(f"数据来源分析报告已保存至：{output_path}")
    return output_path

if __name__ == "__main__":
    create_data_source_report()