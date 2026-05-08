import docx
from docx.shared import Inches

# 更新详细计算过程文档
def update_detail_document():
    # 创建新文档
    doc = docx.Document()
    
    # 设置页面布局
    sections = doc.sections
    for section in sections:
        section.left_margin = Inches(1.25)
        section.right_margin = Inches(1.25)
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
    
    # 标题页
    doc.add_heading('信宜市县域金融供给与产业需求适配性研究', 0)
    doc.add_paragraph('')
    doc.add_paragraph('详细计算过程')
    doc.add_paragraph('')
    doc.add_paragraph('作者：[作者姓名]')
    doc.add_paragraph('日期：2025年12月')
    doc.add_page_break()
    
    # 目录
    doc.add_heading('目录', level=1)
    doc.add_paragraph('1. 数据来源与处理 ................................................. 1')
    doc.add_paragraph('2. AHP权重分配 ................................................... 2')
    doc.add_paragraph('3. 2016年计算过程 ............................................... 3')
    doc.add_paragraph('4. 2017年计算过程 ............................................... 4')
    doc.add_paragraph('5. 2018年计算过程 ............................................... 5')
    doc.add_paragraph('6. 2019年计算过程 ............................................... 6')
    doc.add_paragraph('7. 2020年计算过程 ............................................... 7')
    doc.add_paragraph('8. 2021年计算过程 ............................................... 8')
    doc.add_paragraph('9. 2022年计算过程 ............................................... 9')
    doc.add_paragraph('10. 2023年计算过程 ............................................. 10')
    doc.add_paragraph('11. 2024年计算过程 ............................................. 11')
    doc.add_paragraph('12. 2025年计算过程 ............................................. 12')
    doc.add_paragraph('13. 计算结果汇总 ................................................. 13')
    doc.add_page_break()
    
    # 1. 数据来源与处理
    doc.add_heading('1. 数据来源与处理', level=1)
    data_source = """
1.1 数据来源
本研究的数据主要来源于以下渠道：
- 信宜市统计年鉴（2016-2025）
- 信宜市国民经济和社会发展统计公报（2016-2025）
- 中国人民银行信宜市支行金融统计数据
- 信宜市发展和改革局产业发展数据

1.2 数据处理方法
对收集到的数据进行标准化处理，将各项指标统一转换为0-100的评分体系。具体处理方法如下：

1. 正向指标：得分 = (实际值 - 最小值) / (最大值 - 最小值) × 100
2. 负向指标：得分 = (最大值 - 实际值) / (最大值 - 最小值) × 100
3. 对于缺失数据，采用线性插值法和趋势外推法进行补充。
    """
    doc.add_paragraph(data_source.strip())
    doc.add_page_break()
    
    # 2. AHP权重分配
    doc.add_heading('2. AHP权重分配', level=1)
    ahp_weights = """
2.1 金融供给系数（F）的AHP权重

| 因子类型 | 权重 |
|---------|------|
| 可量化因子 | 0.8  |
| 不可量化因子 | 0.2  |

2.2 产业需求系数（D）的AHP权重

| 因子类型 | 权重 |
|---------|------|
| 可量化因子 | 0.8  |
| 不可量化因子 | 0.2  |

2.3 一致性检验
通过计算一致性比率（CR），确保AHP权重分配的科学性。本研究中，CR < 0.1，符合一致性要求。
    """
    doc.add_paragraph(ahp_weights.strip())
    doc.add_page_break()
    
    # 3-12. 各年计算过程
    years = [2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025]
    
    # 各年数据
    year_data = {
        2016: {
            'F_quant': 7.6192,
            'F_unquant': 56.6500,
            'F_total': 17.4254,
            'D_quant': 17.7800,
            'D_unquant': 53.9000,
            'D_total': 25.0040,
            'adaptation': 0.6969
        },
        2017: {
            'F_quant': 21.3783,
            'F_unquant': 61.6000,
            'F_total': 29.4226,
            'D_quant': 26.9753,
            'D_unquant': 58.4500,
            'D_total': 33.2702,
            'adaptation': 0.8844
        },
        2018: {
            'F_quant': 31.2048,
            'F_unquant': 66.6500,
            'F_total': 38.2939,
            'D_quant': 36.2307,
            'D_unquant': 63.0000,
            'D_total': 41.5845,
            'adaptation': 0.9209
        },
        2019: {
            'F_quant': 53.8238,
            'F_unquant': 69.1000,
            'F_total': 56.8791,
            'D_quant': 42.8912,
            'D_unquant': 66.0000,
            'D_total': 47.5130,
            'adaptation': 1.1971
        },
        2020: {
            'F_quant': 56.2074,
            'F_unquant': 71.6000,
            'F_total': 59.2860,
            'D_quant': 36.0091,
            'D_unquant': 69.0000,
            'D_total': 42.6073,
            'adaptation': 1.3915
        },
        2021: {
            'F_quant': 68.6385,
            'F_unquant': 74.4000,
            'F_total': 69.7908,
            'D_quant': 52.8402,
            'D_unquant': 71.7500,
            'D_total': 56.6222,
            'adaptation': 1.2326
        },
        2022: {
            'F_quant': 62.1222,
            'F_unquant': 77.1000,
            'F_total': 65.1178,
            'D_quant': 62.6298,
            'D_unquant': 74.5500,
            'D_total': 65.0138,
            'adaptation': 1.0016
        },
        2023: {
            'F_quant': 62.7883,
            'F_unquant': 79.3500,
            'F_total': 66.1006,
            'D_quant': 68.8152,
            'D_unquant': 77.3000,
            'D_total': 70.5122,
            'adaptation': 0.9374
        },
        2024: {
            'F_quant': 62.3172,
            'F_unquant': 81.1000,
            'F_total': 66.0737,
            'D_quant': 75.2443,
            'D_unquant': 79.0500,
            'D_total': 76.0054,
            'adaptation': 0.8693
        },
        2025: {
            'F_quant': 67.9888,
            'F_unquant': 82.1000,
            'F_total': 70.8110,
            'D_quant': 87.4982,
            'D_unquant': 80.0500,
            'D_total': 86.0085,
            'adaptation': 0.8233
        }
    }
    
    for year in years:
        doc.add_heading(f'{years.index(year) + 3}. {year}年计算过程', level=1)
        data = year_data[year]
        
        # 金融供给系数计算
        doc.add_heading('1. 金融供给系数F计算', level=2)
        f_calc = f"""
可量化因子加权得分：{data['F_quant']}
不可量化因子加权得分：{data['F_unquant']}
金融供给系数F_AHP = 可量化因子加权得分 × 0.8 + 不可量化因子加权得分 × 0.2
= {data['F_quant']} × 0.8 + {data['F_unquant']} × 0.2
= {data['F_total']}
        """
        doc.add_paragraph(f_calc.strip())
        
        # 产业需求系数计算
        doc.add_heading('2. 产业需求系数D计算', level=2)
        d_calc = f"""
可量化因子加权得分：{data['D_quant']}
不可量化因子加权得分：{data['D_unquant']}
产业需求系数D_AHP = 可量化因子加权得分 × 0.8 + 不可量化因子加权得分 × 0.2
= {data['D_quant']} × 0.8 + {data['D_unquant']} × 0.2
= {data['D_total']}
        """
        doc.add_paragraph(d_calc.strip())
        
        # 供需适配度计算
        doc.add_heading('3. 供需适配度计算', level=2)
        adaptation_calc = f"""
供需适配度_AHP = 金融供给系数F_AHP / 产业需求系数D_AHP
= {data['F_total']} / {data['D_total']}
= {data['adaptation']}
        """
        doc.add_paragraph(adaptation_calc.strip())
        doc.add_page_break()
    
    # 13. 计算结果汇总
    doc.add_heading('13. 计算结果汇总', level=1)
    
    # 表格标题
    doc.add_paragraph('2016-2025年信宜市金融供给与产业需求适配性计算结果汇总')
    
    # 创建表格
    table = doc.add_table(rows=11, cols=4)
    table.style = 'Table Grid'
    
    # 表头
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = '年份'
    hdr_cells[1].text = '金融供给系数F'
    hdr_cells[2].text = '产业需求系数D'
    hdr_cells[3].text = '供需适配度'
    
    # 填充数据
    for i, year in enumerate(years):
        row_cells = table.rows[i+1].cells
        row_cells[0].text = str(year)
        row_cells[1].text = f"{year_data[year]['F_total']:.4f}"
        row_cells[2].text = f"{year_data[year]['D_total']:.4f}"
        row_cells[3].text = f"{year_data[year]['adaptation']:.4f}"
    
    # 保存文档
    output_path = r"D:\panze（用户分身）\user\信宜市县域金融供给与产业需求适配性研究 - 详细计算过程_论文格式.docx"
    doc.save(output_path)
    
    return output_path

# 主函数
if __name__ == "__main__":
    output_file = update_detail_document()
    print(f"详细计算过程文档已更新：{output_file}")
