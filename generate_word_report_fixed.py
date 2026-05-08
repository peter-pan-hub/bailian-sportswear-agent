import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import pandas as pd
import os
from datetime import datetime

def add_formatted_paragraph(doc, text, bold_parts=None):
    """添加格式化的段落，可以指定哪些部分加粗"""
    para = doc.add_paragraph()
    if bold_parts is None:
        para.add_run(text)
    else:
        # 简单实现：如果整个文本都需要加粗
        if bold_parts == 'all':
            run = para.add_run(text)
            run.bold = True
        else:
            # 这里可以扩展为更复杂的格式控制
            para.add_run(text)
    return para

def create_word_report():
    # 文件路径
    excel_path = r"D:\panze（用户分身）\user\trae\供需适配度分析结果.xlsx"
    scatter_plot_path = r"D:\panze（用户分身）\user\trae\供需散点图回归.png"
    matrix_plot_path = r"D:\panze（用户分身）\user\trae\适配度诊断矩阵.png"
    output_path = r"D:\panze（用户分身）\user\trae\供需适配度分析报告.docx"
    
    # 检查文件是否存在
    if not os.path.exists(excel_path):
        print(f"Excel文件不存在: {excel_path}")
        return None
    if not os.path.exists(scatter_plot_path):
        print(f"散点图文件不存在: {scatter_plot_path}")
    if not os.path.exists(matrix_plot_path):
        print(f"诊断矩阵文件不存在: {matrix_plot_path}")
    
    # 读取Excel数据
    try:
        raw_df = pd.read_excel(excel_path, sheet_name='原始数据')
        elasticity_df = pd.read_excel(excel_path, sheet_name='弹性系数')
        diagnosis_df = pd.read_excel(excel_path, sheet_name='诊断矩阵')
        print("成功读取Excel数据")
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return None
    
    # 创建Word文档
    doc = docx.Document()
    
    # ========== 1. 封面 ==========
    # 添加标题
    title = doc.add_heading('信宜市金融供给与产业需求适配度分析报告', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加副标题
    subtitle = doc.add_paragraph('（2016-2025年数据分析）')
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].bold = True
    
    # 添加空行
    doc.add_paragraph()
    
    # 添加单位信息
    unit_info = doc.add_paragraph('分析单位：经济研究团队')
    unit_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加日期
    date_str = datetime.now().strftime('%Y年%m月%d日')
    date_para = doc.add_paragraph(f'报告日期：{date_str}')
    date_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 添加分页符
    doc.add_page_break()
    
    # ========== 2. 摘要 ==========
    doc.add_heading('摘 要', 1)
    
    summary_text = """本报告基于层次分析法（AHP）构建的信宜市金融供给系数（F）与产业需求系数（D）指标体系，对2016-2025年的供需适配度进行深入分析。主要发现如下：

1. 整体适配性良好：皮尔逊相关系数 r=0.8559（P<0.05），表明金融供给与产业需求高度同向变动，适配性较好。

2. 发展阶段特征明显：
   - 2016-2018年：发展滞后区（第三象限），金融供给与产业需求均低于平均水平。
   - 2019-2020年：资金冗余/错配区（第四象限），金融供给高于平均但产业需求不足。
   - 2021-2025年：良性互动区（第一象限），金融供给与产业需求均高于平均水平，形成良性互动。

3. 弹性系数波动较大：平均弹性系数 E_avg=0.7876，整体反应适中，但个别年份（如2019年E=3.40）存在供给过度反应风险。

4. 政策启示：建议建立金融供给动态调节机制，优化资源配置，巩固良性互动态势，防范金融风险。"""
    
    doc.add_paragraph(summary_text)
    
    # 添加分页符
    doc.add_page_break()
    
    # ========== 3. 数据概况 ==========
    doc.add_heading('一、数据概况', 1)
    
    # 创建数据概况段落
    para = doc.add_paragraph()
    para.add_run('分析期间：').bold = True
    para.add_run(f"{raw_df['年份'].min()}年 - {raw_df['年份'].max()}年\n")
    
    para.add_run('数据点数：').bold = True
    para.add_run(f"{len(raw_df)}\n")
    
    para.add_run('金融供给系数F范围：').bold = True
    para.add_run(f"{raw_df['金融供给系数F'].min():.2f} - {raw_df['金融供给系数F'].max():.2f}\n")
    
    para.add_run('产业需求系数D范围：').bold = True
    para.add_run(f"{raw_df['产业需求系数D'].min():.2f} - {raw_df['产业需求系数D'].max():.2f}\n")
    
    para.add_run('供需适配度A范围：').bold = True
    para.add_run(f"{raw_df['供需适配度A'].min():.3f} - {raw_df['供需适配度A'].max():.3f}\n")
    
    # 添加原始数据表格
    doc.add_heading('表1：2016-2025年原始数据', 2)
    
    # 创建表格
    table = doc.add_table(rows=len(raw_df)+1, cols=4)
    table.style = 'Light Grid Accent 1'
    
    # 设置表头
    headers = ['年份', '金融供给系数F', '产业需求系数D', '供需适配度A']
    for i, header in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
    
    # 填充数据
    for idx, row in raw_df.iterrows():
        table.cell(idx+1, 0).text = str(row['年份'])
        table.cell(idx+1, 1).text = f"{row['金融供给系数F']:.4f}"
        table.cell(idx+1, 2).text = f"{row['产业需求系数D']:.4f}"
        table.cell(idx+1, 3).text = f"{row['供需适配度A']:.4f}"
    
    doc.add_paragraph()
    
    # ========== 4. 相关性检验结果 ==========
    doc.add_heading('二、相关性检验结果', 1)
    
    corr_text = """1. 散点图与一元线性回归
   - 回归方程：F = 0.8144D + 9.6070
   - 判定系数 R² = 0.7324

2. 皮尔逊相关系数
   - 相关系数 r = 0.8559
   - P值 = 0.0016 (P < 0.05，相关性显著)
   - 解读：r > 0.7，属于高度同向变动，表明金融供给与产业需求适配性较好。

3. 回归分析图表"""
    
    doc.add_paragraph(corr_text)
    
    # 添加散点图
    if os.path.exists(scatter_plot_path):
        doc.add_paragraph('图1：金融供给与产业需求散点图及线性回归')
        doc.add_picture(scatter_plot_path, width=Inches(6))
        last_paragraph = doc.paragraphs[-1]
        last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph()
    
    # ========== 5. 弹性系数分析 ==========
    doc.add_heading('三、弹性系数分析', 1)
    
    elasticity_text = """弹性系数反映了金融供给对产业需求变化的反应程度，计算公式为：

E = (ΔF/F) / (ΔD/D)

其中：
- E < 0.5：供给对需求反应迟钝
- 0.5 ≤ E ≤ 2：供给对需求反应适中
- E > 2：供给过度反应，易形成泡沫
- E < 0：供给与需求反向变动"""
    
    doc.add_paragraph(elasticity_text)
    
    # 添加弹性系数表格
    doc.add_heading('表2：年度弹性系数分析', 2)
    
    # 创建弹性系数表格
    elasticity_table = doc.add_table(rows=len(elasticity_df)+1, cols=3)
    elasticity_table.style = 'Light Grid Accent 1'
    
    # 设置表头
    elasticity_headers = ['年份', '弹性系数E', '解读']
    for i, header in enumerate(elasticity_headers):
        cell = elasticity_table.cell(0, i)
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
    
    # 填充数据
    row_count = 1
    for idx, row in elasticity_df.iterrows():
        if pd.notna(row['弹性系数E']):
            year = row['年份']
            E = row['弹性系数E']
            
            if E < 0:
                interpretation = "供给与需求反向变动"
            elif E < 0.5:
                interpretation = "供给对需求反应迟钝"
            elif E <= 2:
                interpretation = "供给对需求反应适中"
            else:
                interpretation = "供给过度反应，易形成泡沫"
            
            elasticity_table.cell(row_count, 0).text = str(year)
            elasticity_table.cell(row_count, 1).text = f"{E:.4f}"
            elasticity_table.cell(row_count, 2).text = interpretation
            row_count += 1
    
    # 如果有些行没有数据，调整表格大小
    if row_count < len(elasticity_df) + 1:
        # 删除多余的行
        for i in range(len(elasticity_df) + 1 - row_count):
            elasticity_table._tbl.remove(elasticity_table.rows[-1]._tr)
    
    # 计算平均弹性系数
    valid_E = elasticity_df['弹性系数E'].dropna()
    if len(valid_E) > 0:
        avg_E = valid_E.mean()
        
        avg_para = doc.add_paragraph()
        avg_para.add_run(f'平均弹性系数 E_avg = {avg_E:.4f}\n').bold = True
        
        if avg_E < 0:
            avg_interpretation = "整体上供给与需求反向变动"
        elif avg_E < 0.5:
            avg_interpretation = "整体上供给对需求反应迟钝"
        elif avg_E <= 2:
            avg_interpretation = "整体上供给对需求反应适中"
        else:
            avg_interpretation = "整体上供给过度反应，易形成泡沫"
        
        avg_para.add_run(f'整体解读：{avg_interpretation}')
    
    doc.add_paragraph()
    
    # ========== 6. 适配度类型诊断矩阵分析 ==========
    doc.add_heading('四、适配度类型诊断矩阵分析', 1)
    
    matrix_text = """以金融供给系数（F）和产业需求系数（D）的均值为界，划分为"高/低"两档，构建四象限诊断矩阵：

1. 第一象限：高F、高D → 良性互动区
2. 第二象限：低F、高D → 供给短板区
3. 第三象限：低F、低D → 发展滞后区
4. 第四象限：高F、低D → 资金冗余/错配区

划分标准：
- 金融供给系数F平均值：53.92
- 产业需求系数D平均值：54.41"""
    
    doc.add_paragraph(matrix_text)
    
    # 添加诊断矩阵图
    if os.path.exists(matrix_plot_path):
        doc.add_paragraph('图2：供需适配度类型诊断矩阵')
        doc.add_picture(matrix_plot_path, width=Inches(6))
        last_paragraph = doc.paragraphs[-1]
        last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph()
    
    # 添加象限分布表格
    doc.add_heading('表3：四象限年份分布', 2)
    
    # 统计各象限分布
    quadrant_counts = diagnosis_df['象限'].value_counts()
    
    # 创建表格，最多5行（表头+4个象限）
    quadrant_table = doc.add_table(rows=5, cols=4)
    quadrant_table.style = 'Light Grid Accent 1'
    
    # 设置表头
    quadrant_headers = ['象限', '特征', '诊断结论', '包含年份']
    for i, header in enumerate(quadrant_headers):
        cell = quadrant_table.cell(0, i)
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
    
    # 定义象限信息
    quadrant_info = {
        '第一象限': ('高F、高D', '良性互动区'),
        '第二象限': ('低F、高D', '供给短板区'),
        '第三象限': ('低F、低D', '发展滞后区'),
        '第四象限': ('高F、低D', '资金冗余/错配区')
    }
    
    # 填充数据
    row_idx = 1
    for quadrant in ['第一象限', '第二象限', '第三象限', '第四象限']:
        if quadrant in quadrant_counts:
            years = diagnosis_df[diagnosis_df['象限'] == quadrant]['年份'].tolist()
            year_str = ', '.join([str(year) for year in years])
            
            quadrant_table.cell(row_idx, 0).text = quadrant
            quadrant_table.cell(row_idx, 1).text = quadrant_info[quadrant][0]
            quadrant_table.cell(row_idx, 2).text = quadrant_info[quadrant][1]
            quadrant_table.cell(row_idx, 3).text = year_str
            
            row_idx += 1
    
    doc.add_paragraph()
    
    # ========== 7. 关键发现与政策启示 ==========
    doc.add_heading('五、关键发现与政策启示', 1)
    
    findings_text = """基于上述分析，得出以下关键发现与政策启示：

1. 整体适配性良好但存在波动
   - 金融供给与产业需求高度相关（r=0.8559），整体协调性较好。
   - 弹性系数波动较大，反映政策或市场冲击下的不稳定性，需建立金融供给动态调节机制。

2. 发展阶段特征明显
   - 早期（2016-2018年）：发展滞后区，需同步提升金融供给与产业需求水平。
   - 中期（2019-2020年）：资金冗余/错配区，需优化金融资源配置，防止资金空转。
   - 近期（2021-2025年）：良性互动区，应维持当前良性互动态势，防范过度金融化。

3. 政策建议
   - 短期：关注弹性系数异常年份（如2019、2020），建立风险预警机制。
   - 中期：优化资金配置，引导金融资源向实体经济有效领域流动。
   - 长期：推动金融与产业深度协同发展，巩固良性互动态势。"""
    
    doc.add_paragraph(findings_text)
    
    # ========== 8. 附件说明 ==========
    doc.add_heading('六、附件说明', 1)
    
    attachment_text = """本报告生成的分析文件清单：

1. 数据文件
   - 供需适配度分析结果.xlsx：包含原始数据、弹性系数、诊断矩阵三个工作表

2. 可视化图表
   - 供需散点图回归.png：金融供给与产业需求散点图及线性回归线
   - 适配度诊断矩阵.png：四象限诊断矩阵图

3. 分析脚本
   - supply_demand_analysis.py：完整的供需适配度分析脚本
   - generate_word_report_fixed.py：本报告生成脚本

4. 存储位置
   - 所有文件均保存在：D:\\panze（用户分身）\\user\\trae\\"""
    
    doc.add_paragraph(attachment_text)
    
    # ========== 9. 保存文档 ==========
    try:
        doc.save(output_path)
        print(f"Word报告已成功生成：{output_path}")
        
        # 获取文档信息
        file_size = os.path.getsize(output_path) / 1024  # KB
        
        return output_path, file_size
    except Exception as e:
        print(f"保存Word文档时出错：{e}")
        return None, None

if __name__ == "__main__":
    print("开始生成供需适配度分析Word报告...")
    report_path, file_size = create_word_report()
    if report_path:
        print(f"\n报告生成完成！")
        print(f"文件路径：{report_path}")
        print(f"文件大小：{file_size:.1f} KB")
    else:
        print("报告生成失败！")