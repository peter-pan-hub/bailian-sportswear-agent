#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成信宜市模型因子重构方案报告"""
from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os

doc = Document()

# ===== 标题 =====
title = doc.add_heading('信宜市金融供给与产业需求适配性模型\n因子重构方案', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph(
    '基于公开可验证数据的因子替换方案',
    style='Subtitle'
).alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph(f'生成日期：2026年4月29日')

# ===== 一、背景与动机 =====
doc.add_heading('一、重构背景与动机', level=1)

doc.add_paragraph(
    '原模型中部分因子使用模拟/估算数据，包括金融供给侧的涉农贷款占比、制造业贷款占比、'
    '普惠金融贷款占比，以及产业需求侧的规上工业总产值、工业投资、企业数量、就业人数等7个因子。'
    '为确保研究的科学性和可重复性，现决定删除上述7个模拟数据因子，改用全面公开可获取的官方数据因子。'
)

doc.add_paragraph('本次重构的核心原则：')
items = [
    '所有因子数据必须来自公开可验证的官方渠道',
    '严禁使用任何模拟、估算或插值数据',
    '优先使用信宜市人民政府网统计公报、茂名市统计局等权威来源',
    '确保数据的可重复性和可追溯性',
]
for item in items:
    doc.add_paragraph(item, style='List Bullet')

# ===== 二、删除因子 =====
doc.add_heading('二、删除的因子', level=1)

doc.add_heading('2.1 金融供给侧删除因子（3个）', level=2)
table = doc.add_table(rows=4, cols=3)
table.style = 'Light Grid Accent 1'
hdr = table.rows[0].cells
hdr[0].text = '因子名称'
hdr[1].text = '原权重'
hdr[2].text = '删除原因'
data = [
    ('F4_涉农贷款占比', '12.01%', '数据无法公开获取，原数据为模拟'),
    ('F5_制造业贷款占比', '6.80%', '数据无法公开获取，原数据为模拟'),
    ('F6_普惠金融贷款占比', '12.01%', '数据无法公开获取，原数据为模拟'),
]
for i, (name, w, reason) in enumerate(data):
    row = table.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = reason

doc.add_paragraph('小计删除权重：30.82%')

doc.add_heading('2.2 产业需求侧删除因子（4个）', level=2)
table2 = doc.add_table(rows=5, cols=3)
table2.style = 'Light Grid Accent 1'
hdr2 = table2.rows[0].cells
hdr2[0].text = '因子名称'
hdr2[1].text = '原权重'
hdr2[2].text = '删除原因'
data2 = [
    ('D5_规上工业总产值', '11.33%', '用户要求删除'),
    ('D6_工业投资', '4.05%', '用户要求删除，原数据为模拟'),
    ('D7_企业数量', '19.31%', '原数据为模拟估算'),
    ('D8_就业人数', '11.33%', '原数据为模拟估算'),
]
for i, (name, w, reason) in enumerate(data2):
    row = table2.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = reason

doc.add_paragraph('小计删除权重：46.02%')

# ===== 三、新因子方案 =====
doc.add_heading('三、新增替代因子方案', level=1)

doc.add_heading('3.1 金融供给侧新增因子', level=2)
table3 = doc.add_table(rows=4, cols=4)
table3.style = 'Light Grid Accent 1'
hdr3 = table3.rows[0].cells
hdr3[0].text = '新因子名称'
hdr3[1].text = '新权重'
hdr3[2].text = '经济含义'
hdr3[3].text = '数据来源'
data3 = [
    ('F4_住户存款占比', '10.00%', '住户存款/总存款，反映居民财富积累水平', '聚汇数据/信宜统计公报'),
    ('F5_贷款余额/GDP比', '12.00%', '贷款/GDP，反映金融深化程度', '信宜市人民政府网统计公报'),
    ('F6_存贷差增长率', '8.80%', '存款-贷款差额年度变化，反映金融资源配置效率', '信宜市人民政府网统计公报'),
]
for i, (name, w, meaning, source) in enumerate(data3):
    row = table3.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = meaning
    row[3].text = source

doc.add_heading('3.2 产业需求侧新增因子', level=2)
table4 = doc.add_table(rows=5, cols=4)
table4.style = 'Light Grid Accent 1'
hdr4 = table4.rows[0].cells
hdr4[0].text = '新因子名称'
hdr4[1].text = '新权重'
hdr4[2].text = '经济含义'
hdr4[3].text = '数据来源'
data4 = [
    ('D5_社会消费品零售总额', '15.00%', '反映消费需求规模', '信宜市人民政府网统计公报'),
    ('D6_地方一般公共预算收入', '12.00%', '反映政府财政实力和经济发展质量', '信宜市人民政府网统计公报'),
    ('D7_人均GDP', '10.00%', '反映综合经济发展水平', '统计公报（GDP/常住人口）'),
    ('D8_农林牧渔业总产值', '9.00%', '反映第一产业需求（信宜为农业大市）', '信宜市人民政府网统计公报'),
]
for i, (name, w, meaning, source) in enumerate(data4):
    row = table4.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = meaning
    row[3].text = source

# ===== 四、完整模型结构 =====
doc.add_heading('四、完整新模型因子权重结构', level=1)

doc.add_heading('4.1 金融供给系数F', level=2)
table5 = doc.add_table(rows=7, cols=4)
table5.style = 'Light Grid Accent 1'
hdr5 = table5.rows[0].cells
hdr5[0].text = '因子名称'
hdr5[1].text = '权重'
hdr5[2].text = '数据类型'
hdr5[3].text = '数据来源'
data5 = [
    ('F1_贷款余额', '35.37%', '公开数据', '统计公报/聚汇数据'),
    ('F2_存贷比', '12.01%', '公开数据', '统计公报计算'),
    ('F3_贷款增长率', '21.81%', '公开数据', '统计公报计算'),
    ('F4_住户存款占比', '10.00%', '公开数据', '聚汇数据/统计公报'),
    ('F5_贷款余额/GDP比', '12.00%', '公开数据', '统计公报计算'),
    ('F6_存贷差增长率', '8.80%', '公开数据', '统计公报计算'),
]
for i, (name, w, dtype, source) in enumerate(data5):
    row = table5.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = dtype
    row[3].text = source

doc.add_heading('4.2 产业需求系数D', level=2)
table6 = doc.add_table(rows=9, cols=4)
table6.style = 'Light Grid Accent 1'
hdr6 = table6.rows[0].cells
hdr6[0].text = '因子名称'
hdr6[1].text = '权重'
hdr6[2].text = '数据类型'
hdr6[3].text = '数据来源'
data6 = [
    ('D1_GDP', '29.74%', '公开数据', '统计公报'),
    ('D2_GDP增长率', '11.33%', '公开数据', '统计公报'),
    ('D3_第二产业占比', '6.45%', '公开数据', '统计公报'),
    ('D4_第三产业占比', '6.45%', '公开数据', '统计公报'),
    ('D5_社会消费品零售总额', '15.00%', '公开数据', '统计公报'),
    ('D6_地方一般公共预算收入', '12.00%', '公开数据', '统计公报'),
    ('D7_人均GDP', '10.00%', '公开数据', '统计公报计算'),
    ('D8_农林牧渔业总产值', '9.00%', '公开数据', '统计公报'),
]
for i, (name, w, dtype, source) in enumerate(data6):
    row = table6.rows[i+1].cells
    row[0].text = name
    row[1].text = w
    row[2].text = dtype
    row[3].text = source

# ===== 五、公开数据验证结果 =====
doc.add_heading('五、公开数据采集验证结果', level=1)

doc.add_paragraph('以下为实际从信宜市人民政府网采集到的2024年公开数据，验证新因子数据可获取性：')

table7 = doc.add_table(rows=9, cols=3)
table7.style = 'Light Grid Accent 1'
hdr7 = table7.rows[0].cells
hdr7[0].text = '数据项'
hdr7[1].text = '2024年实际值'
hdr7[2].text = '对应新因子'
data7 = [
    ('GDP总量', '578.42亿元', 'D1_GDP'),
    ('GDP增长率', '3.0%', 'D2_GDP增长率'),
    ('金融机构存款余额', '588.46亿元（增长3.9%）', 'F1_贷款/F2_存贷比'),
    ('金融机构贷款余额', '371.39亿元（增长4.8%）', 'F1_贷款/F2_存贷比'),
    ('社会消费品零售总额', '246.36亿元（增长0.5%）', 'D5_社会消费品零售总额'),
    ('地方一般公共预算收入', '14.02亿元（增长6.7%）', 'D6_地方一般公共预算收入'),
    ('人均GDP', '55915元（增长2.7%）', 'D7_人均GDP'),
    ('农林牧渔业总产值', '260.89亿元（增长2.0%）', 'D8_农林牧渔业总产值'),
]
for i, (name, val, factor) in enumerate(data7):
    row = table7.rows[i+1].cells
    row[0].text = name
    row[1].text = val
    row[2].text = factor

doc.add_paragraph(
    '数据来源：信宜市人民政府网《2024年信宜市国民经济和社会发展统计公报》'
    '及《2024年1-12月信宜市主要经济指标运行情况》',
)

# ===== 六、新旧对比 =====
doc.add_heading('六、新旧模型对比', level=1)

table8 = doc.add_table(rows=6, cols=4)
table8.style = 'Light Grid Accent 1'
hdr8 = table8.rows[0].cells
hdr8[0].text = '对比维度'
hdr8[1].text = '原有模型'
hdr8[2].text = '新模型'
hdr8[3].text = '改进'
data8 = [
    ('数据性质', '7个因子使用模拟/估算数据', '全部因子使用公开可验证数据', '根本性改进'),
    ('金融供给因子', '涉农贷款、制造业贷款、普惠金融贷款\n（不可公开获取）', '住户存款占比、贷款/GDP比、存贷差增长率\n（全部可从统计公报获取）', '公开透明'),
    ('产业需求因子', '规上工业总产值、工业投资、企业数量、就业人数\n（部分为模拟数据）', '社会消费品零售总额、财政收入、人均GDP、农业总产值\n（全部可从统计公报获取）', '公开透明'),
    ('数据来源', '部分依赖专家估算', '100%政府统计公报/央行', '权威可靠'),
    ('可重复性', '低（依赖专家判断）', '高（任何研究者可复现）', '科学规范'),
]
for i, (name, old, new, improve) in enumerate(data8):
    row = table8.rows[i+1].cells
    row[0].text = name
    row[1].text = old
    row[2].text = new
    row[3].text = improve

# ===== 七、公开数据源清单 =====
doc.add_heading('七、公开数据源清单', level=1)

data_sources = [
    ('信宜市人民政府网-统计公报',
     'http://www.xinyi.gov.cn/zwgk/tjsj/',
     '年度统计公报、主要经济指标运行情况',
     'GDP、存款余额、贷款余额、农业总产值、工业数据、财政收入、社消零售总额等'),
    ('聚汇数据（茂名统计局源）',
     'https://m.gotohui.com/deposit/dldata-909',
     '信宜市历年金融存款贷款详细数据',
     '存款余额、贷款余额、住户存款余额（1950-2024年完整数据）'),
    ('广东省统计局',
     'http://stats.gd.gov.cn/',
     '广东省及各地市统计数据',
     '宏观统计数据、普查数据'),
    ('信宜市政府工作报告',
     'http://www.xinyi.gov.cn/zwgk/zfxxgk/zfxxgkml/zfgzbg/',
     '年度政府工作报告',
     '最新经济发展数据、政策导向'),
]

table9 = doc.add_table(rows=len(data_sources)+1, cols=4)
table9.style = 'Light Grid Accent 1'
hdr9 = table9.rows[0].cells
hdr9[0].text = '数据源名称'
hdr9[1].text = '访问地址'
hdr9[2].text = '说明'
hdr9[3].text = '可获取数据'
for i, (name, url, desc, data_list) in enumerate(data_sources):
    row = table9.rows[i+1].cells
    row[0].text = name
    row[1].text = url
    row[2].text = desc
    row[3].text = data_list

# ===== 八、后续工作建议 =====
doc.add_heading('八、后续工作建议', level=1)

suggestions = [
    '重新采集所有新因子的2016-2024年完整历史数据，构建年度数据库',
    '使用AHP方法重新计算新因子权重（原权重仅作参考，需重新专家打分确定）',
    '更新AHP计算脚本（ahp_analysis_2016_2025.py），替换原有因子代码',
    '重新计算2016-2025年金融供给系数F和产业需求系数D',
    '更新供需适配度分析和趋势图表',
    '在论文中明确标注所有数据来源，增加数据可靠性论证',
]
for s in suggestions:
    doc.add_paragraph(s, style='List Bullet')

# 保存
output_dir = r'd:\panze（用户分身）\user\trae\file'
os.makedirs(output_dir, exist_ok=True)
output_path = os.path.join(output_dir, '信宜市模型因子重构方案_20260429.docx')
doc.save(output_path)
print(f"报告已保存至：{output_path}")
