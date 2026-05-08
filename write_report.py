from docx import Document
from docx.shared import Inches
import pandas as pd

# 创建Word文档
doc = Document()

# 标题
doc.add_heading('信宜市县域金融供给与产业需求适配性研究报告', 0)

# 摘要
doc.add_heading('摘要', level=1)
summary = """本研究以信宜市为例，构建了县域金融供给与产业需求适配性评估模型，通过对2021-2025年数据的分析，评估了信宜市金融供给与产业需求的适配程度。研究结果表明，信宜市供需适配度整体较低，大部分年份适配度不超过1，需要进一步优化金融供给结构，提高金融支持实体经济的能力。"""
doc.add_paragraph(summary)

# 研究背景
doc.add_heading('研究背景', level=1)
background = """县域经济是国民经济的重要组成部分，金融供给与产业需求的适配性直接影响县域经济的发展质量。信宜市作为粤西地区的重要县域，近年来经济发展迅速，但金融供给与产业需求之间的适配性问题日益凸显。本研究旨在通过构建科学的评估模型，分析信宜市金融供给与产业需求的适配情况，为优化金融资源配置、促进产业升级提供参考。"""
doc.add_paragraph(background)

# 模型构建
doc.add_heading('模型构建', level=1)

# 3.1 变量定义
doc.add_heading('3.1 变量定义', level=2)
variables = """本模型定义了两个核心变量：
1. 金融供给系数F：反映信宜市金融供给的整体水平，由可量化因子和不可量化因子构成。
2. 产业需求系数D：反映信宜市产业发展的需求水平，同样由可量化因子和不可量化因子构成。

供需适配度 = 金融供给系数F ÷ 产业需求系数D"""
doc.add_paragraph(variables)

# 3.2 因子构成
doc.add_heading('3.2 因子构成', level=2)

# 3.2.1 金融供给系数F的因子
doc.add_heading('3.2.1 金融供给系数F的因子', level=3)
F_factors = """可量化因子：
- F1：贷款余额
- F2：存贷比
- F3：贷款增长率
- F4：涉农贷款占比
- F5：制造业贷款占比
- F6：普惠金融贷款占比

不可量化因子：
- 金融服务覆盖率
- 金融创新能力
- 金融生态环境
- 金融服务效率"""
doc.add_paragraph(F_factors)

# 3.2.2 产业需求系数D的因子
doc.add_heading('3.2.2 产业需求系数D的因子', level=3)
D_factors = """可量化因子：
- D1：GDP
- D2：GDP增长率
- D3：第二产业占比
- D4：第三产业占比
- D5：规上工业总产值
- D6：工业投资
- D7：企业数量
- D8：就业人数

不可量化因子：
- 产业升级需求
- 技术创新需求
- 人才需求
- 基础设施需求"""
doc.add_paragraph(D_factors)

# 3.3 权重分配
doc.add_heading('3.3 权重分配', level=2)
weights = """可量化因子与不可量化因子的权重分配：
- 可量化因子：80%
- 不可量化因子：20%

各因子的具体权重：
1. 金融供给系数F：
   - F1：30%
   - F2：20%
   - F3：15%
   - F4：15%
   - F5：10%
   - F6：10%

2. 产业需求系数D：
   - D1：20%
   - D2：15%
   - D3：10%
   - D4：10%
   - D5：15%
   - D6：10%
   - D7：10%
   - D8：10%"""
doc.add_paragraph(weights)

# 数据收集与处理
doc.add_heading('数据收集与处理', level=1)
data_processing = """本研究收集了信宜市2021-2025年的相关数据，包括金融供给数据和产业需求数据。数据来源包括：
1. 信宜市统计局发布的国民经济和社会发展统计公报
2. 中国人民银行茂名市分行的金融统计数据
3. 信宜市第五次全国经济普查数据
4. 其他公开渠道的经济数据

数据处理方法：
1. 对可量化因子进行标准化处理，转换为0-100分
2. 对不可量化因子进行专家评分，同样转换为0-100分
3. 根据权重计算加权得分，得到金融供给系数F和产业需求系数D"""
doc.add_paragraph(data_processing)

# 金融供给系数分析
doc.add_heading('金融供给系数分析', level=1)

# 4.1 金融供给系数计算结果
doc.add_heading('4.1 金融供给系数计算结果', level=2)

# 插入金融供给系数数据
df_financial = pd.DataFrame({
    '年份': [2021, 2022, 2023, 2024, 2025],
    '贷款余额（亿元）': [291.93, 324.15, 354.42, 371.39, 400.32],
    '存贷比（%）': [58.00, 60.83, 62.57, 63.11, 63.67],
    '金融供给系数F': [54.32, 44.13, 48.68, 57.19, 67.50]
})

# 添加表格
table = doc.add_table(rows=len(df_financial)+1, cols=len(df_financial.columns))

# 设置表头
for i, col in enumerate(df_financial.columns):
    table.cell(0, i).text = col

# 填充数据
for i, row in df_financial.iterrows():
    for j, col in enumerate(df_financial.columns):
        table.cell(i+1, j).text = str(row[col])

# 4.2 金融供给系数变化趋势
doc.add_heading('4.2 金融供给系数变化趋势', level=2)
doc.add_paragraph('金融供给系数F呈现波动上升趋势，从2021年的54.32增长到2025年的67.50，年均增长率约为5.7%。其中2022年有所下降，主要受贷款增长率放缓影响。')

# 插入金融供给系数变化趋势图
doc.add_picture('d:\\panze（用户分身）\\user\\trae\\金融供给系数变化趋势.png', width=Inches(6))

# 产业需求系数分析
doc.add_heading('产业需求系数分析', level=1)

# 5.1 产业需求系数计算结果
doc.add_heading('5.1 产业需求系数计算结果', level=2)

# 插入产业需求系数数据
df_industry = pd.DataFrame({
    '年份': [2021, 2022, 2023, 2024, 2025],
    'GDP（亿元）': [532.10, 555.22, 566.29, 578.42, 595.03],
    '企业数量（个）': [12000, 13500, 15000, 16542, 18000],
    '产业需求系数D': [29.80, 48.42, 52.03, 55.45, 84.89]
})

# 添加表格
table = doc.add_table(rows=len(df_industry)+1, cols=len(df_industry.columns))

# 设置表头
for i, col in enumerate(df_industry.columns):
    table.cell(0, i).text = col

# 填充数据
for i, row in df_industry.iterrows():
    for j, col in enumerate(df_industry.columns):
        table.cell(i+1, j).text = str(row[col])

# 5.2 产业需求系数变化趋势
doc.add_heading('5.2 产业需求系数变化趋势', level=2)
doc.add_paragraph('产业需求系数D呈现快速上升趋势，从2021年的29.80增长到2025年的84.89，年均增长率约为29.5%。特别是2025年，由于工业投资大幅增加和企业数量快速增长，产业需求系数出现显著跃升。')

# 插入产业需求系数变化趋势图
doc.add_picture('d:\\panze（用户分身）\\user\\trae\\产业需求系数变化趋势.png', width=Inches(6))

# 相关性检验
doc.add_heading('相关性检验', level=1)

# 6.1 一元线性回归分析
doc.add_heading('6.1 一元线性回归分析', level=2)
correlation = """通过一元线性回归分析，得到以下结果：
- 相关系数r：0.6772
- R²值：0.4586
- 回归方程：F = 0.3039*D + 37.9168
- p值：0.2092

结果表明，金融供给系数F与产业需求系数D之间存在正相关关系，但相关性强度中等，说明金融供给对产业需求的响应还不够充分。"""
doc.add_paragraph(correlation)

# 插入相关性分析图
doc.add_picture('d:\\panze（用户分身）\\user\\trae\\相关性分析.png', width=Inches(6))

# 供需适配度分析
doc.add_heading('供需适配度分析', level=1)

# 7.1 供需适配度计算结果
doc.add_heading('7.1 供需适配度计算结果', level=2)

# 插入供需适配度数据
df_adaptation = pd.DataFrame({
    '年份': [2021, 2022, 2023, 2024, 2025],
    '金融供给系数F': [54.32, 44.13, 48.68, 57.19, 67.50],
    '产业需求系数D': [29.80, 48.42, 52.03, 55.45, 84.89],
    '供需适配度': [1.82, 0.91, 0.94, 1.03, 0.80]
})

# 添加表格
table = doc.add_table(rows=len(df_adaptation)+1, cols=len(df_adaptation.columns))

# 设置表头
for i, col in enumerate(df_adaptation.columns):
    table.cell(0, i).text = col

# 填充数据
for i, row in df_adaptation.iterrows():
    for j, col in enumerate(df_adaptation.columns):
        table.cell(i+1, j).text = str(round(row[col], 2))

# 7.2 供需适配度变化趋势
doc.add_heading('7.2 供需适配度变化趋势', level=2)
doc.add_paragraph('供需适配度呈现波动下降趋势，从2021年的1.82下降到2025年的0.80。其中2021年适配度较高，主要是因为产业需求相对较低；2022-2025年适配度基本在0.8-1.1之间，大部分年份不超过1，表明金融供给不足。')

# 插入供需适配度变化趋势图
doc.add_picture('d:\\panze（用户分身）\\user\\trae\\供需适配度变化趋势.png', width=Inches(6))

# 动态调整规则
doc.add_heading('动态调整规则', level=1)
dynamic_adjustment = """为了提高信宜市金融供给与产业需求的适配性，本研究设计了以下动态调整规则：

1. 适配度区间划分：
   - 适配度 > 1.2：金融供给过度，需适当控制金融扩张速度
   - 1.0 ≤ 适配度 ≤ 1.2：供需基本平衡，保持现有政策
   - 0.8 ≤ 适配度 < 1.0：金融供给不足，需增加金融支持
   - 适配度 < 0.8：金融供给严重不足，需大幅增加金融支持

2. 季度调整机制：
   - 每季度监测一次供需适配度
   - 当适配度连续两个季度处于失衡状态时，启动调整措施
   - 根据适配度偏离程度，确定调整力度

3. 产业结构调整响应：
   - 当某一产业占比发生显著变化时，相应调整金融资源配置
   - 对新兴产业给予优先金融支持
   - 对传统产业进行金融转型支持

4. 金融创新激励：
   - 根据产业需求变化，鼓励金融机构开发新型金融产品
   - 对符合产业发展方向的金融创新给予政策支持
   - 建立金融创新评估机制，确保创新与需求匹配

5. 风险控制调整：
   - 根据产业风险变化，动态调整金融风险控制指标
   - 建立产业风险预警机制，提前应对潜在风险
   - 在保障金融安全的前提下，提高金融支持效率"""
doc.add_paragraph(dynamic_adjustment)

# 模型局限性
doc.add_heading('模型局限性', level=1)
limitations = """本模型存在以下局限性：

1. 数据局限性：
   - 部分数据可能存在统计误差或口径不一致
   - 历史数据长度有限，可能影响趋势分析的准确性
   - 某些不可量化因子的评分可能存在主观性

2. 方法局限性：
   - 线性回归模型可能无法捕捉非线性关系
   - 权重分配基于专家经验，可能存在偏差
   - 标准化方法可能无法完全反映各因子的实际重要性

3. 外部因素影响：
   - 宏观经济环境变化可能影响模型预测准确性
   - 政策变化可能导致金融供给和产业需求出现突变
   - 突发事件（如疫情、自然灾害等）可能对模型造成冲击

4. 适用范围局限性：
   - 模型主要适用于信宜市特定经济环境
   - 不同地区的经济结构和金融环境差异可能影响模型适用性
   - 长期预测的准确性可能降低

5. 改进方向：
   - 增加历史数据长度，提高模型稳定性
   - 引入机器学习算法，捕捉非线性关系
   - 建立动态权重调整机制，适应经济环境变化
   - 加强与实际政策的联动，提高模型实用性"""
doc.add_paragraph(limitations)

# 结论与建议
doc.add_heading('结论与建议', level=1)
conclusion = """## 结论
1. 信宜市金融供给系数F呈现波动上升趋势，从2021年的54.32增长到2025年的67.50，年均增长率约为5.7%。
2. 信宜市产业需求系数D呈现快速上升趋势，从2021年的29.80增长到2025年的84.89，年均增长率约为29.5%。
3. 信宜市供需适配度整体较低，大部分年份不超过1，特别是2025年适配度仅为0.80，表明金融供给不足。
4. 金融供给系数F与产业需求系数D之间存在正相关关系，但相关性强度中等，说明金融供给对产业需求的响应还不够充分。

## 建议
1. 加大金融供给力度，特别是对实体经济的支持，提高贷款余额和存贷比。
2. 优化金融资源配置，增加对制造业和涉农产业的贷款比重。
3. 加强金融创新，开发符合产业需求的金融产品和服务。
4. 建立金融供给与产业需求的动态调整机制，根据产业需求变化及时调整金融政策。
5. 加强金融生态环境建设，提高金融服务效率和覆盖率。
6. 建立产业风险预警机制，在保障金融安全的前提下，提高金融支持效率。"""
doc.add_paragraph(conclusion)

# 保存文档
doc.save('d:\\panze（用户分身）\\user\\trae\\信宜市县域金融供给与产业需求适配性研究报告.docx')

print("报告已保存为：d:\\panze（用户分身）\\user\\trae\\信宜市县域金融供给与产业需求适配性研究报告.docx")
