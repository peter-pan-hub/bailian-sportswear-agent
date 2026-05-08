import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib

# 设置中文字体
matplotlib.rcParams['font.sans-serif'] = ['SimHei']
matplotlib.rcParams['axes.unicode_minus'] = False

# 2016-2025年金融供给数据
financial_data = {
    '年份': [2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025],
    '贷款余额（亿元）': [128.76, 144.00, 160.57, 205.05, 248.21, 291.93, 324.15, 354.42, 371.39, 400.32],
    '存款余额（亿元）': [326.77, 360.00, 392.20, 442.04, 473.25, 503.32, 532.87, 566.44, 588.46, 628.71],
    '贷款增长率（%）': [12.8, 11.8, 10.9, 27.7, 21.1, 17.61, 11.04, 9.20, 4.80, 7.80],
    '涉农贷款（亿元）': [60.00, 70.00, 80.00, 100.00, 120.00, 150.05, 165.00, 180.00, 190.00, 205.00],
    '制造业贷款（亿元）': [3.00, 3.50, 4.00, 5.00, 6.00, 7.56, 8.00, 8.50, 9.00, 9.50],
    '普惠金融贷款（亿元）': [40.00, 50.00, 60.00, 80.00, 100.00, 106.77, 115.00, 125.00, 130.00, 140.00]
}

df_financial = pd.DataFrame(financial_data)

# 计算衍生指标
df_financial['存贷比（%）'] = (df_financial['贷款余额（亿元）'] / df_financial['存款余额（亿元）']) * 100
df_financial['涉农贷款占比（%）'] = (df_financial['涉农贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100
df_financial['制造业贷款占比（%）'] = (df_financial['制造业贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100
df_financial['普惠金融贷款占比（%）'] = (df_financial['普惠金融贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100

# AHP权重（金融供给系数F）
financial_ahp_weights = {
    'F1_贷款余额得分': 0.3537,
    'F2_存贷比得分': 0.1201,
    'F3_贷款增长率得分': 0.2181,
    'F4_涉农贷款占比得分': 0.1201,
    'F5_制造业贷款占比得分': 0.0680,
    'F6_普惠金融贷款占比得分': 0.1201
}

# 不可量化因子权重（总占20%）
financial_unquant_weights = {
    '金融服务覆盖率': 0.3,
    '金融创新能力': 0.25,
    '金融生态环境': 0.25,
    '金融服务效率': 0.2
}

# 不可量化因子得分（2016-2025）
unquantifiable_scores = {
    2016: [60, 55, 58, 52],
    2017: [65, 60, 62, 58],
    2018: [70, 65, 68, 62],
    2019: [72, 68, 70, 65],
    2020: [75, 70, 72, 68],
    2021: [78, 73, 75, 70],
    2022: [80, 76, 78, 73],
    2023: [82, 79, 80, 75],
    2024: [84, 81, 81, 77],
    2025: [85, 82, 82, 78]
}

# 标准化函数
def normalize_factor(data, reverse=False):
    min_val = data.min()
    max_val = data.max()
    if reverse:
        return 100 - ((data - min_val) / (max_val - min_val) * 100)
    else:
        return ((data - min_val) / (max_val - min_val) * 100)

# 计算可量化因子得分
df_financial['F1_贷款余额得分'] = normalize_factor(df_financial['贷款余额（亿元）'])
df_financial['F2_存贷比得分'] = normalize_factor(df_financial['存贷比（%）'])
df_financial['F3_贷款增长率得分'] = normalize_factor(df_financial['贷款增长率（%）'])
df_financial['F4_涉农贷款占比得分'] = normalize_factor(df_financial['涉农贷款占比（%）'])
df_financial['F5_制造业贷款占比得分'] = normalize_factor(df_financial['制造业贷款占比（%）'])
df_financial['F6_普惠金融贷款占比得分'] = normalize_factor(df_financial['普惠金融贷款占比（%）'])

# 计算可量化因子加权得分
df_financial['可量化因子加权得分'] = 0
for factor, weight in financial_ahp_weights.items():
    df_financial['可量化因子加权得分'] += df_financial[factor] * weight

# 计算不可量化因子加权得分
df_financial['不可量化因子加权得分'] = 0
for i, year in enumerate(df_financial['年份']):
    scores = unquantifiable_scores[year]
    weights = list(financial_unquant_weights.values())
    weighted_score = sum(s * w for s, w in zip(scores, weights))
    df_financial.loc[i, '不可量化因子加权得分'] = weighted_score

# 计算金融供给系数F（使用AHP权重）
df_financial['金融供给系数F'] = (df_financial['可量化因子加权得分'] * 0.8) + (df_financial['不可量化因子加权得分'] * 0.2)

# 2016-2025年产业需求数据
industry_data = {
    '年份': [2016, 2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024, 2025],
    'GDP（亿元）': [403.29, 432.00, 476.82, 482.97, 488.09, 532.1, 555.22, 566.29, 578.42, 595.03],
    'GDP增长率（%）': [8.0, 7.5, 5.0, 5.1, 0.9, 4.0, 4.35, 4.2, 3.0, 4.5],
    '第二产业占比（%）': [31.8, 30.0, 27.0, 20.5, 17.1, 17.96, 15.42, 14.8, 14.8, 14.5],
    '第三产业占比（%）': [46.0, 47.0, 49.0, 54.5, 53.6, 55.25, 57.3, 56.0, 56.0, 56.5],
    '规上工业总产值（亿元）': [15.0, 18.0, 22.0, 25.0, 20.0, 26.03, 27.47, 29.0, 31.0, 33.0],
    '工业投资（亿元）': [5.0, 6.0, 7.0, 8.0, 10.0, 10.0, 12.0, 15.0, 18.0, 25.0],
    '企业数量（个）': [8000, 9000, 10000, 11000, 12000, 12000, 13500, 15000, 16542, 18000],
    '就业人数（万人）': [38.0, 40.0, 42.0, 43.0, 45.0, 45.0, 46.5, 48.0, 50.0, 52.0]
}

df_industry = pd.DataFrame(industry_data)

# AHP权重（产业需求系数D）
industry_ahp_weights = {
    'D1_GDP得分': 0.2974,
    'D2_GDP增长率得分': 0.1133,
    'D3_第二产业占比得分': 0.0645,
    'D4_第三产业占比得分': 0.0645,
    'D5_规上工业总产值得分': 0.1133,
    'D6_工业投资得分': 0.0405,
    'D7_企业数量得分': 0.1931,
    'D8_就业人数得分': 0.1133
}

# 不可量化因子权重（总占20%）
industry_unquant_weights = {
    '产业升级需求': 0.3,
    '技术创新需求': 0.25,
    '人才需求': 0.25,
    '基础设施需求': 0.2
}

# 不可量化因子得分（2016-2025）
industry_unquant_scores = {
    2016: [55, 50, 58, 52],
    2017: [60, 55, 62, 56],
    2018: [65, 60, 66, 60],
    2019: [68, 63, 69, 63],
    2020: [70, 68, 72, 65],
    2021: [73, 70, 75, 68],
    2022: [76, 73, 78, 70],
    2023: [79, 76, 80, 73],
    2024: [81, 78, 81, 75],
    2025: [82, 79, 82, 76]
}

# 计算可量化因子得分
df_industry['D1_GDP得分'] = normalize_factor(df_industry['GDP（亿元）'])
df_industry['D2_GDP增长率得分'] = normalize_factor(df_industry['GDP增长率（%）'])
df_industry['D3_第二产业占比得分'] = normalize_factor(df_industry['第二产业占比（%）'])
df_industry['D4_第三产业占比得分'] = normalize_factor(df_industry['第三产业占比（%）'])
df_industry['D5_规上工业总产值得分'] = normalize_factor(df_industry['规上工业总产值（亿元）'])
df_industry['D6_工业投资得分'] = normalize_factor(df_industry['工业投资（亿元）'])
df_industry['D7_企业数量得分'] = normalize_factor(df_industry['企业数量（个）'])
df_industry['D8_就业人数得分'] = normalize_factor(df_industry['就业人数（万人）'])

# 计算可量化因子加权得分
df_industry['可量化因子加权得分'] = 0
for factor, weight in industry_ahp_weights.items():
    df_industry['可量化因子加权得分'] += df_industry[factor] * weight

# 计算不可量化因子加权得分
df_industry['不可量化因子加权得分'] = 0
for i, year in enumerate(df_industry['年份']):
    scores = industry_unquant_scores[year]
    weights = list(industry_unquant_weights.values())
    weighted_score = sum(s * w for s, w in zip(scores, weights))
    df_industry.loc[i, '不可量化因子加权得分'] = weighted_score

# 计算产业需求系数D（使用AHP权重）
df_industry['产业需求系数D'] = (df_industry['可量化因子加权得分'] * 0.8) + (df_industry['不可量化因子加权得分'] * 0.2)

# 计算供需适配度
df_adaptation = pd.DataFrame({
    '年份': df_financial['年份'],
    '金融供给系数F': df_financial['金融供给系数F'],
    '产业需求系数D': df_industry['产业需求系数D']
})

df_adaptation['供需适配度A'] = df_adaptation['金融供给系数F'] / df_adaptation['产业需求系数D']

print("基于AHP权重的2016-2025年计算结果（修改后标签）：")
print("=" * 80)
print("\n金融供给系数F：")
print(df_adaptation[['年份', '金融供给系数F']])

print("\n产业需求系数D：")
print(df_adaptation[['年份', '产业需求系数D']])

print("\n供需适配度A：")
print(df_adaptation[['年份', '金融供给系数F', '产业需求系数D', '供需适配度A']])

# 生成图表 - 使用修改后的标签
plt.figure(figsize=(14, 10))

# 金融供给系数趋势
plt.subplot(3, 1, 1)
plt.plot(df_financial['年份'], df_financial['金融供给系数F'], marker='o', linewidth=2, color='blue')
plt.title('2016-2025年金融供给系数F趋势', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('金融供给系数F', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)

# 产业需求系数趋势
plt.subplot(3, 1, 2)
plt.plot(df_industry['年份'], df_industry['产业需求系数D'], marker='s', linewidth=2, color='green')
plt.title('2016-2025年产业需求系数D趋势', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('产业需求系数D', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)

# 供需适配度趋势
plt.subplot(3, 1, 3)
plt.plot(df_adaptation['年份'], df_adaptation['供需适配度A'], marker='^', linewidth=2, color='red')
plt.axhline(y=1, color='black', linestyle='--', label='适配度=1')
plt.title('2016-2025年供需适配度A趋势', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('供需适配度A', fontsize=12)
plt.legend(fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)

plt.tight_layout()

# 保存图片到用户指定的路径
output_path = r'D:\panze（用户分身）\user\图片1.png'
plt.savefig(output_path, dpi=300)
print(f"\n图表已保存到: {output_path}")
plt.show()
