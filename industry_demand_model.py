import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib

# 设置中文字体
matplotlib.rcParams['font.sans-serif'] = ['SimHei']  # 用来正常显示中文标签
matplotlib.rcParams['axes.unicode_minus'] = False  # 用来正常显示负号

# 产业需求数据（2021-2025年）
industry_data = {
    '年份': [2021, 2022, 2023, 2024, 2025],
    'GDP（亿元）': [532.1, 555.22, 566.29, 578.42, 595.03],
    'GDP增长率（%）': [4.0, 4.35, 4.2, 3.0, 4.5],
    '第二产业占比（%）': [17.96, 15.42, 14.8, 14.8, 14.5],
    '第三产业占比（%）': [55.25, 57.3, 56.0, 56.0, 56.5],
    '规上工业总产值（亿元）': [26.03, 27.47, 29.0, 31.0, 33.0],
    '工业投资（亿元）': [10.0, 12.0, 15.0, 18.0, 25.0],
    '企业数量（个）': [12000, 13500, 15000, 16542, 18000],
    '就业人数（万人）': [45.0, 46.5, 48.0, 50.0, 52.0]
}

# 转换为DataFrame
df_industry = pd.DataFrame(industry_data)

# 可量化因子标准化函数（0-100分）
def normalize_factor(data, reverse=False):
    min_val = data.min()
    max_val = data.max()
    if reverse:
        return 100 - ((data - min_val) / (max_val - min_val) * 100)
    else:
        return ((data - min_val) / (max_val - min_val) * 100)

# 计算可量化因子得分
df_industry['D1_GDP得分'] = normalize_factor(df_industry['GDP（亿元）'])
df_industry['D2_GDP增长率得分'] = normalize_factor(df_industry['GDP增长率（%）'])
df_industry['D3_第二产业占比得分'] = normalize_factor(df_industry['第二产业占比（%）'])
df_industry['D4_第三产业占比得分'] = normalize_factor(df_industry['第三产业占比（%）'])
df_industry['D5_规上工业总产值得分'] = normalize_factor(df_industry['规上工业总产值（亿元）'])
df_industry['D6_工业投资得分'] = normalize_factor(df_industry['工业投资（亿元）'])
df_industry['D7_企业数量得分'] = normalize_factor(df_industry['企业数量（个）'])
df_industry['D8_就业人数得分'] = normalize_factor(df_industry['就业人数（万人）'])

# 不可量化因子得分（专家评分，0-100分）
# 根据实际情况和资料分析给出评分
unquantifiable_scores = {
    2021: [70, 68, 72, 65],  # 产业升级需求、技术创新需求、人才需求、基础设施需求
    2022: [73, 70, 75, 68],
    2023: [76, 73, 78, 70],
    2024: [79, 76, 80, 73],
    2025: [82, 79, 82, 76]
}

# 权重分配
# 可量化因子权重（总占80%）
quantifiable_weights = {
    'D1_GDP得分': 0.2,
    'D2_GDP增长率得分': 0.15,
    'D3_第二产业占比得分': 0.1,
    'D4_第三产业占比得分': 0.1,
    'D5_规上工业总产值得分': 0.15,
    'D6_工业投资得分': 0.1,
    'D7_企业数量得分': 0.1,
    'D8_就业人数得分': 0.1
}

# 不可量化因子权重（总占20%）
unquantifiable_weights = {
    '产业升级需求': 0.3,
    '技术创新需求': 0.25,
    '人才需求': 0.25,
    '基础设施需求': 0.2
}

# 计算可量化因子加权得分
df_industry['可量化因子加权得分'] = 0
for factor, weight in quantifiable_weights.items():
    df_industry['可量化因子加权得分'] += df_industry[factor] * weight

# 计算不可量化因子加权得分
df_industry['不可量化因子加权得分'] = 0
for i, year in enumerate(df_industry['年份']):
    scores = unquantifiable_scores[year]
    weights = list(unquantifiable_weights.values())
    weighted_score = sum(s * w for s, w in zip(scores, weights))
    df_industry.loc[i, '不可量化因子加权得分'] = weighted_score

# 计算产业需求系数D
df_industry['产业需求系数D'] = (df_industry['可量化因子加权得分'] * 0.8) + (df_industry['不可量化因子加权得分'] * 0.2)

# 输出结果
print("产业需求系数D计算结果：")
print(df_industry[['年份', 'GDP（亿元）', '企业数量（个）', '可量化因子加权得分', '不可量化因子加权得分', '产业需求系数D']])

# 生成时间序列图表
plt.figure(figsize=(12, 6))
plt.plot(df_industry['年份'], df_industry['产业需求系数D'], marker='o', linewidth=2, color='green')
plt.title('信宜市产业需求系数D变化趋势（2021-2025）', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('产业需求系数D', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)
plt.xticks(df_industry['年份'])
plt.tight_layout()
plt.savefig('d:\\panze（用户分身）\\user\\trae\\产业需求系数变化趋势.png', dpi=300)
plt.show()

print("\n图表已保存为：d:\\panze（用户分身）\\user\\trae\\产业需求系数变化趋势.png")
