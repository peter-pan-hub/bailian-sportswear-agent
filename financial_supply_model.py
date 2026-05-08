import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib

# 设置中文字体
matplotlib.rcParams['font.sans-serif'] = ['SimHei']  # 用来正常显示中文标签
matplotlib.rcParams['axes.unicode_minus'] = False  # 用来正常显示负号

# 金融供给数据（2021-2025年）
financial_data = {
    '年份': [2021, 2022, 2023, 2024, 2025],
    '贷款余额（亿元）': [291.93, 324.15, 354.42, 371.39, 400.32],
    '存款余额（亿元）': [503.32, 532.87, 566.44, 588.46, 628.71],
    '贷款增长率（%）': [17.61, 11.04, 9.20, 4.80, 7.80],
    '涉农贷款（亿元）': [150.05, 165.00, 180.00, 190.00, 205.00],
    '制造业贷款（亿元）': [7.56, 8.00, 8.50, 9.00, 9.50],
    '普惠金融贷款（亿元）': [106.77, 115.00, 125.00, 130.00, 140.00]
}

# 转换为DataFrame
df_financial = pd.DataFrame(financial_data)

# 计算存贷比
df_financial['存贷比（%）'] = (df_financial['贷款余额（亿元）'] / df_financial['存款余额（亿元）']) * 100

# 计算各贷款占比
df_financial['涉农贷款占比（%）'] = (df_financial['涉农贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100
df_financial['制造业贷款占比（%）'] = (df_financial['制造业贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100
df_financial['普惠金融贷款占比（%）'] = (df_financial['普惠金融贷款（亿元）'] / df_financial['贷款余额（亿元）']) * 100

# 可量化因子标准化函数（0-100分）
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

# 不可量化因子得分（专家评分，0-100分）
# 根据实际情况和资料分析给出评分
unquantifiable_scores = {
    2021: [75, 70, 72, 68],  # 金融服务覆盖率、金融创新能力、金融生态环境、金融服务效率
    2022: [78, 73, 75, 70],
    2023: [80, 76, 78, 73],
    2024: [82, 79, 80, 75],
    2025: [85, 82, 82, 78]
}

# 权重分配
# 可量化因子权重（总占80%）
quantifiable_weights = {
    'F1_贷款余额得分': 0.3,
    'F2_存贷比得分': 0.2,
    'F3_贷款增长率得分': 0.15,
    'F4_涉农贷款占比得分': 0.15,
    'F5_制造业贷款占比得分': 0.1,
    'F6_普惠金融贷款占比得分': 0.1
}

# 不可量化因子权重（总占20%）
unquantifiable_weights = {
    '金融服务覆盖率': 0.3,
    '金融创新能力': 0.25,
    '金融生态环境': 0.25,
    '金融服务效率': 0.2
}

# 计算可量化因子加权得分
df_financial['可量化因子加权得分'] = 0
for factor, weight in quantifiable_weights.items():
    df_financial['可量化因子加权得分'] += df_financial[factor] * weight

# 计算不可量化因子加权得分
df_financial['不可量化因子加权得分'] = 0
for i, year in enumerate(df_financial['年份']):
    scores = unquantifiable_scores[year]
    weights = list(unquantifiable_weights.values())
    weighted_score = sum(s * w for s, w in zip(scores, weights))
    df_financial.loc[i, '不可量化因子加权得分'] = weighted_score

# 计算金融供给系数F
df_financial['金融供给系数F'] = (df_financial['可量化因子加权得分'] * 0.8) + (df_financial['不可量化因子加权得分'] * 0.2)

# 输出结果
print("金融供给系数F计算结果：")
print(df_financial[['年份', '贷款余额（亿元）', '存贷比（%）', '可量化因子加权得分', '不可量化因子加权得分', '金融供给系数F']])

# 生成时间序列图表
plt.figure(figsize=(12, 6))
plt.plot(df_financial['年份'], df_financial['金融供给系数F'], marker='o', linewidth=2, color='blue')
plt.title('信宜市金融供给系数F变化趋势（2021-2025）', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('金融供给系数F', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)
plt.xticks(df_financial['年份'])
plt.tight_layout()
plt.savefig('d:\\panze（用户分身）\\user\\trae\\金融供给系数变化趋势.png', dpi=300)
plt.show()

print("\n图表已保存为：d:\\panze（用户分身）\\user\\trae\\金融供给系数变化趋势.png")
