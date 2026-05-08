import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
from scipy import stats

# 设置中文字体
matplotlib.rcParams['font.sans-serif'] = ['SimHei']  # 用来正常显示中文标签
matplotlib.rcParams['axes.unicode_minus'] = False  # 用来正常显示负号

# 数据
years = [2021, 2022, 2023, 2024, 2025]
F = [54.32, 44.13, 48.68, 57.19, 67.50]  # 金融供给系数
D = [29.80, 48.42, 52.03, 55.45, 84.89]  # 产业需求系数

# 创建DataFrame
df = pd.DataFrame({
    '年份': years,
    '金融供给系数F': F,
    '产业需求系数D': D
})

# 计算相关系数
corr_coef = np.corrcoef(F, D)[0, 1]
print(f"金融供给系数F与产业需求系数D的相关系数: {corr_coef:.4f}")

# 进行一元线性回归
slope, intercept, r_value, p_value, std_err = stats.linregress(D, F)
print(f"\n一元线性回归分析结果:")
print(f"斜率 (slope): {slope:.4f}")
print(f"截距 (intercept): {intercept:.4f}")
print(f"相关系数 (r): {r_value:.4f}")
print(f"R²值: {r_value**2:.4f}")
print(f"p值: {p_value:.4f}")
print(f"标准误差: {std_err:.4f}")

# 生成回归直线
D_pred = np.linspace(min(D), max(D), 100)
F_pred = intercept + slope * D_pred

# 生成散点图和回归直线
plt.figure(figsize=(12, 8))
plt.scatter(D, F, s=100, color='blue', label='实际数据点')
plt.plot(D_pred, F_pred, color='red', linewidth=2, label=f'回归直线: F = {slope:.2f}*D + {intercept:.2f}')

# 添加数据标签
for i, year in enumerate(years):
    plt.annotate(f'{year}', (D[i], F[i]), xytext=(5, 5), textcoords='offset points')

# 添加标题和标签
plt.title('金融供给系数F与产业需求系数D的相关性分析', fontsize=14)
plt.xlabel('产业需求系数D', fontsize=12)
plt.ylabel('金融供给系数F', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)
plt.legend(fontsize=12)
plt.tight_layout()

# 保存图表
plt.savefig('d:\\panze（用户分身）\\user\\trae\\相关性分析.png', dpi=300)
plt.show()

# 计算供需适配度
print("\n供需适配度计算结果:")
df['供需适配度'] = df['金融供给系数F'] / df['产业需求系数D']
print(df[['年份', '金融供给系数F', '产业需求系数D', '供需适配度']])

# 生成供需适配度趋势图
plt.figure(figsize=(12, 6))
plt.plot(df['年份'], df['供需适配度'], marker='o', linewidth=2, color='purple')
plt.axhline(y=1, color='red', linestyle='--', label='适配度=1')
plt.title('信宜市供需适配度变化趋势（2021-2025）', fontsize=14)
plt.xlabel('年份', fontsize=12)
plt.ylabel('供需适配度', fontsize=12)
plt.grid(True, linestyle='--', alpha=0.7)
plt.xticks(df['年份'])
plt.legend(fontsize=12)
plt.tight_layout()
plt.savefig('d:\\panze（用户分身）\\user\\trae\\供需适配度变化趋势.png', dpi=300)
plt.show()

print("\n图表已保存为：")
print("d:\\panze（用户分身）\\user\\trae\\相关性分析.png")
print("d:\\panze（用户分身）\\user\\trae\\供需适配度变化趋势.png")
