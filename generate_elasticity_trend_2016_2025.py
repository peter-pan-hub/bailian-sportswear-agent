#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成金融供给弹性系数趋势分析图表（2016-2025）
包含2016年数据
"""

import matplotlib.pyplot as plt
import numpy as np

print("=" * 80)
print("生成金融供给弹性系数趋势分析图表（2016-2025）")
print("=" * 80)

# ============================================================================
# 数据准备
# ============================================================================
years = list(range(2016, 2026))

# 弹性系数数据（包含2016年）
# 2016年数据来自之前的计算：E=0.2163
# 2017-2025年数据来自用户提供的图表
elasticity_data = {
    2016: 0.2163,
    2017: 2.083,
    2018: 1.206,
    2019: 3.404,
    2020: -0.419,
    2021: 0.539,
    2022: -0.452,
    2023: 0.178,
    2024: -0.005,
    2025: 0.545
}

E_values = [elasticity_data[year] for year in years]

# 阈值线
reaction_delay_threshold = 0.5  # 反应迟钝阈值
excessive_reaction_threshold = 2.0  # 过度反应阈值

# ============================================================================
# 图表配置
# ============================================================================
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'SimSun']  # 设置中文字体
plt.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题

fig, ax = plt.subplots(figsize=(12, 6))

# 绘制背景区域（先绘制背景区域）
# 反应迟钝区域（E < 0.5）
ax.axhspan(-1, reaction_delay_threshold, color='#98df8a', alpha=0.2, label='反应迟钝区')
# 良性协同区域（0.5 ≤ E ≤ 2.0）
ax.axhspan(reaction_delay_threshold, excessive_reaction_threshold, color='#ffbb78', alpha=0.2, label='良性协同区')
# 过度反应区域（E > 2.0）
ax.axhspan(excessive_reaction_threshold, 4, color='#c7c7c7', alpha=0.2, label='过度反应区')

# 绘制弹性系数折线
ax.plot(years, E_values, 'o-', color='#1f77b4', linewidth=2.5, markersize=8, label='弹性系数E')

# 绘制阈值线
ax.axhline(y=reaction_delay_threshold, color='#ff7f0e', linestyle='--', linewidth=1.5)
ax.axhline(y=excessive_reaction_threshold, color='#e377c2', linestyle='--', linewidth=1.5)
ax.axhline(y=0, color='#999999', linestyle='-', linewidth=1, alpha=0.5)

# 添加数据标签
for i, (year, value) in enumerate(zip(years, E_values)):
    ax.text(year, value + 0.1, f'{value:.3f}', ha='center', va='bottom', 
            fontsize=10, color='#1f77b4')

# 设置图表属性
ax.set_title('金融供给弹性系数趋势分析（2016-2025）', fontsize=16, fontweight='bold')
ax.set_xlabel('年份', fontsize=12)
ax.set_ylabel('弹性系数E', fontsize=12)
ax.set_xticks(years)
ax.set_ylim(-0.6, 3.6)
ax.grid(True, linestyle='--', alpha=0.3)

# 创建自定义图例
from matplotlib.patches import Patch
legend_elements = [
    Patch(facecolor='#98df8a', alpha=0.2, label='反应迟钝区 (E < 0.5)'),
    Patch(facecolor='#ffbb78', alpha=0.2, label='良性协同区 (0.5 ≤ E ≤ 2.0)'),
    Patch(facecolor='#c7c7c7', alpha=0.2, label='过度反应区 (E > 2.0)'),
    plt.Line2D([0], [0], color='#1f77b4', marker='o', linestyle='-', linewidth=2.5, markersize=8, label='弹性系数E')
]
ax.legend(handles=legend_elements, loc='upper left', fontsize=10)

# 设置背景色
ax.set_facecolor('#f8f9fa')

# 调整布局
plt.tight_layout()

# 保存图表
output_path = 'd:\\panze（用户分身）\\user\\trae\\file\\elasticity_trend_2016_2025.png'
plt.savefig(output_path, dpi=300, bbox_inches='tight')

print(f"\n图表已保存到：{output_path}")
print("\n图表数据：")
print("年份	弹性系数E")
for year, value in zip(years, E_values):
    print(f"{year}	{value:.4f}")

print("\n" + "=" * 80)
print("图表生成完成")
print("=" * 80)
