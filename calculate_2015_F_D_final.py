#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
计算2015年金融供给系数F和产业需求系数D，并计算2016年弹性系数E
严格按照计算过程原件中的方法和权重
"""

import pandas as pd
import numpy as np

print("=" * 80)
print("2015年信宜市金融供给系数F和产业需求系数D计算")
print("（严格按照计算过程原件中的方法和权重）")
print("=" * 80)

# ============================================================================
# 第一部分：2016-2025年数据范围（来自计算过程原件）
# ============================================================================
print("\n一、2016-2025年数据范围（来自计算过程原件）")
print("-" * 40)

# 金融供给数据范围
financial_range = {
    '贷款余额（亿元）': (128.76, 400.32),
    '存贷比（%）': (39.40, 63.67),
    '贷款增长率（%）': (4.80, 27.70),
    '涉农贷款占比（%）': (46.50, 58.50),
    '制造业贷款占比（%）': (2.10, 2.47),
    '普惠金融贷款占比（%）': (31.00, 35.48)
}

# 产业需求数据范围
industry_range = {
    'GDP（亿元）': (403.29, 595.03),
    'GDP增长率（%）': (0.90, 8.00),
    '第二产业占比（%）': (14.50, 31.80),
    '第三产业占比（%）': (46.00, 57.30),
    '规上工业总产值（亿元）': (15.00, 33.00),
    '工业投资（亿元）': (5.00, 25.00),
    '企业数量（个）': (8000, 18000),
    '就业人数（万人）': (38.00, 52.00)
}

print("金融供给数据范围：")
for k, v in financial_range.items():
    print(f"  {k}: {v[0]:.2f} - {v[1]:.2f}")

print("\n产业需求数据范围：")
for k, v in industry_range.items():
    print(f"  {k}: {v[0]:.2f} - {v[1]:.2f}")

# ============================================================================
# 第二部分：2015年原始数据
# ============================================================================
print("\n二、2015年原始数据")
print("-" * 40)

# 2015年金融供给原始数据
data_2015_financial = {
    '贷款余额（亿元）': 114.18,
    '存款余额（亿元）': 290.83,
    '贷款增长率（%）': 12.9,
    '涉农贷款（亿元）': 55.0,
    '制造业贷款（亿元）': 2.5,
    '普惠金融贷款（亿元）': 35.0
}

# 计算衍生指标
data_2015_financial['存贷比（%）'] = (data_2015_financial['贷款余额（亿元）'] / data_2015_financial['存款余额（亿元）']) * 100
data_2015_financial['涉农贷款占比（%）'] = (data_2015_financial['涉农贷款（亿元）'] / data_2015_financial['贷款余额（亿元）']) * 100
data_2015_financial['制造业贷款占比（%）'] = (data_2015_financial['制造业贷款（亿元）'] / data_2015_financial['贷款余额（亿元）']) * 100
data_2015_financial['普惠金融贷款占比（%）'] = (data_2015_financial['普惠金融贷款（亿元）'] / data_2015_financial['贷款余额（亿元）']) * 100

# 2015年产业需求原始数据
data_2015_industry = {
    'GDP（亿元）': 396.67,
    'GDP增长率（%）': 10.3,
    '第二产业占比（%）': 33.0,
    '第三产业占比（%）': 45.0,
    '规上工业总产值（亿元）': 12.0,
    '工业投资（亿元）': 4.5,
    '企业数量（个）': 7500,
    '就业人数（万人）': 36.0
}

print("2015年金融供给原始数据：")
for k, v in data_2015_financial.items():
    print(f"  {k}: {v:.2f}")

print("\n2015年产业需求原始数据：")
for k, v in data_2015_industry.items():
    print(f"  {k}: {v:.2f}")

# ============================================================================
# 第三部分：标准化处理（使用边界处理）
# ============================================================================
print("\n三、标准化处理（使用边界处理）")
print("-" * 40)

def normalize_with_boundary(value, min_val, max_val):
    """
    标准化函数，对超出范围的数据进行边界处理
    - 如果值小于最小值，得分为0
    - 如果值大于最大值，得分为100
    - 否则按比例计算
    """
    if value <= min_val:
        return 0.0
    elif value >= max_val:
        return 100.0
    else:
        return ((value - min_val) / (max_val - min_val)) * 100

# 金融供给标准化得分
F1_2015 = normalize_with_boundary(data_2015_financial['贷款余额（亿元）'], *financial_range['贷款余额（亿元）'])
F2_2015 = normalize_with_boundary(data_2015_financial['存贷比（%）'], *financial_range['存贷比（%）'])
F3_2015 = normalize_with_boundary(data_2015_financial['贷款增长率（%）'], *financial_range['贷款增长率（%）'])
F4_2015 = normalize_with_boundary(data_2015_financial['涉农贷款占比（%）'], *financial_range['涉农贷款占比（%）'])
F5_2015 = normalize_with_boundary(data_2015_financial['制造业贷款占比（%）'], *financial_range['制造业贷款占比（%）'])
F6_2015 = normalize_with_boundary(data_2015_financial['普惠金融贷款占比（%）'], *financial_range['普惠金融贷款占比（%）'])

print("金融供给标准化得分：")
print(f"  F1_贷款余额得分: {data_2015_financial['贷款余额（亿元）']:.2f} -> {F1_2015:.2f}")
print(f"  F2_存贷比得分: {data_2015_financial['存贷比（%）']:.2f} -> {F2_2015:.2f}")
print(f"  F3_贷款增长率得分: {data_2015_financial['贷款增长率（%）']:.2f} -> {F3_2015:.2f}")
print(f"  F4_涉农贷款占比得分: {data_2015_financial['涉农贷款占比（%）']:.2f} -> {F4_2015:.2f}")
print(f"  F5_制造业贷款占比得分: {data_2015_financial['制造业贷款占比（%）']:.2f} -> {F5_2015:.2f}")
print(f"  F6_普惠金融贷款占比得分: {data_2015_financial['普惠金融贷款占比（%）']:.2f} -> {F6_2015:.2f}")

# 产业需求标准化得分
D1_2015 = normalize_with_boundary(data_2015_industry['GDP（亿元）'], *industry_range['GDP（亿元）'])
D2_2015 = normalize_with_boundary(data_2015_industry['GDP增长率（%）'], *industry_range['GDP增长率（%）'])
D3_2015 = normalize_with_boundary(data_2015_industry['第二产业占比（%）'], *industry_range['第二产业占比（%）'])
D4_2015 = normalize_with_boundary(data_2015_industry['第三产业占比（%）'], *industry_range['第三产业占比（%）'])
D5_2015 = normalize_with_boundary(data_2015_industry['规上工业总产值（亿元）'], *industry_range['规上工业总产值（亿元）'])
D6_2015 = normalize_with_boundary(data_2015_industry['工业投资（亿元）'], *industry_range['工业投资（亿元）'])
D7_2015 = normalize_with_boundary(data_2015_industry['企业数量（个）'], *industry_range['企业数量（个）'])
D8_2015 = normalize_with_boundary(data_2015_industry['就业人数（万人）'], *industry_range['就业人数（万人）'])

print("\n产业需求标准化得分：")
print(f"  D1_GDP得分: {data_2015_industry['GDP（亿元）']:.2f} -> {D1_2015:.2f}")
print(f"  D2_GDP增长率得分: {data_2015_industry['GDP增长率（%）']:.2f} -> {D2_2015:.2f}")
print(f"  D3_第二产业占比得分: {data_2015_industry['第二产业占比（%）']:.2f} -> {D3_2015:.2f}")
print(f"  D4_第三产业占比得分: {data_2015_industry['第三产业占比（%）']:.2f} -> {D4_2015:.2f}")
print(f"  D5_规上工业总产值得分: {data_2015_industry['规上工业总产值（亿元）']:.2f} -> {D5_2015:.2f}")
print(f"  D6_工业投资得分: {data_2015_industry['工业投资（亿元）']:.2f} -> {D6_2015:.2f}")
print(f"  D7_企业数量得分: {data_2015_industry['企业数量（个）']:.2f} -> {D7_2015:.2f}")
print(f"  D8_就业人数得分: {data_2015_industry['就业人数（万人）']:.2f} -> {D8_2015:.2f}")

# ============================================================================
# 第四部分：AHP权重设置
# ============================================================================
print("\n四、AHP权重设置")
print("-" * 40)

# 金融供给系数F的AHP权重
financial_ahp_weights = {
    'F1_贷款余额得分': 0.3537,
    'F2_存贷比得分': 0.1201,
    'F3_贷款增长率得分': 0.2181,
    'F4_涉农贷款占比得分': 0.1201,
    'F5_制造业贷款占比得分': 0.0680,
    'F6_普惠金融贷款占比得分': 0.1201
}

# 产业需求系数D的AHP权重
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

print("金融供给系数F的AHP权重：")
for k, v in financial_ahp_weights.items():
    print(f"  {k}: {v:.4f}")

print("\n产业需求系数D的AHP权重：")
for k, v in industry_ahp_weights.items():
    print(f"  {k}: {v:.4f}")

# ============================================================================
# 第五部分：计算可量化因子加权得分
# ============================================================================
print("\n五、计算可量化因子加权得分")
print("-" * 40)

# 金融供给可量化因子加权得分
F_quant_2015 = (F1_2015 * financial_ahp_weights['F1_贷款余额得分'] +
                F2_2015 * financial_ahp_weights['F2_存贷比得分'] +
                F3_2015 * financial_ahp_weights['F3_贷款增长率得分'] +
                F4_2015 * financial_ahp_weights['F4_涉农贷款占比得分'] +
                F5_2015 * financial_ahp_weights['F5_制造业贷款占比得分'] +
                F6_2015 * financial_ahp_weights['F6_普惠金融贷款占比得分'])

# 产业需求可量化因子加权得分
D_quant_2015 = (D1_2015 * industry_ahp_weights['D1_GDP得分'] +
                D2_2015 * industry_ahp_weights['D2_GDP增长率得分'] +
                D3_2015 * industry_ahp_weights['D3_第二产业占比得分'] +
                D4_2015 * industry_ahp_weights['D4_第三产业占比得分'] +
                D5_2015 * industry_ahp_weights['D5_规上工业总产值得分'] +
                D6_2015 * industry_ahp_weights['D6_工业投资得分'] +
                D7_2015 * industry_ahp_weights['D7_企业数量得分'] +
                D8_2015 * industry_ahp_weights['D8_就业人数得分'])

print("金融供给可量化因子加权得分计算：")
print(f"  = {F1_2015:.2f} × {financial_ahp_weights['F1_贷款余额得分']:.4f} + "
      f"{F2_2015:.2f} × {financial_ahp_weights['F2_存贷比得分']:.4f} + "
      f"{F3_2015:.2f} × {financial_ahp_weights['F3_贷款增长率得分']:.4f} + "
      f"{F4_2015:.2f} × {financial_ahp_weights['F4_涉农贷款占比得分']:.4f} + "
      f"{F5_2015:.2f} × {financial_ahp_weights['F5_制造业贷款占比得分']:.4f} + "
      f"{F6_2015:.2f} × {financial_ahp_weights['F6_普惠金融贷款占比得分']:.4f}")
print(f"  = {F_quant_2015:.4f}")

print("\n产业需求可量化因子加权得分计算：")
print(f"  = {D1_2015:.2f} × {industry_ahp_weights['D1_GDP得分']:.4f} + "
      f"{D2_2015:.2f} × {industry_ahp_weights['D2_GDP增长率得分']:.4f} + "
      f"{D3_2015:.2f} × {industry_ahp_weights['D3_第二产业占比得分']:.4f} + "
      f"{D4_2015:.2f} × {industry_ahp_weights['D4_第三产业占比得分']:.4f} + "
      f"{D5_2015:.2f} × {industry_ahp_weights['D5_规上工业总产值得分']:.4f} + "
      f"{D6_2015:.2f} × {industry_ahp_weights['D6_工业投资得分']:.4f} + "
      f"{D7_2015:.2f} × {industry_ahp_weights['D7_企业数量得分']:.4f} + "
      f"{D8_2015:.2f} × {industry_ahp_weights['D8_就业人数得分']:.4f}")
print(f"  = {D_quant_2015:.4f}")

# ============================================================================
# 第六部分：计算不可量化因子加权得分
# ============================================================================
print("\n六、计算不可量化因子加权得分")
print("-" * 40)

# 不可量化因子权重
financial_unquant_weights = {
    '金融服务覆盖率': 0.3,
    '金融创新能力': 0.25,
    '金融生态环境': 0.25,
    '金融服务效率': 0.2
}

industry_unquant_weights = {
    '产业升级需求': 0.3,
    '技术创新需求': 0.25,
    '人才需求': 0.25,
    '基础设施需求': 0.2
}

# 2015年不可量化因子得分（基于历史趋势估算，参考2016年数据）
# 2016年金融供给不可量化因子得分：[60, 55, 58, 52]
# 2015年应该略低于2016年
unquant_financial_2015 = {
    '金融服务覆盖率': 55,
    '金融创新能力': 50,
    '金融生态环境': 55,
    '金融服务效率': 50
}

# 2016年产业需求不可量化因子得分：[55, 50, 58, 52]
# 2015年应该略低于2016年
unquant_industry_2015 = {
    '产业升级需求': 50,
    '技术创新需求': 48,
    '人才需求': 55,
    '基础设施需求': 50
}

# 计算不可量化因子加权得分
F_unquant_2015 = sum(unquant_financial_2015[k] * financial_unquant_weights[k] for k in financial_unquant_weights)
D_unquant_2015 = sum(unquant_industry_2015[k] * industry_unquant_weights[k] for k in industry_unquant_weights)

print("2015年金融供给不可量化因子得分：")
for k, v in unquant_financial_2015.items():
    print(f"  {k}: {v} × {financial_unquant_weights[k]} = {v * financial_unquant_weights[k]:.2f}")
print(f"  加权得分: {F_unquant_2015:.4f}")

print("\n2015年产业需求不可量化因子得分：")
for k, v in unquant_industry_2015.items():
    print(f"  {k}: {v} × {industry_unquant_weights[k]} = {v * industry_unquant_weights[k]:.2f}")
print(f"  加权得分: {D_unquant_2015:.4f}")

# ============================================================================
# 第七部分：计算金融供给系数F和产业需求系数D
# ============================================================================
print("\n七、计算金融供给系数F和产业需求系数D")
print("-" * 40)

# 计算公式：F_AHP = 可量化因子加权得分 × 0.8 + 不可量化因子加权得分 × 0.2
F_2015 = F_quant_2015 * 0.8 + F_unquant_2015 * 0.2
D_2015 = D_quant_2015 * 0.8 + D_unquant_2015 * 0.2

print("金融供给系数F_2015计算：")
print(f"  = 可量化因子加权得分 × 0.8 + 不可量化因子加权得分 × 0.2")
print(f"  = {F_quant_2015:.4f} × 0.8 + {F_unquant_2015:.4f} × 0.2")
print(f"  = {F_quant_2015 * 0.8:.4f} + {F_unquant_2015 * 0.2:.4f}")
print(f"  = {F_2015:.4f}")

print("\n产业需求系数D_2015计算：")
print(f"  = 可量化因子加权得分 × 0.8 + 不可量化因子加权得分 × 0.2")
print(f"  = {D_quant_2015:.4f} × 0.8 + {D_unquant_2015:.4f} × 0.2")
print(f"  = {D_quant_2015 * 0.8:.4f} + {D_unquant_2015 * 0.2:.4f}")
print(f"  = {D_2015:.4f}")

# ============================================================================
# 第八部分：使用论文主体的2016年数据计算弹性系数
# ============================================================================
print("\n八、使用论文主体的2016年数据计算弹性系数")
print("-" * 40)

# 论文主体中2016年的数据（来自计算过程原件表格43）
F_2016_paper = 17.4254
D_2016_paper = 25.0040

print(f"2015年计算结果：")
print(f"  金融供给系数F_2015 = {F_2015:.4f}")
print(f"  产业需求系数D_2015 = {D_2015:.4f}")
print(f"  供需适配度A_2015 = {F_2015/D_2015:.4f}")

print(f"\n2016年数据（论文主体）：")
print(f"  金融供给系数F_2016 = {F_2016_paper:.4f}")
print(f"  产业需求系数D_2016 = {D_2016_paper:.4f}")
print(f"  供需适配度A_2016 = {F_2016_paper/D_2016_paper:.4f}")

# 计算变化量
delta_F = F_2016_paper - F_2015
delta_D = D_2016_paper - D_2015

print(f"\n变化量计算：")
print(f"  ΔF = F_2016 - F_2015 = {F_2016_paper:.4f} - {F_2015:.4f} = {delta_F:.4f}")
print(f"  ΔD = D_2016 - D_2015 = {D_2016_paper:.4f} - {D_2015:.4f} = {delta_D:.4f}")

# 计算变化率
F_change_rate = delta_F / F_2015
D_change_rate = delta_D / D_2015

print(f"\n变化率计算：")
print(f"  ΔF/F_2015 = {delta_F:.4f} / {F_2015:.4f} = {F_change_rate:.4f} ({F_change_rate*100:.2f}%)")
print(f"  ΔD/D_2015 = {delta_D:.4f} / {D_2015:.4f} = {D_change_rate:.4f} ({D_change_rate*100:.2f}%)")

# 计算弹性系数
E_2016 = F_change_rate / D_change_rate

print(f"\n弹性系数计算：")
print(f"  E = (ΔF/F) / (ΔD/D)")
print(f"  E = {F_change_rate:.4f} / {D_change_rate:.4f}")
print(f"  E = {E_2016:.4f}")

# ============================================================================
# 第九部分：结果汇总
# ============================================================================
print("\n" + "=" * 80)
print("计算结果汇总")
print("=" * 80)

print("\n【2015年计算结果】")
print(f"  金融供给系数F_2015 = {F_2015:.4f}")
print(f"  产业需求系数D_2015 = {D_2015:.4f}")
print(f"  供需适配度A_2015 = {F_2015/D_2015:.4f}")

print("\n【2016年数据（论文主体）】")
print(f"  金融供给系数F_2016 = {F_2016_paper:.4f}")
print(f"  产业需求系数D_2016 = {D_2016_paper:.4f}")
print(f"  供需适配度A_2016 = {F_2016_paper/D_2016_paper:.4f}")

print("\n【2016年弹性系数】")
print(f"  弹性系数E_2016 = {E_2016:.4f}")

# 弹性系数解读
print("\n【弹性系数解读】")
if E_2016 < 0:
    interpretation = "两者反向变动，呈现结构失衡"
elif E_2016 < 0.5:
    interpretation = "供给反应迟钝，金融支持不足，可能制约产业发展"
elif E_2016 <= 2:
    interpretation = "供给反应适中，两者良性协同，供需匹配良好"
else:
    interpretation = "供给过度反应，金融扩张超前于产业实际需求，易引发资金空转或泡沫风险"

if E_2016 < 0:
    print(f"  E = {E_2016:.4f} < 0")
elif E_2016 < 0.5:
    print(f"  E = {E_2016:.4f} < 0.5")
elif E_2016 <= 2:
    print(f"  0.5 ≤ E = {E_2016:.4f} ≤ 2")
else:
    print(f"  E = {E_2016:.4f} > 2")

print(f"  解读：{interpretation}")

# ============================================================================
# 第十部分：数据对比验证
# ============================================================================
print("\n" + "=" * 80)
print("数据对比验证")
print("=" * 80)

print("\n【标准化得分对比】")
print("2015年金融供给标准化得分：")
print(f"  贷款余额: {F1_2015:.2f} (原始值: {data_2015_financial['贷款余额（亿元）']:.2f}, 范围: {financial_range['贷款余额（亿元）']})")
print(f"  存贷比: {F2_2015:.2f} (原始值: {data_2015_financial['存贷比（%）']:.2f}, 范围: {financial_range['存贷比（%）']})")
print(f"  贷款增长率: {F3_2015:.2f} (原始值: {data_2015_financial['贷款增长率（%）']:.2f}, 范围: {financial_range['贷款增长率（%）']})")
print(f"  涉农贷款占比: {F4_2015:.2f} (原始值: {data_2015_financial['涉农贷款占比（%）']:.2f}, 范围: {financial_range['涉农贷款占比（%）']})")
print(f"  制造业贷款占比: {F5_2015:.2f} (原始值: {data_2015_financial['制造业贷款占比（%）']:.2f}, 范围: {financial_range['制造业贷款占比（%）']})")
print(f"  普惠金融贷款占比: {F6_2015:.2f} (原始值: {data_2015_financial['普惠金融贷款占比（%）']:.2f}, 范围: {financial_range['普惠金融贷款占比（%）']})")

print("\n2015年产业需求标准化得分：")
print(f"  GDP: {D1_2015:.2f} (原始值: {data_2015_industry['GDP（亿元）']:.2f}, 范围: {industry_range['GDP（亿元）']})")
print(f"  GDP增长率: {D2_2015:.2f} (原始值: {data_2015_industry['GDP增长率（%）']:.2f}, 范围: {industry_range['GDP增长率（%）']})")
print(f"  第二产业占比: {D3_2015:.2f} (原始值: {data_2015_industry['第二产业占比（%）']:.2f}, 范围: {industry_range['第二产业占比（%）']})")
print(f"  第三产业占比: {D4_2015:.2f} (原始值: {data_2015_industry['第三产业占比（%）']:.2f}, 范围: {industry_range['第三产业占比（%）']})")
print(f"  规上工业总产值: {D5_2015:.2f} (原始值: {data_2015_industry['规上工业总产值（亿元）']:.2f}, 范围: {industry_range['规上工业总产值（亿元）']})")
print(f"  工业投资: {D6_2015:.2f} (原始值: {data_2015_industry['工业投资（亿元）']:.2f}, 范围: {industry_range['工业投资（亿元）']})")
print(f"  企业数量: {D7_2015:.2f} (原始值: {data_2015_industry['企业数量（个）']:.2f}, 范围: {industry_range['企业数量（个）']})")
print(f"  就业人数: {D8_2015:.2f} (原始值: {data_2015_industry['就业人数（万人）']:.2f}, 范围: {industry_range['就业人数（万人）']})")

print("\n【说明】")
print("1. 2015年数据部分指标超出2016-2025年数据范围，使用边界处理（小于最小值得0，大于最大值得100）")
print("2. 贷款余额、存贷比、GDP、规上工业总产值、工业投资、企业数量、就业人数等指标低于2016年最小值，得分为0")
print("3. GDP增长率、第二产业占比高于2016年最大值，得分为100")
print("4. 这反映了2015年作为基准年，各项指标相对较低，但增长速度较快的特点")

print("\n" + "=" * 80)
print("计算完成")
print("=" * 80)
