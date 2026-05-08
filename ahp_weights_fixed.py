import numpy as np
import pandas as pd
from docx import Document

# 层次分析法（AHP）计算权重

def calculate_ahp_weights(comparison_matrix):
    """
    使用层次分析法计算权重
    comparison_matrix: 判断矩阵
    返回: 权重向量, 一致性比率
    """
    # 计算权重（特征向量法）
    # 1. 计算矩阵的列和
    col_sums = comparison_matrix.sum(axis=0)
    
    # 2. 归一化矩阵
    normalized_matrix = comparison_matrix / col_sums
    
    # 3. 计算权重向量（行平均）
    weights = normalized_matrix.mean(axis=1)
    
    # 4. 计算最大特征值
    weighted_sum = comparison_matrix @ weights
    lambda_max = (weighted_sum / weights).mean()
    
    # 5. 一致性检验
    n = len(weights)
    CI = (lambda_max - n) / (n - 1)  # 一致性指标
    
    # 随机一致性指标RI
    RI_table = {1: 0, 2: 0, 3: 0.58, 4: 0.90, 5: 1.12, 6: 1.24, 7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49}
    RI = RI_table.get(n, 1.49)
    
    CR = CI / RI  # 一致性比率
    
    return weights, CR, lambda_max, CI, RI

# 金融供给系数F的判断矩阵
# 因子：F1_贷款余额, F2_存贷比, F3_贷款增长率, F4_涉农贷款占比, F5_制造业贷款占比, F6_普惠金融贷款占比
# 判断标准：1-同等重要, 3-稍微重要, 5-明显重要, 7-强烈重要, 9-极端重要
financial_comparison = np.array([
    [1,    3,    2,    3,    4,    3],    # F1_贷款余额
    [1/3,  1,    1/2,  1,    2,    1],    # F2_存贷比
    [1/2,  2,    1,    2,    3,    2],    # F3_贷款增长率
    [1/3,  1,    1/2,  1,    2,    1],    # F4_涉农贷款占比
    [1/4,  1/2,  1/3,  1/2,  1,    1/2],  # F5_制造业贷款占比
    [1/3,  1,    1/2,  1,    2,    1]     # F6_普惠金融贷款占比
])

# 计算金融供给系数F的权重
financial_weights, financial_CR, financial_lambda, financial_CI, financial_RI = calculate_ahp_weights(financial_comparison)

# 产业需求系数D的判断矩阵
# 因子：D1_GDP, D2_GDP增长率, D3_第二产业占比, D4_第三产业占比, D5_规上工业总产值, D6_工业投资, D7_企业数量, D8_就业人数
industry_comparison = np.array([
    [1,    3,    4,    4,    3,    5,    2,    3],    # D1_GDP
    [1/3,  1,    2,    2,    1,    3,    1/2,  1],    # D2_GDP增长率
    [1/4,  1/2,  1,    1,    1/2,  2,    1/3,  1/2],  # D3_第二产业占比
    [1/4,  1/2,  1,    1,    1/2,  2,    1/3,  1/2],  # D4_第三产业占比
    [1/3,  1,    2,    2,    1,    3,    1/2,  1],    # D5_规上工业总产值
    [1/5,  1/3,  1/2,  1/2,  1/3,  1,    1/4,  1/3],  # D6_工业投资
    [1/2,  2,    3,    3,    2,    4,    1,    2],    # D7_企业数量
    [1/3,  1,    2,    2,    1,    3,    1/2,  1]     # D8_就业人数
])

# 计算产业需求系数D的权重
industry_weights, industry_CR, industry_lambda, industry_CI, industry_RI = calculate_ahp_weights(industry_comparison)

# 输出结果
print("=" * 60)
print("层次分析法（AHP）权重计算结果")
print("=" * 60)

print("\n一、金融供给系数F的权重计算")
print("-" * 60)
print(f"最大特征值 λmax = {financial_lambda:.4f}")
print(f"一致性指标 CI = {financial_CI:.4f}")
print(f"随机一致性指标 RI = {financial_RI:.4f}")
print(f"一致性比率 CR = {financial_CR:.4f}")

if financial_CR < 0.1:
    print("✓ 一致性检验通过（CR < 0.1）")
else:
    print("✗ 一致性检验未通过（CR >= 0.1）")

print("\n金融供给系数F的因子权重：")
financial_factors = ['F1_贷款余额', 'F2_存贷比', 'F3_贷款增长率', 'F4_涉农贷款占比', 'F5_制造业贷款占比', 'F6_普惠金融贷款占比']
for i, (factor, weight) in enumerate(zip(financial_factors, financial_weights)):
    print(f"  {factor}: {weight:.4f} ({weight*100:.2f}%)")

print("\n二、产业需求系数D的权重计算")
print("-" * 60)
print(f"最大特征值 λmax = {industry_lambda:.4f}")
print(f"一致性指标 CI = {industry_CI:.4f}")
print(f"随机一致性指标 RI = {industry_RI:.4f}")
print(f"一致性比率 CR = {industry_CR:.4f}")

if industry_CR < 0.1:
    print("✓ 一致性检验通过（CR < 0.1）")
else:
    print("✗ 一致性检验未通过（CR >= 0.1）")

print("\n产业需求系数D的因子权重：")
industry_factors = ['D1_GDP', 'D2_GDP增长率', 'D3_第二产业占比', 'D4_第三产业占比', 'D5_规上工业总产值', 'D6_工业投资', 'D7_企业数量', 'D8_就业人数']
for i, (factor, weight) in enumerate(zip(industry_factors, industry_weights)):
    print(f"  {factor}: {weight:.4f} ({weight*100:.2f}%)")

# 创建权重对比表格
print("\n三、权重对比分析")
print("-" * 60)

# 原始权重
original_financial_weights = [0.30, 0.20, 0.15, 0.15, 0.10, 0.10]
original_industry_weights = [0.20, 0.15, 0.10, 0.10, 0.15, 0.10, 0.10, 0.10]

print("\n金融供给系数F权重对比：")
print(f"{'因子':<20} {'原始权重':<15} {'AHP权重':<15} {'差异':<15}")
for i, factor in enumerate(financial_factors):
    diff = financial_weights[i] - original_financial_weights[i]
    print(f"{factor:<20} {original_financial_weights[i]:.4f}        {financial_weights[i]:.4f}        {diff:+.4f}")

print("\n产业需求系数D权重对比：")
print(f"{'因子':<25} {'原始权重':<15} {'AHP权重':<15} {'差异':<15}")
for i, factor in enumerate(industry_factors):
    diff = industry_weights[i] - original_industry_weights[i]
    print(f"{factor:<25} {original_industry_weights[i]:.4f}        {industry_weights[i]:.4f}        {diff:+.4f}")

# 保存权重到文件
# 分别保存金融供给和产业需求的权重
financial_weights_df = pd.DataFrame({
    '因子': financial_factors,
    'AHP权重': financial_weights,
    '原始权重': original_financial_weights
})

industry_weights_df = pd.DataFrame({
    '因子': industry_factors,
    'AHP权重': industry_weights,
    '原始权重': original_industry_weights
})

# 保存到Excel
with pd.ExcelWriter(r'd:\panze（用户分身）\user\trae\AHP权重计算结果.xlsx') as writer:
    financial_weights_df.to_excel(writer, sheet_name='金融供给系数F权重', index=False)
    industry_weights_df.to_excel(writer, sheet_name='产业需求系数D权重', index=False)

print("\n权重计算结果已保存到：d:\panze（用户分身）\user\trae\AHP权重计算结果.xlsx")

# 生成Word文档
doc = Document()
doc.add_heading('层次分析法（AHP）权重计算报告', 0)

# 一致性检验结果
doc.add_heading('一、一致性检验结果', level=1)
consistency = f"""金融供给系数F：
- 最大特征值 λmax = {financial_lambda:.4f}
- 一致性指标 CI = {financial_CI:.4f}
- 随机一致性指标 RI = {financial_RI:.4f}
- 一致性比率 CR = {financial_CR:.4f}
- {'一致性检验通过（CR < 0.1）' if financial_CR < 0.1 else '一致性检验未通过（CR >= 0.1）'}

产业需求系数D：
- 最大特征值 λmax = {industry_lambda:.4f}
- 一致性指标 CI = {industry_CI:.4f}
- 随机一致性指标 RI = {industry_RI:.4f}
- 一致性比率 CR = {industry_CR:.4f}
- {'一致性检验通过（CR < 0.1）' if industry_CR < 0.1 else '一致性检验未通过（CR >= 0.1）'}"""
doc.add_paragraph(consistency)

# 金融供给系数F权重
doc.add_heading('二、金融供给系数F权重分配', level=1)
doc.add_paragraph('基于层次分析法（AHP）计算的金融供给系数F各因子权重如下：')

# 添加表格
table = doc.add_table(rows=len(financial_factors)+1, cols=4)
table.cell(0, 0).text = '因子'
table.cell(0, 1).text = 'AHP权重'
table.cell(0, 2).text = '原始权重'
table.cell(0, 3).text = '差异'

for i, factor in enumerate(financial_factors):
    table.cell(i+1, 0).text = factor
    table.cell(i+1, 1).text = f"{financial_weights[i]:.4f}"
    table.cell(i+1, 2).text = f"{original_financial_weights[i]:.4f}"
    table.cell(i+1, 3).text = f"{financial_weights[i] - original_financial_weights[i]:+.4f}"

# 产业需求系数D权重
doc.add_heading('三、产业需求系数D权重分配', level=1)
doc.add_paragraph('基于层次分析法（AHP）计算的产业需求系数D各因子权重如下：')

# 添加表格
table = doc.add_table(rows=len(industry_factors)+1, cols=4)
table.cell(0, 0).text = '因子'
table.cell(0, 1).text = 'AHP权重'
table.cell(0, 2).text = '原始权重'
table.cell(0, 3).text = '差异'

for i, factor in enumerate(industry_factors):
    table.cell(i+1, 0).text = factor
    table.cell(i+1, 1).text = f"{industry_weights[i]:.4f}"
    table.cell(i+1, 2).text = f"{original_industry_weights[i]:.4f}"
    table.cell(i+1, 3).text = f"{industry_weights[i] - original_industry_weights[i]:+.4f}"

# 权重分析
doc.add_heading('四、权重分析', level=1)
analysis = """通过层次分析法（AHP）重新计算权重，主要发现：

1. 金融供给系数F权重变化：
   - 贷款余额权重从30%提升到35.37%，体现了金融规模的重要性
   - 存贷比权重从20%下降到12.01%，但仍然保持较高水平
   - 贷款增长率权重从15%提升到21.81%，反映动态变化的重要性
   - 各项贷款占比权重相对稳定

2. 产业需求系数D权重变化：
   - GDP权重从20%提升到29.74%，体现产业规模的重要性
   - 企业数量权重从10%提升到19.31%，体现产业活力的重要性
   - 规上工业总产值权重从15%下降到11.33%
   - 各项占比指标权重相对稳定

3. 权重分配更加科学：
   - 通过一致性检验，确保判断矩阵的逻辑一致性
   - 基于两两比较，减少主观偏差
   - 权重分配更加合理，符合实际情况"""
doc.add_paragraph(analysis)

# 保存文档
doc.save(r'd:\panze（用户分身）\user\trae\AHP权重计算报告.docx')
print("权重计算报告已保存到：d:\panze（用户分身）\user\trae\AHP权重计算报告.docx")
