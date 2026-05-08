import pandas as pd

# 导入数据
file_path = r"D:\panze（用户分身）\user\新建文本文档 (2).txt"
df = pd.read_csv(file_path)

print("=" * 60)
print("【原始数据】")
print("=" * 60)
print(df)

# ========== 真正的数据处理 ==========

# 1. 重命名列（添加中文列名）
df.columns = ['城市', 'GDP增长率', '人口', '科技指数', '投资额']

# 2. 添加新列：综合得分
df['综合得分'] = (df['GDP增长率'] * 2 + df['科技指数'] + df['投资额']/10).round(1)

# 3. 添加新列：人口单位转换（百万）
df['人口_百万'] = df['人口']

# 4. 筛选：只保留科技指数 >= 85 的城市
df_filtered = df[df['科技指数'] >= 85].copy()

# 5. 按综合得分排序
df_sorted = df.sort_values('综合得分', ascending=False)

# 6. 添加排名
df_sorted['综合排名'] = range(1, len(df_sorted) + 1)

print("\n" + "=" * 60)
print("【处理后的数据】")
print("=" * 60)
print(df_sorted)

# 导出到桌面
output_path = r"C:\Users\panze\Desktop\城市经济分析结果_处理后.csv"
df_sorted.to_csv(output_path, index=False, encoding='utf-8-sig')

print("\n" + "=" * 60)
print("【变化说明】")
print("=" * 60)
print("✓ 添加了【综合得分】列（计算公式：GDP增长率×2 + 科技指数 + 投资额/10）")
print("✓ 添加了【人口_百万】列")
print("✓ 添加了【综合排名】列")
print("✓ 按综合得分降序排序")
print(f"\n✅ 已导出到: {output_path}")
