import pandas as pd
import os
import numpy as np

def analyze_three_stages():
    excel_path = r'D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\数据文件\供需适配度分析结果.xlsx'
    
    print('读取原始数据表...')
    df_raw = pd.read_excel(excel_path, sheet_name='原始数据')
    print(df_raw)
    
    print('\n读取弹性系数表...')
    df_elasticity = pd.read_excel(excel_path, sheet_name='弹性系数')
    print(df_elasticity)
    
    print('\n读取诊断矩阵表...')
    df_diagnosis = pd.read_excel(excel_path, sheet_name='诊断矩阵')
    print(df_diagnosis)
    
    # 计算各阶段平均值
    print('\n' + '='*60)
    print('三个阶段划分分析')
    print('='*60)
    
    print('\n1. 发展滞后阶段 (2016-2018年):')
    stage1 = df_raw[df_raw['年份'].between(2016, 2018)]
    print(f'   金融供给系数F: {stage1["金融供给系数F"].tolist()}')
    print(f'   产业需求系数D: {stage1["产业需求系数D"].tolist()}')
    print(f'   供需适配度A: {stage1["供需适配度A"].tolist()}')
    print(f'   金融供给系数F均值: {stage1["金融供给系数F"].mean():.2f}')
    print(f'   产业需求系数D均值: {stage1["产业需求系数D"].mean():.2f}')
    print(f'   供需适配度A均值: {stage1["供需适配度A"].mean():.2f}')
    
    print('\n2. 资金错配阶段 (2019-2020年):')
    stage2 = df_raw[df_raw['年份'].between(2019, 2020)]
    print(f'   金融供给系数F: {stage2["金融供给系数F"].tolist()}')
    print(f'   产业需求系数D: {stage2["产业需求系数D"].tolist()}')
    print(f'   供需适配度A: {stage2["供需适配度A"].tolist()}')
    print(f'   金融供给系数F均值: {stage2["金融供给系数F"].mean():.2f}')
    print(f'   产业需求系数D均值: {stage2["产业需求系数D"].mean():.2f}')
    print(f'   供需适配度A均值: {stage2["供需适配度A"].mean():.2f}')
    
    print('\n3. 良性互动阶段 (2021-2025年):')
    stage3 = df_raw[df_raw['年份'].between(2021, 2025)]
    print(f'   金融供给系数F: {stage3["金融供给系数F"].tolist()}')
    print(f'   产业需求系数D: {stage3["产业需求系数D"].tolist()}')
    print(f'   供需适配度A: {stage3["供需适配度A"].tolist()}')
    print(f'   金融供给系数F均值: {stage3["金融供给系数F"].mean():.2f}')
    print(f'   产业需求系数D均值: {stage3["产业需求系数D"].mean():.2f}')
    print(f'   供需适配度A均值: {stage3["供需适配度A"].mean():.2f}')
    
    # 弹性系数分析
    print('\n' + '='*60)
    print('弹性系数阶段分析')
    print('='*60)
    
    if '弹性系数E' in df_elasticity.columns:
        print('\n2017-2020年弹性系数:')
        stage1_e = df_elasticity[df_elasticity['年份'].between(2017, 2020)]
        if not stage1_e.empty:
            for idx, row in stage1_e.iterrows():
                year = row['年份']
                E = row['弹性系数E']
                interpretation = classify_elasticity(E)
                print(f'   {year}: E = {E:.4f} ({interpretation})')
        
        print('\n2021-2025年弹性系数:')
        stage2_e = df_elasticity[df_elasticity['年份'].between(2021, 2025)]
        if not stage2_e.empty:
            for idx, row in stage2_e.iterrows():
                year = row['年份']
                E = row['弹性系数E']
                interpretation = classify_elasticity(E)
                print(f'   {year}: E = {E:.4f} ({interpretation})')
    
    # 诊断矩阵分析
    print('\n' + '='*60)
    print('诊断矩阵阶段分析')
    print('='*60)
    
    if '象限' in df_diagnosis.columns:
        print('\n各阶段象限分布:')
        
        print('发展滞后阶段 (2016-2018):')
        stage1_d = df_diagnosis[df_diagnosis['年份'].between(2016, 2018)]
        for idx, row in stage1_d.iterrows():
            print(f'   {row["年份"]}: {row["象限"]}')
        
        print('\n资金错配阶段 (2019-2020):')
        stage2_d = df_diagnosis[df_diagnosis['年份'].between(2019, 2020)]
        for idx, row in stage2_d.iterrows():
            print(f'   {row["年份"]}: {row["象限"]}')
        
        print('\n良性互动阶段 (2021-2025):')
        stage3_d = df_diagnosis[df_diagnosis['年份'].between(2021, 2025)]
        for idx, row in stage3_d.iterrows():
            print(f'   {row["年份"]}: {row["象限"]}')
    
    # 保存分析结果
    output_dir = r'D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\阶段分析'
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, '三个阶段数据分析结果.txt')
    
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write('信宜市金融供给与产业需求三个阶段数据分析\n')
        f.write('='*60 + '\n\n')
        
        f.write('1. 发展滞后阶段 (2016-2018年):\n')
        f.write(f'   金融供给系数F: {stage1["金融供给系数F"].tolist()}\n')
        f.write(f'   产业需求系数D: {stage1["产业需求系数D"].tolist()}\n')
        f.write(f'   供需适配度A: {stage1["供需适配度A"].tolist()}\n')
        f.write(f'   金融供给系数F均值: {stage1["金融供给系数F"].mean():.2f}\n')
        f.write(f'   产业需求系数D均值: {stage1["产业需求系数D"].mean():.2f}\n')
        f.write(f'   供需适配度A均值: {stage1["供需适配度A"].mean():.2f}\n\n')
        
        f.write('2. 资金错配阶段 (2019-2020年):\n')
        f.write(f'   金融供给系数F: {stage2["金融供给系数F"].tolist()}\n')
        f.write(f'   产业需求系数D: {stage2["产业需求系数D"].tolist()}\n')
        f.write(f'   供需适配度A: {stage2["供需适配度A"].tolist()}\n')
        f.write(f'   金融供给系数F均值: {stage2["金融供给系数F"].mean():.2f}\n')
        f.write(f'   产业需求系数D均值: {stage2["产业需求系数D"].mean():.2f}\n')
        f.write(f'   供需适配度A均值: {stage2["供需适配度A"].mean():.2f}\n\n')
        
        f.write('3. 良性互动阶段 (2021-2025年):\n')
        f.write(f'   金融供给系数F: {stage3["金融供给系数F"].tolist()}\n')
        f.write(f'   产业需求系数D: {stage3["产业需求系数D"].tolist()}\n')
        f.write(f'   供需适配度A: {stage3["供需适配度A"].tolist()}\n')
        f.write(f'   金融供给系数F均值: {stage3["金融供给系数F"].mean():.2f}\n')
        f.write(f'   产业需求系数D均值: {stage3["产业需求系数D"].mean():.2f}\n')
        f.write(f'   供需适配度A均值: {stage3["供需适配度A"].mean():.2f}\n')
    
    print(f'\n分析结果已保存至: {output_path}')
    
    return df_raw, df_elasticity, df_diagnosis

def classify_elasticity(E):
    """根据弹性系数值进行分类"""
    if pd.isna(E):
        return '无法计算'
    elif E < 0:
        return '反向变动'
    elif E < 0.5:
        return '反应迟钝'
    elif E <= 2:
        return '反应适中'
    else:
        return '过度反应'

if __name__ == "__main__":
    analyze_three_stages()