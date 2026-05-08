import pandas as pd
import numpy as np
import os

def calculate_2016_elasticity():
    # 文件路径
    excel_path = r"D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\数据文件\供需适配度分析结果.xlsx"
    
    if not os.path.exists(excel_path):
        print(f"Excel文件不存在: {excel_path}")
        return None
    
    # 读取现有数据
    raw_df = pd.read_excel(excel_path, sheet_name='原始数据')
    elasticity_df = pd.read_excel(excel_path, sheet_name='弹性系数')
    
    print("现有数据（2016-2025年）:")
    print(raw_df)
    
    # 获取2016年数据
    data_2016 = raw_df[raw_df['年份'] == 2016].iloc[0]
    F_2016 = data_2016['金融供给系数F']
    D_2016 = data_2016['产业需求系数D']
    
    print(f"\n2016年现有数据:")
    print(f"  金融供给系数F: {F_2016:.4f}")
    print(f"  产业需求系数D: {D_2016:.4f}")
    print(f"  供需适配度A: {data_2016['供需适配度A']:.4f}")
    
    # 从网络搜索获取的2015年和2016年原始数据
    # 2015年数据
    GDP_2015 = 396.67  # 亿元，来自政府工作报告
    loan_2015 = 114.18  # 亿元，贷款余额
    deposit_2015 = 290.83  # 亿元，存款余额
    
    # 2016年数据
    GDP_2016 = 403.29  # 亿元
    loan_2016 = 128.76  # 亿元
    deposit_2016 = 326.77  # 亿元
    
    print(f"\n从网络获取的原始数据:")
    print(f"2015年: GDP={GDP_2015:.2f}亿元, 贷款余额={loan_2015:.2f}亿元, 存款余额={deposit_2015:.2f}亿元")
    print(f"2016年: GDP={GDP_2016:.2f}亿元, 贷款余额={loan_2016:.2f}亿元, 存款余额={deposit_2016:.2f}亿元")
    
    # 计算变化率
    GDP_growth_rate = (GDP_2016 - GDP_2015) / GDP_2015
    loan_growth_rate = (loan_2016 - loan_2015) / loan_2015
    
    print(f"\n原始数据变化率:")
    print(f"  GDP增长率: {GDP_growth_rate:.4f} ({GDP_growth_rate*100:.2f}%)")
    print(f"  贷款余额增长率: {loan_growth_rate:.4f} ({loan_growth_rate*100:.2f}%)")
    
    # 方法1：基于GDP和贷款余额的简单比例估算2015年F和D
    # 假设F与贷款余额成正比，D与GDP成正比
    print(f"\n方法1：基于原始数据比例估算")
    
    # 计算比例系数
    # F = k_F * loan
    k_F = F_2016 / loan_2016
    # D = k_D * GDP
    k_D = D_2016 / GDP_2016
    
    print(f"  比例系数计算:")
    print(f"    k_F = F_2016 / loan_2016 = {F_2016:.4f} / {loan_2016:.2f} = {k_F:.6f}")
    print(f"    k_D = D_2016 / GDP_2016 = {D_2016:.4f} / {GDP_2016:.2f} = {k_D:.6f}")
    
    # 估算2015年F和D
    F_2015_est1 = k_F * loan_2015
    D_2015_est1 = k_D * GDP_2015
    
    print(f"\n  估算的2015年系数:")
    print(f"    F_2015 = k_F * loan_2015 = {k_F:.6f} * {loan_2015:.2f} = {F_2015_est1:.4f}")
    print(f"    D_2015 = k_D * GDP_2015 = {k_D:.6f} * {GDP_2015:.2f} = {D_2015_est1:.4f}")
    
    # 计算2016年弹性系数E
    ΔF = F_2016 - F_2015_est1
    ΔD = D_2016 - D_2015_est1
    ΔF_F = ΔF / F_2015_est1
    ΔD_D = ΔD / D_2015_est1
    
    if ΔD_D != 0:
        E_2016 = ΔF_F / ΔD_D
    else:
        E_2016 = np.nan
    
    print(f"\n  2016年弹性系数计算（方法1）:")
    print(f"    ΔF = F_2016 - F_2015 = {F_2016:.4f} - {F_2015_est1:.4f} = {ΔF:.4f}")
    print(f"    ΔD = D_2016 - D_2015 = {D_2016:.4f} - {D_2015_est1:.4f} = {ΔD:.4f}")
    print(f"    ΔF/F = ΔF / F_2015 = {ΔF:.4f} / {F_2015_est1:.4f} = {ΔF_F:.4f}")
    print(f"    ΔD/D = ΔD / D_2015 = {ΔD:.4f} / {D_2015_est1:.4f} = {ΔD_D:.4f}")
    print(f"    E = (ΔF/F) / (ΔD/D) = {ΔF_F:.4f} / {ΔD_D:.4f} = {E_2016:.4f}")
    
    # 方法2：基于增长率估算（假设AHP系数与原始指标增长率相同）
    print(f"\n方法2：基于增长率估算")
    
    # 假设F和D的增长与原始指标增长成比例
    F_2015_est2 = F_2016 / (1 + loan_growth_rate)
    D_2015_est2 = D_2016 / (1 + GDP_growth_rate)
    
    print(f"\n  估算的2015年系数（基于增长率）:")
    print(f"    F_2015 = F_2016 / (1 + loan_growth_rate) = {F_2016:.4f} / (1 + {loan_growth_rate:.4f}) = {F_2015_est2:.4f}")
    print(f"    D_2015 = D_2016 / (1 + GDP_growth_rate) = {D_2016:.4f} / (1 + {GDP_growth_rate:.4f}) = {D_2015_est2:.4f}")
    
    # 计算2016年弹性系数E（方法2）
    ΔF2 = F_2016 - F_2015_est2
    ΔD2 = D_2016 - D_2015_est2
    ΔF_F2 = ΔF2 / F_2015_est2
    ΔD_D2 = ΔD2 / D_2015_est2
    
    if ΔD_D2 != 0:
        E_2016_method2 = ΔF_F2 / ΔD_D2
    else:
        E_2016_method2 = np.nan
    
    print(f"\n  2016年弹性系数计算（方法2）:")
    print(f"    ΔF = {ΔF2:.4f}, ΔD = {ΔD2:.4f}")
    print(f"    ΔF/F = {ΔF_F2:.4f}, ΔD/D = {ΔD_D2:.4f}")
    print(f"    E = {E_2016_method2:.4f}")
    
    # 方法3：直接使用原始数据变化率计算弹性系数
    print(f"\n方法3：直接使用原始数据变化率")
    E_2016_raw = loan_growth_rate / GDP_growth_rate
    
    print(f"  直接使用原始数据变化率计算:")
    print(f"    E = 贷款增长率 / GDP增长率 = {loan_growth_rate:.4f} / {GDP_growth_rate:.4f} = {E_2016_raw:.4f}")
    
    # 解读结果
    print(f"\n" + "="*60)
    print("2016年弹性系数计算结果汇总")
    print("="*60)
    
    results = {
        "方法1（比例估算）": E_2016,
        "方法2（增长率估算）": E_2016_method2,
        "方法3（原始数据直接计算）": E_2016_raw
    }
    
    for method, value in results.items():
        if not np.isnan(value):
            print(f"{method}: E = {value:.4f}")
            
            if value < 0:
                interpretation = "供给与需求反向变动"
            elif value < 0.5:
                interpretation = "供给对需求反应迟钝"
            elif value <= 2:
                interpretation = "供给对需求反应适中"
            else:
                interpretation = "供给过度反应，易形成泡沫"
            
            print(f"  解读: {interpretation}")
        else:
            print(f"{method}: 无法计算（分母为零）")
    
    # 推荐使用的结果
    print(f"\n推荐使用的结果:")
    print(f"  基于方法1（比例估算）的2016年弹性系数: E = {E_2016:.4f}")
    
    # 将结果添加到现有数据中
    print(f"\n" + "="*60)
    print("更新现有弹性系数数据")
    print("="*60)
    
    # 创建更新后的弹性系数DataFrame
    updated_elasticity_df = elasticity_df.copy()
    
    # 如果2016年数据存在但为空，更新它
    if 2016 in updated_elasticity_df['年份'].values:
        idx = updated_elasticity_df[updated_elasticity_df['年份'] == 2016].index[0]
        if pd.isna(updated_elasticity_df.loc[idx, '弹性系数E']):
            updated_elasticity_df.loc[idx, '弹性系数E'] = E_2016
            
            # 更新解读
            if E_2016 < 0:
                interpretation = "供给与需求反向变动"
            elif E_2016 < 0.5:
                interpretation = "供给对需求反应迟钝"
            elif E_2016 <= 2:
                interpretation = "供给对需求反应适中"
            else:
                interpretation = "供给过度反应，易形成泡沫"
            
            # 找到解读列
            for col in updated_elasticity_df.columns:
                if '解读' in col:
                    updated_elasticity_df.loc[idx, col] = interpretation
                    break
                    
            print(f"已更新2016年弹性系数: E = {E_2016:.4f}")
    else:
        # 添加新行
        new_row = {
            '年份': 2016,
            '弹性系数E': E_2016,
        }
        
        # 添加解读列
        if E_2016 < 0:
            interpretation = "供给与需求反向变动"
        elif E_2016 < 0.5:
            interpretation = "供给对需求反应迟钝"
        elif E_2016 <= 2:
            interpretation = "供给对需求反应适中"
        else:
            interpretation = "供给过度反应，易形成泡沫"
        
        new_row['解读'] = interpretation
        updated_elasticity_df = pd.concat([updated_elasticity_df, pd.DataFrame([new_row])], ignore_index=True)
        updated_elasticity_df = updated_elasticity_df.sort_values('年份').reset_index(drop=True)
        print(f"已添加2016年弹性系数: E = {E_2016:.4f}")
    
    # 重新计算平均弹性系数
    valid_E = updated_elasticity_df['弹性系数E'].dropna()
    if len(valid_E) > 0:
        avg_E = valid_E.mean()
        print(f"\n更新后的平均弹性系数: E_avg = {avg_E:.4f}")
        
        if avg_E < 0:
            avg_interpretation = "整体上供给与需求反向变动"
        elif avg_E < 0.5:
            avg_interpretation = "整体上供给对需求反应迟钝"
        elif avg_E <= 2:
            avg_interpretation = "整体上供给对需求反应适中"
        else:
            avg_interpretation = "整体上供给过度反应，易形成泡沫"
        
        print(f"平均弹性系数解读: {avg_interpretation}")
    
    # 保存更新后的数据
    output_path = r"D:\panze（用户分身）\user\trae\file\供需适配度分析_20260401\数据文件\供需适配度分析结果_更新.xlsx"
    with pd.ExcelWriter(output_path) as writer:
        raw_df.to_excel(writer, sheet_name='原始数据', index=False)
        updated_elasticity_df.to_excel(writer, sheet_name='弹性系数', index=False)
        
        # 保持诊断矩阵工作表不变
        try:
            diagnosis_df = pd.read_excel(excel_path, sheet_name='诊断矩阵')
            diagnosis_df.to_excel(writer, sheet_name='诊断矩阵', index=False)
        except:
            print("警告: 无法读取诊断矩阵工作表")
    
    print(f"\n更新后的数据已保存至: {output_path}")
    
    return {
        'E_2016_method1': E_2016,
        'E_2016_method2': E_2016_method2,
        'E_2016_raw': E_2016_raw,
        'F_2015_est1': F_2015_est1,
        'D_2015_est1': D_2015_est1,
        'F_2015_est2': F_2015_est2,
        'D_2015_est2': D_2015_est2,
        'output_path': output_path
    }

if __name__ == "__main__":
    print("开始计算2016年弹性系数...")
    results = calculate_2016_elasticity()
    
    if results:
        print(f"\n计算完成!")
        print(f"主要结果: 2016年弹性系数E ≈ {results['E_2016_method1']:.4f} (推荐值)")
        print(f"数据文件: {results['output_path']}")
    else:
        print("计算失败!")