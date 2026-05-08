import docx
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from scipy import stats
import os

def extract_data_from_word(file_path):
    doc = docx.Document(file_path)
    data = []
    
    for table in doc.tables:
        if len(table.rows) > 1 and len(table.columns) >= 4:
            first_cell = table.rows[0].cells[0].text.strip()
            if first_cell in ['年份', 'Year', '时间']:
                print(f"找到数据表格，行数: {len(table.rows)}, 列数: {len(table.columns)}")
                
                for i, row in enumerate(table.rows):
                    row_data = [cell.text.strip() for cell in row.cells]
                    if i == 0:
                        headers = row_data
                        print(f"表头: {headers}")
                    else:
                        data.append(row_data)
                
                if data:
                    df = pd.DataFrame(data, columns=headers)
                    
                    for col in df.columns:
                        if col != '年份':
                            df[col] = pd.to_numeric(df[col], errors='coerce')
                    
                    print(f"提取的数据:\n{df}")
                    return df
    
    print("未找到包含年度数据的数据表格")
    return None

def correlation_analysis(df):
    F = df['金融供给系数F'].values
    D = df['产业需求系数D'].values
    
    print("=== 相关性检验 ===")
    
    # 1. 散点图与一元线性回归
    plt.figure(figsize=(10, 6))
    plt.scatter(D, F, color='blue', s=80, alpha=0.7, label='数据点')
    
    # 线性回归
    slope, intercept, r_value, p_value, std_err = stats.linregress(D, F)
    regression_line = slope * D + intercept
    
    plt.plot(D, regression_line, color='red', linewidth=2, 
             label=f'回归线: F = {slope:.4f}D + {intercept:.4f}')
    
    plt.xlabel('产业需求系数 D', fontsize=12)
    plt.ylabel('金融供给系数 F', fontsize=12)
    plt.title('金融供给与产业需求散点图及线性回归', fontsize=14)
    plt.legend()
    plt.grid(True, alpha=0.3)
    
    plt.tight_layout()
    scatter_plot_path = r"D:\panze（用户分身）\user\trae\供需散点图回归.png"
    plt.savefig(scatter_plot_path, dpi=300)
    plt.close()
    print(f"散点图已保存至: {scatter_plot_path}")
    
    # 2. 皮尔逊相关系数
    pearson_r, pearson_p = stats.pearsonr(D, F)
    print(f"皮尔逊相关系数 r = {pearson_r:.4f}")
    print(f"P值 = {pearson_p:.4f}")
    
    if pearson_r > 0.7:
        correlation_interpretation = "高度同向变动，适配性较好"
    elif pearson_r > 0.3:
        correlation_interpretation = "中度同向变动，适配性一般"
    elif pearson_r > 0:
        correlation_interpretation = "弱同向变动，适配性较差"
    elif pearson_r < 0:
        correlation_interpretation = "反向变动，供需'两张皮'"
    else:
        correlation_interpretation = "无明显相关关系"
    
    print(f"相关系数解读: {correlation_interpretation}")
    
    # 3. 弹性系数计算
    print("\n=== 弹性系数分析 ===")
    
    df_sorted = df.sort_values('年份').copy()
    df_sorted['ΔF'] = df_sorted['金融供给系数F'].diff()
    df_sorted['ΔD'] = df_sorted['产业需求系数D'].diff()
    df_sorted['ΔF/F'] = df_sorted['ΔF'] / df_sorted['金融供给系数F'].shift(1)
    df_sorted['ΔD/D'] = df_sorted['ΔD'] / df_sorted['产业需求系数D'].shift(1)
    df_sorted['弹性系数E'] = df_sorted['ΔF/F'] / df_sorted['ΔD/D']
    
    print("年度弹性系数:")
    for idx, row in df_sorted.iterrows():
        if not pd.isna(row['弹性系数E']):
            year = row['年份']
            E = row['弹性系数E']
            
            if E < 0:
                interpretation = "供给与需求反向变动"
            elif E < 0.5:
                interpretation = "供给对需求反应迟钝"
            elif E <= 2:
                interpretation = "供给对需求反应适中"
            else:
                interpretation = "供给过度反应，易形成泡沫"
            
            print(f"  {year}: E = {E:.4f} - {interpretation}")
    
    # 计算平均弹性系数
    valid_E = df_sorted['弹性系数E'].dropna()
    if len(valid_E) > 0:
        avg_E = valid_E.mean()
        print(f"\n平均弹性系数 E_avg = {avg_E:.4f}")
        
        if avg_E < 0:
            avg_interpretation = "整体上供给与需求反向变动"
        elif avg_E < 0.5:
            avg_interpretation = "整体上供给对需求反应迟钝"
        elif avg_E <= 2:
            avg_interpretation = "整体上供给对需求反应适中"
        else:
            avg_interpretation = "整体上供给过度反应，易形成泡沫"
        
        print(f"平均弹性系数解读: {avg_interpretation}")
    
    return {
        'slope': slope,
        'intercept': intercept,
        'r_value': r_value,
        'pearson_r': pearson_r,
        'pearson_p': pearson_p,
        'correlation_interpretation': correlation_interpretation,
        'elasticity_df': df_sorted,
        'scatter_plot_path': scatter_plot_path
    }

def diagnosis_matrix_analysis(df):
    print("\n=== 适配度类型诊断矩阵分析 ===")
    
    F_mean = df['金融供给系数F'].mean()
    D_mean = df['产业需求系数D'].mean()
    
    print(f"金融供给系数F的平均值: {F_mean:.4f}")
    print(f"产业需求系数D的平均值: {D_mean:.4f}")
    
    df['F_category'] = df['金融供给系数F'].apply(lambda x: '高' if x >= F_mean else '低')
    df['D_category'] = df['产业需求系数D'].apply(lambda x: '高' if x >= D_mean else '低')
    
    df['象限'] = df.apply(lambda row: classify_quadrant(row['F_category'], row['D_category']), axis=1)
    
    print("\n各年度适配度类型诊断:")
    for idx, row in df.iterrows():
        print(f"  {row['年份']}: F={row['金融供给系数F']:.2f}({row['F_category']}), "
              f"D={row['产业需求系数D']:.2f}({row['D_category']}), 象限={row['象限']}")
    
    # 统计各象限年份分布
    quadrant_counts = df['象限'].value_counts()
    print("\n各象限年份分布:")
    for quadrant, count in quadrant_counts.items():
        years = df[df['象限'] == quadrant]['年份'].tolist()
        print(f"  {quadrant}: {count}年 - {years}")
    
    # 绘制诊断矩阵图
    plt.figure(figsize=(10, 8))
    
    colors = {'第一象限': 'green', '第二象限': 'orange', '第三象限': 'red', '第四象限': 'yellow'}
    
    for idx, row in df.iterrows():
        plt.scatter(row['产业需求系数D'], row['金融供给系数F'], 
                   color=colors[row['象限']], s=120, alpha=0.7)
        plt.text(row['产业需求系数D'] + 0.5, row['金融供给系数F'] + 0.5, 
                row['年份'], fontsize=9)
    
    # 添加参考线
    plt.axhline(y=F_mean, color='gray', linestyle='--', alpha=0.5)
    plt.axvline(x=D_mean, color='gray', linestyle='--', alpha=0.5)
    
    # 添加象限标注
    plt.text(D_mean * 1.1, F_mean * 1.1, '第一象限\n良性互动区', 
             ha='center', va='center', fontsize=10, 
             bbox=dict(boxstyle="round,pad=0.3", facecolor='lightgreen', alpha=0.5))
    plt.text(D_mean * 1.1, F_mean * 0.9, '第二象限\n供给短板区', 
             ha='center', va='center', fontsize=10,
             bbox=dict(boxstyle="round,pad=0.3", facecolor='lightcoral', alpha=0.5))
    plt.text(D_mean * 0.9, F_mean * 0.9, '第三象限\n发展滞后区', 
             ha='center', va='center', fontsize=10,
             bbox=dict(boxstyle="round,pad=0.3", facecolor='lightsalmon', alpha=0.5))
    plt.text(D_mean * 0.9, F_mean * 1.1, '第四象限\n资金冗余/错配区', 
             ha='center', va='center', fontsize=10,
             bbox=dict(boxstyle="round,pad=0.3", facecolor='lightyellow', alpha=0.5))
    
    plt.xlabel('产业需求系数 D', fontsize=12)
    plt.ylabel('金融供给系数 F', fontsize=12)
    plt.title('供需适配度类型诊断矩阵', fontsize=14)
    plt.grid(True, alpha=0.3)
    
    plt.tight_layout()
    matrix_plot_path = r"D:\panze（用户分身）\user\trae\适配度诊断矩阵.png"
    plt.savefig(matrix_plot_path, dpi=300)
    plt.close()
    print(f"诊断矩阵图已保存至: {matrix_plot_path}")
    
    return {
        'F_mean': F_mean,
        'D_mean': D_mean,
        'diagnosis_df': df,
        'quadrant_counts': quadrant_counts,
        'matrix_plot_path': matrix_plot_path
    }

def classify_quadrant(F_cat, D_cat):
    if F_cat == '高' and D_cat == '高':
        return '第一象限'
    elif F_cat == '低' and D_cat == '高':
        return '第二象限'
    elif F_cat == '低' and D_cat == '低':
        return '第三象限'
    elif F_cat == '高' and D_cat == '低':
        return '第四象限'
    else:
        return '未知'

def generate_report(df, correlation_results, diagnosis_results):
    print("\n" + "="*80)
    print("供需适配度分析报告")
    print("="*80)
    
    print("\n一、数据概况")
    print(f"分析期间: {df['年份'].min()}年 - {df['年份'].max()}年")
    print(f"数据点数: {len(df)}")
    print(f"金融供给系数F范围: {df['金融供给系数F'].min():.2f} - {df['金融供给系数F'].max():.2f}")
    print(f"产业需求系数D范围: {df['产业需求系数D'].min():.2f} - {df['产业需求系数D'].max():.2f}")
    
    print("\n二、相关性检验结果")
    print(f"1. 线性回归方程: F = {correlation_results['slope']:.4f}D + {correlation_results['intercept']:.4f}")
    print(f"2. 皮尔逊相关系数: r = {correlation_results['pearson_r']:.4f}")
    print(f"3. 相关性解读: {correlation_results['correlation_interpretation']}")
    print(f"4. P值: {correlation_results['pearson_p']:.4f} (P<0.05表示相关性显著)")
    
    print("\n三、弹性系数分析结果")
    elasticity_df = correlation_results['elasticity_df']
    valid_E = elasticity_df['弹性系数E'].dropna()
    if len(valid_E) > 0:
        print(f"平均弹性系数: {valid_E.mean():.4f}")
        
        for idx, row in elasticity_df.iterrows():
            if not pd.isna(row['弹性系数E']):
                year = row['年份']
                E = row['弹性系数E']
                
                if E < 0:
                    interpretation = "供给与需求反向变动"
                elif E < 0.5:
                    interpretation = "供给对需求反应迟钝"
                elif E <= 2:
                    interpretation = "供给对需求反应适中"
                else:
                    interpretation = "供给过度反应，易形成泡沫"
                
                print(f"  {year}: E = {E:.4f} - {interpretation}")
    
    print("\n四、适配度类型诊断矩阵结果")
    print(f"金融供给系数F平均值: {diagnosis_results['F_mean']:.4f}")
    print(f"产业需求系数D平均值: {diagnosis_results['D_mean']:.4f}")
    
    print("\n各象限分布:")
    for quadrant, count in diagnosis_results['quadrant_counts'].items():
        years = diagnosis_results['diagnosis_df'][diagnosis_results['diagnosis_df']['象限'] == quadrant]['年份'].tolist()
        print(f"  {quadrant}: {count}年 - {years}")
    
    print("\n五、主要发现与建议")
    
    # 根据分析结果生成建议
    if correlation_results['pearson_r'] > 0.7:
        print("1. 金融供给与产业需求高度相关，适配性较好，应继续保持这种良性互动关系。")
    elif correlation_results['pearson_r'] < 0.3:
        print("1. 金融供给与产业需求相关性较弱，存在供需'两张皮'现象，需要加强金融与产业的协调。")
    
    if len(valid_E) > 0:
        avg_E = valid_E.mean()
        if avg_E < 0.5:
            print("2. 供给对需求反应迟钝，应提高金融体系对产业需求变化的敏感性和响应速度。")
        elif avg_E > 2:
            print("2. 供给存在过度反应风险，需警惕金融泡沫，加强风险管控。")
        else:
            print("2. 供给对需求反应适中，保持了较好的动态平衡。")
    
    # 根据象限分布提出建议
    quadrant_counts = diagnosis_results['quadrant_counts']
    if '第二象限' in quadrant_counts:
        print("3. 存在供给短板问题，需要加大对高需求产业的金融支持力度。")
    if '第四象限' in quadrant_counts:
        print("4. 存在资金冗余或错配问题，需优化金融资源配置，提高资金使用效率。")
    if '第三象限' in quadrant_counts:
        print("5. 存在发展滞后问题，需要同时提升金融供给和产业需求水平。")
    
    print("\n六、可视化图表")
    print(f"1. 散点图与回归线: {correlation_results['scatter_plot_path']}")
    print(f"2. 适配度诊断矩阵: {diagnosis_results['matrix_plot_path']}")
    
    print("\n" + "="*80)

def main():
    file_path = r"D:\panze（用户分身）\user\模型论文.docx"
    
    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        return
    
    print("正在从Word文档中提取数据...")
    df = extract_data_from_word(file_path)
    
    if df is None:
        print("无法提取数据，请检查文档格式。")
        return
    
    print("\n提取的数据:")
    print(df)
    
    # 检查必要列是否存在
    required_cols = ['金融供给系数F', '产业需求系数D']
    for col in required_cols:
        if col not in df.columns:
            print(f"缺失必要列: {col}")
            print(f"可用列: {df.columns.tolist()}")
            return
    
    # 相关性检验
    correlation_results = correlation_analysis(df)
    
    # 诊断矩阵分析
    diagnosis_results = diagnosis_matrix_analysis(df)
    
    # 生成分析报告
    generate_report(df, correlation_results, diagnosis_results)
    
    # 保存分析结果到Excel
    output_path = r"D:\panze（用户分身）\user\trae\供需适配度分析结果.xlsx"
    with pd.ExcelWriter(output_path) as writer:
        df.to_excel(writer, sheet_name='原始数据', index=False)
        correlation_results['elasticity_df'].to_excel(writer, sheet_name='弹性系数', index=False)
        diagnosis_results['diagnosis_df'].to_excel(writer, sheet_name='诊断矩阵', index=False)
    
    print(f"\n分析结果已保存至Excel文件: {output_path}")
    print("分析完成！")

if __name__ == "__main__":
    main()