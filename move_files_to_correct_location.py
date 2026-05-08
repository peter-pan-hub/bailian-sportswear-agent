import os
import shutil
from datetime import datetime

def move_files_to_correct_location():
    # 源文件路径（当前错误位置）
    source_files = {
        'word_report': r"D:\panze（用户分身）\user\trae\供需适配度分析报告.docx",
        'scatter_plot': r"D:\panze（用户分身）\user\trae\供需散点图回归.png",
        'matrix_plot': r"D:\panze（用户分身）\user\trae\适配度诊断矩阵.png",
        'excel_data': r"D:\panze（用户分身）\user\trae\供需适配度分析结果.xlsx"
    }
    
    # 目标目录（正确位置）
    target_base = r"D:\panze（用户分身）\user\trae\file"
    
    # 创建专用目录
    current_date = datetime.now().strftime("%Y%m%d")
    target_dir = os.path.join(target_base, f"供需适配度分析_{current_date}")
    
    # 创建子目录结构
    word_dir = os.path.join(target_dir, "Word报告")
    excel_dir = os.path.join(target_dir, "数据文件")
    chart_dir = os.path.join(target_dir, "分析图表")
    script_dir = os.path.join(target_dir, "分析脚本")
    
    for dir_path in [target_dir, word_dir, excel_dir, chart_dir, script_dir]:
        os.makedirs(dir_path, exist_ok=True)
    
    print("正在移动文件到正确位置...")
    print(f"目标目录: {target_dir}")
    
    # 移动文件
    moved_files = []
    
    for file_type, source_path in source_files.items():
        if os.path.exists(source_path):
            filename = os.path.basename(source_path)
            
            # 根据文件类型选择目标目录
            if file_type == 'word_report':
                target_path = os.path.join(word_dir, filename)
            elif file_type == 'excel_data':
                target_path = os.path.join(excel_dir, filename)
            else:  # 图表文件
                target_path = os.path.join(chart_dir, filename)
            
            # 移动文件
            shutil.move(source_path, target_path)
            moved_files.append((filename, target_path))
            print(f"✓ 已移动: {filename} → {target_path}")
        else:
            print(f"⚠ 文件不存在: {source_path}")
    
    # 移动相关的Python脚本
    script_files = [
        r"D:\panze（用户分身）\user\trae\supply_demand_analysis.py",
        r"D:\panze（用户分身）\user\trae\generate_word_report_fixed.py",
        r"D:\panze（用户分身）\user\trae\read_word_document.py"
    ]
    
    for script_path in script_files:
        if os.path.exists(script_path):
            filename = os.path.basename(script_path)
            target_path = os.path.join(script_dir, filename)
            shutil.copy2(script_path, target_path)
            moved_files.append((filename, target_path))
            print(f"✓ 已复制脚本: {filename} → {target_path}")
    
    # 创建文件清单
    file_list_path = os.path.join(target_dir, "文件清单.txt")
    with open(file_list_path, 'w', encoding='utf-8') as f:
        f.write("供需适配度分析文件清单\n")
        f.write("=" * 50 + "\n")
        f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write(f"存储位置: {target_dir}\n\n")
        
        f.write("1. Word报告\n")
        f.write("   - 供需适配度分析报告.docx\n\n")
        
        f.write("2. 数据文件\n")
        f.write("   - 供需适配度分析结果.xlsx (包含原始数据、弹性系数、诊断矩阵三个工作表)\n\n")
        
        f.write("3. 分析图表\n")
        f.write("   - 供需散点图回归.png (金融供给与产业需求散点图及线性回归线)\n")
        f.write("   - 适配度诊断矩阵.png (四象限诊断矩阵图)\n\n")
        
        f.write("4. 分析脚本\n")
        f.write("   - supply_demand_analysis.py (供需适配度分析主脚本)\n")
        f.write("   - generate_word_report_fixed.py (Word报告生成脚本)\n")
        f.write("   - read_word_document.py (Word文档读取脚本)\n\n")
        
        f.write("5. 分析内容概述\n")
        f.write("   - 数据期间: 2016-2025年\n")
        f.write("   - 核心发现: 金融供给与产业需求高度相关(r=0.8559)\n")
        f.write("   - 适配度趋势: 先上升后下降，2020年达到峰值1.391\n")
        f.write("   - 发展阶段: 发展滞后区→资金冗余区→良性互动区\n")
    
    moved_files.append(("文件清单.txt", file_list_path))
    print(f"✓ 已创建: 文件清单.txt → {file_list_path}")
    
    return target_dir, moved_files

if __name__ == "__main__":
    try:
        target_dir, moved_files = move_files_to_correct_location()
        
        print("\n" + "=" * 60)
        print("文件移动完成！")
        print("=" * 60)
        print(f"所有文件已正确存储到: {target_dir}")
        print(f"移动文件总数: {len(moved_files)}个")
        
        print("\n文件清单:")
        for idx, (filename, path) in enumerate(moved_files, 1):
            print(f"{idx:2d}. {filename}")
            print(f"    位置: {path}")
        
        print("\n主要文件访问路径:")
        print(f"1. Word报告: {os.path.join(target_dir, 'Word报告', '供需适配度分析报告.docx')}")
        print(f"2. Excel数据: {os.path.join(target_dir, '数据文件', '供需适配度分析结果.xlsx')}")
        print(f"3. 散点图: {os.path.join(target_dir, '分析图表', '供需散点图回归.png')}")
        print(f"4. 诊断矩阵: {os.path.join(target_dir, '分析图表', '适配度诊断矩阵.png')}")
        
    except Exception as e:
        print(f"移动文件时出错: {e}")
        import traceback
        traceback.print_exc()