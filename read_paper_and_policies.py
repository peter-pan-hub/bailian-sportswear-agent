import docx
import os
import sys
import zipfile
import rarfile
from pathlib import Path

def read_word_document(file_path):
    """读取Word文档内容"""
    try:
        doc = docx.Document(file_path)
        print(f"成功读取Word文档: {file_path}")
        print(f"文档段落数: {len(doc.paragraphs)}")
        print(f"文档表格数: {len(doc.tables)}")
        
        # 提取所有文本
        full_text = []
        for para in doc.paragraphs:
            if para.text.strip():
                full_text.append(para.text)
        
        return doc, full_text
    except Exception as e:
        print(f"读取Word文档时出错: {e}")
        return None, []

def extract_rar_file(rar_path, extract_to):
    """解压RAR文件"""
    try:
        import rarfile
        with rarfile.RarFile(rar_path) as rf:
            rf.extractall(extract_to)
        print(f"成功解压: {rar_path} -> {extract_to}")
        return True
    except Exception as e:
        print(f"解压RAR文件时出错: {e}")
        return False

def analyze_paper_content(full_text):
    """分析论文内容，找到模型构建与分析部分"""
    print("\n=== 分析论文内容 ===")
    
    # 寻找关键章节
    sections = {}
    current_section = None
    
    for i, text in enumerate(full_text):
        # 查找章节标题
        if '模型构建' in text or '模型分析' in text or '模型构建与分析' in text:
            current_section = text.strip()
            sections[current_section] = []
            print(f"找到章节: {current_section}")
        
        # 将内容添加到当前章节
        if current_section and text.strip():
            sections[current_section].append(text)
    
    # 输出模型构建与分析部分
    model_section_key = None
    for key in sections:
        if '模型' in key:
            model_section_key = key
            break
    
    if model_section_key:
        print(f"\n=== {model_section_key} ===")
        for i, text in enumerate(sections[model_section_key][:50]):  # 限制输出前50行
            print(f"{i+1}. {text}")
        
        # 提取适配性变化的总结
        adaptation_text = []
        for text in sections[model_section_key]:
            if any(keyword in text for keyword in ['适配', '适应', '匹配', '协调', '均衡']):
                adaptation_text.append(text)
        
        if adaptation_text:
            print("\n=== 适配性变化总结 ===")
            for text in adaptation_text:
                print(f"  - {text}")
    
    return sections

def extract_policy_files(policy_dir):
    """提取政策文件夹中的文件"""
    policy_dir_path = Path(policy_dir)
    extracted_files = []
    
    if not policy_dir_path.exists():
        print(f"政策文件夹不存在: {policy_dir}")
        return extracted_files
    
    # 解压所有RAR文件
    for rar_file in policy_dir_path.glob("*.rar"):
        extract_dir = policy_dir_path / rar_file.stem
        extract_dir.mkdir(exist_ok=True)
        
        if extract_rar_file(str(rar_file), str(extract_dir)):
            # 收集提取的文件
            for extracted in extract_dir.rglob("*"):
                if extracted.is_file():
                    extracted_files.append(str(extracted))
    
    print(f"提取了 {len(extracted_files)} 个政策文件")
    return extracted_files

def main():
    # 1. 读取论文主体
    paper_path = r"D:\panze（用户分身）\user\论文主体.docx"
    if not os.path.exists(paper_path):
        print(f"论文文件不存在: {paper_path}")
        return
    
    doc, full_text = read_word_document(paper_path)
    if not full_text:
        print("无法读取论文内容")
        return
    
    # 2. 分析论文内容
    sections = analyze_paper_content(full_text)
    
    # 3. 处理政策文件
    policy_dir = r"D:\panze（用户分身）\user\政策"
    policy_files = extract_policy_files(policy_dir)
    
    print("\n=== 分析完成 ===")
    print(f"论文段落数: {len(full_text)}")
    print(f"找到章节数: {len(sections)}")
    print(f"政策文件数: {len(policy_files)}")
    
    # 保存分析结果
    output_path = r"D:\panze（用户分身）\user\trae\paper_analysis_summary.txt"
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write("论文分析摘要\n")
        f.write("="*50 + "\n")
        f.write(f"文件: {paper_path}\n")
        f.write(f"总段落数: {len(full_text)}\n\n")
        
        for section_key, section_content in sections.items():
            f.write(f"\n{section_key}\n")
            f.write("-"*30 + "\n")
            for text in section_content[:20]:  # 只保存前20行
                f.write(f"{text}\n")
    
    print(f"分析结果已保存至: {output_path}")

if __name__ == "__main__":
    main()