#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
读取论文主体和对策建议文档内容
"""

from docx import Document
import re

def read_docx(filepath):
    """读取Word文档内容"""
    doc = Document(filepath)
    content = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            content.append(text)
    return content

def extract_sections(content):
    """提取章节结构"""
    sections = {}
    current_section = "开头"
    current_content = []
    
    for line in content:
        # 检测章节标题
        if re.match(r'^[一二三四五六七八九十]、', line) or \
           re.match(r'^（[一二三四五六七八九十]）', line) or \
           re.match(r'^\d+[\.、]', line) or \
           re.match(r'^[A-Z]\.', line) or \
           re.match(r'^第[一二三四五六七八九十]+章', line) or \
           re.match(r'^[0-9]+\.[0-9]+', line):
            # 保存上一节
            if current_content:
                sections[current_section] = '\n'.join(current_content)
                current_content = []
            current_section = line
        else:
            current_content.append(line)
    
    # 保存最后一节
    if current_content:
        sections[current_section] = '\n'.join(current_content)
    
    return sections

def main():
    # 读取论文主体
    print("=" * 80)
    print("1. 论文主体文档内容分析")
    print("=" * 80)
    
    paper_path = r'D:\panze（用户分身）\user\论文主体.docx'
    try:
        paper_content = read_docx(paper_path)
        paper_sections = extract_sections(paper_content)
        
        print(f"文档总段落数: {len(paper_content)}")
        print(f"提取章节数: {len(paper_sections)}")
        
        # 显示关键章节
        key_sections = ['四、', '五、', '结论', '建议', '对策', '金融供给', '产业需求']
        print("\n关键章节:")
        for section, content in paper_sections.items():
            for key in key_sections:
                if key in section:
                    print(f"\n{section}:")
                    # 显示前200字符
                    preview = content[:200] + "..." if len(content) > 200 else content
                    print(preview)
                    break
        
        # 显示前5个段落了解内容
        print("\n文档开头内容:")
        for i, para in enumerate(paper_content[:10]):
            print(f"{i+1}. {para}")
            
    except Exception as e:
        print(f"读取论文主体失败: {e}")
    
    # 读取已有对策建议
    print("\n" + "=" * 80)
    print("2. 已有对策建议文档内容分析")
    print("=" * 80)
    
    suggestion_path = r'd:\panze（用户分身）\user\trae\file\信宜市金融供给与产业需求适配性提升对策建议.docx'
    try:
        suggestion_content = read_docx(suggestion_path)
        suggestion_sections = extract_sections(suggestion_content)
        
        print(f"文档总段落数: {len(suggestion_content)}")
        print(f"提取章节数: {len(suggestion_sections)}")
        
        # 显示所有章节
        print("\n章节结构:")
        for section, content in suggestion_sections.items():
            print(f"\n{section}:")
            preview = content[:150] + "..." if len(content) > 150 else content
            print(preview)
            
    except Exception as e:
        print(f"读取对策建议文档失败: {e}")

if __name__ == "__main__":
    main()