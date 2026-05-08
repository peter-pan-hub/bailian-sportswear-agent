#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
预览翻译结果
"""

import docx
import os

def preview_translation(original_path, translated_path):
    """预览原始文档和翻译文档的对比"""
    print("=" * 80)
    print("翻译结果预览")
    print("=" * 80)
    
    if not os.path.exists(original_path):
        print(f"原始文件不存在: {original_path}")
        return
    
    if not os.path.exists(translated_path):
        print(f"翻译文件不存在: {translated_path}")
        return
    
    # 读取原始文档
    print(f"\n原始文档: {original_path}")
    try:
        original_doc = docx.Document(original_path)
        print(f"段落数: {len(original_doc.paragraphs)}")
    except Exception as e:
        print(f"读取原始文档失败: {e}")
        return
    
    # 读取翻译文档
    print(f"\n翻译文档: {translated_path}")
    try:
        translated_doc = docx.Document(translated_path)
        print(f"段落数: {len(translated_doc.paragraphs)}")
    except Exception as e:
        print(f"读取翻译文档失败: {e}")
        return
    
    # 对比前10个非空段落
    print(f"\n前10个段落对比:")
    print(f"{'原始中文':<40} | {'英文翻译':<40}")
    print("-" * 85)
    
    count = 0
    for i, (orig_para, trans_para) in enumerate(zip(original_doc.paragraphs, translated_doc.paragraphs)):
        orig_text = orig_para.text.strip()
        trans_text = trans_para.text.strip()
        
        if orig_text and trans_text and count < 10:
            # 截断长文本以便显示
            orig_display = orig_text[:38] + "..." if len(orig_text) > 40 else orig_text
            trans_display = trans_text[:38] + "..." if len(trans_text) > 40 else trans_text
            
            print(f"{orig_display:<40} | {trans_display:<40}")
            count += 1
    
    # 显示表格内容对比（如果有）
    if original_doc.tables and translated_doc.tables:
        print(f"\n表格内容对比 (第一个表格):")
        
        orig_table = original_doc.tables[0]
        trans_table = translated_doc.tables[0]
        
        print(f"原始表格: {len(orig_table.rows)}行 × {len(orig_table.columns)}列")
        print(f"翻译表格: {len(trans_table.rows)}行 × {len(trans_table.columns)}列")
        
        # 显示表头
        if orig_table.rows and trans_table.rows:
            print(f"\n表头对比:")
            orig_header = [cell.text.strip() for cell in orig_table.rows[0].cells]
            trans_header = [cell.text.strip() for cell in trans_table.rows[0].cells]
            
            for i, (orig_cell, trans_cell) in enumerate(zip(orig_header, trans_header)):
                print(f"  列{i+1}: {orig_cell} -> {trans_cell}")
    
    # 统计翻译覆盖率
    print(f"\n翻译统计:")
    total_paras = len(original_doc.paragraphs)
    translated_paras = 0
    changed_paras = 0
    
    for orig_para, trans_para in zip(original_doc.paragraphs, translated_doc.paragraphs):
        orig_text = orig_para.text.strip()
        trans_text = trans_para.text.strip()
        
        if orig_text:
            translated_paras += 1
            if orig_text != trans_text:
                changed_paras += 1
    
    if translated_paras > 0:
        translation_rate = changed_paras / translated_paras * 100
        print(f"  总段落数: {total_paras}")
        print(f"  非空段落: {translated_paras}")
        print(f"  已翻译段落: {changed_paras}")
        print(f"  翻译覆盖率: {translation_rate:.1f}%")
    
    # 检查文档属性
    print(f"\n文档属性:")
    print(f"  原始文件大小: {os.path.getsize(original_path) / 1024:.1f} KB")
    print(f"  翻译文件大小: {os.path.getsize(translated_path) / 1024:.1f} KB")
    
    print("\n" + "=" * 80)

def main():
    original_path = r"D:\panze（用户分身）\user\羽生结弦(2).docx"
    translated_path = r"D:\panze（用户分身）\user\trae\file\羽生结弦翻译\Yuzuru_Hanyu_English_20260402_193557.docx"
    
    preview_translation(original_path, translated_path)

if __name__ == "__main__":
    main()