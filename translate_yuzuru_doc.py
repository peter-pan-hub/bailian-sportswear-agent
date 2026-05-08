#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
羽生结弦文档翻译脚本
将中文Word文档翻译为英文版本，保持格式不变
"""

import docx
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os
import re
import time
from datetime import datetime

# 尝试导入翻译库
try:
    from googletrans import Translator
    GOOGLE_TRANS_AVAILABLE = True
except ImportError:
    GOOGLE_TRANS_AVAILABLE = False
    print("警告: googletrans库未安装，将使用简单翻译函数")

def simple_translate_chinese_to_english(text):
    """
    简单的中文到英文翻译函数（用于测试）
    实际使用时建议替换为真正的翻译API
    """
    # 这是一个简单的映射表，仅用于演示
    simple_dict = {
        '羽生结弦': 'Yuzuru Hanyu',
        '花样滑冰': 'Figure Skating',
        '奥运会': 'Olympic Games',
        '金牌': 'Gold Medal',
        '日本': 'Japan',
        '运动员': 'Athlete',
        '冠军': 'Champion',
        '表演': 'Performance',
        '技术': 'Technique',
        '艺术': 'Artistry',
        '评分': 'Scoring',
        '自由滑': 'Free Skate',
        '短节目': 'Short Program',
        '旋转': 'Spin',
        '跳跃': 'Jump',
        '阿克塞尔跳': 'Axel Jump',
        '后外点冰跳': 'Toe Loop',
        '勾手跳': 'Lutz Jump',
        '飞利浦跳': 'Flip Jump',
        '萨霍夫跳': 'Salchow Jump',
        '鲁普跳': 'Loop Jump',
        '组合跳': 'Combination Jump',
        '步法': 'Footwork',
        '衔接': 'Transitions',
        '编排': 'Choreography',
        '音乐': 'Music',
        '服装': 'Costume',
        '教练': 'Coach',
        '训练': 'Training',
        '伤病': 'Injury',
        '复出': 'Comeback',
        '纪录': 'Record',
        '历史': 'History',
        '成就': 'Achievement',
        '荣誉': 'Honor',
        '粉丝': 'Fans',
        '影响力': 'Influence',
        '传奇': 'Legend',
    }
    
    # 简单的替换翻译
    result = text
    for chinese, english in simple_dict.items():
        result = result.replace(chinese, english)
    
    # 如果文本没有变化，返回一个占位符
    if result == text and len(text) > 10:
        return f"[English translation of: {text[:50]}...]"
    
    return result

def translate_text(text, translator=None):
    """
    翻译文本从中文到英文
    优先使用googletrans，否则使用简单翻译函数
    """
    if not text or not text.strip():
        return text
    
    # 移除多余空格
    text = text.strip()
    
    # 如果是纯数字或标点，直接返回
    if re.match(r'^[\d\s\.\,\;\:\!\?\-]+$', text):
        return text
    
    try:
        if GOOGLE_TRANS_AVAILABLE and translator:
            # 使用googletrans翻译
            translation = translator.translate(text, src='zh-cn', dest='en')
            return translation.text
        else:
            # 使用简单翻译函数
            return simple_translate_chinese_to_english(text)
    except Exception as e:
        print(f"翻译失败: {text[:50]}... 错误: {e}")
        # 失败时返回原始文本
        return text

def translate_paragraph(paragraph, translator):
    """翻译单个段落"""
    if not paragraph.text.strip():
        return  # 空段落，跳过
    
    original_text = paragraph.text
    translated_text = translate_text(original_text, translator)
    
    if translated_text != original_text:
        # 清空段落内容
        paragraph.clear()
        # 添加翻译后的文本，保持原始格式
        run = paragraph.add_run(translated_text)
        
        # 尝试保持原始格式
        if paragraph.runs:
            original_run = paragraph.runs[0]
            run.font.name = original_run.font.name
            run.font.size = original_run.font.size
            if original_run.font.bold:
                run.font.bold = True
            if original_run.font.italic:
                run.font.italic = True
            if original_run.font.underline:
                run.font.underline = True
            if original_run.font.color.rgb:
                run.font.color.rgb = original_run.font.color.rgb

def translate_table(table, translator):
    """翻译表格中的文本"""
    for row in table.rows:
        for cell in row.cells:
            # 递归处理单元格中的段落
            for paragraph in cell.paragraphs:
                translate_paragraph(paragraph, translator)
            
            # 处理嵌套表格
            for nested_table in cell.tables:
                translate_table(nested_table, translator)

def translate_word_document(input_path, output_path):
    """
    翻译整个Word文档
    """
    print(f"开始翻译文档: {input_path}")
    
    # 检查输入文件是否存在
    if not os.path.exists(input_path):
        print(f"错误: 输入文件不存在: {input_path}")
        return False
    
    # 初始化翻译器
    translator = None
    if GOOGLE_TRANS_AVAILABLE:
        translator = Translator()
        print("使用googletrans进行翻译")
    else:
        print("使用简单翻译函数")
    
    # 读取原始文档
    try:
        doc = docx.Document(input_path)
        print(f"文档加载成功，段落数: {len(doc.paragraphs)}，表格数: {len(doc.tables)}")
    except Exception as e:
        print(f"加载文档失败: {e}")
        return False
    
    # 翻译所有段落
    print("翻译段落...")
    total_paragraphs = len(doc.paragraphs)
    for i, paragraph in enumerate(doc.paragraphs):
        translate_paragraph(paragraph, translator)
        if (i + 1) % 10 == 0:
            print(f"  已翻译 {i+1}/{total_paragraphs} 个段落")
    
    # 翻译所有表格
    print("翻译表格...")
    total_tables = len(doc.tables)
    for i, table in enumerate(doc.tables):
        translate_table(table, translator)
        if (i + 1) % 5 == 0:
            print(f"  已翻译 {i+1}/{total_tables} 个表格")
    
    # 保存翻译后的文档
    try:
        doc.save(output_path)
        print(f"翻译完成，保存到: {output_path}")
        
        # 检查文件大小
        if os.path.exists(output_path):
            file_size = os.path.getsize(output_path) / 1024  # KB
            print(f"输出文件大小: {file_size:.1f} KB")
        
        return True
    except Exception as e:
        print(f"保存文档失败: {e}")
        return False

def analyze_document_structure(input_path):
    """分析文档结构"""
    print(f"\n分析文档结构: {input_path}")
    
    if not os.path.exists(input_path):
        print("文件不存在")
        return
    
    try:
        doc = docx.Document(input_path)
        
        print(f"文档基本信息:")
        print(f"  段落数量: {len(doc.paragraphs)}")
        print(f"  表格数量: {len(doc.tables)}")
        print(f"  章节数量: {len(doc.sections)}")
        
        # 统计段落长度
        para_lengths = [len(p.text.strip()) for p in doc.paragraphs]
        non_empty_paras = [p for p in doc.paragraphs if p.text.strip()]
        
        print(f"  非空段落: {len(non_empty_paras)}")
        print(f"  总字符数: {sum(para_lengths)}")
        
        # 显示前几个段落示例
        print(f"\n前5个段落示例:")
        for i, para in enumerate(doc.paragraphs[:5]):
            text = para.text.strip()
            if text:
                print(f"  [{i+1}] {text[:100]}{'...' if len(text) > 100 else ''}")
        
        # 显示表格信息
        if doc.tables:
            print(f"\n表格信息:")
            for i, table in enumerate(doc.tables[:3]):  # 只显示前3个表格
                print(f"  表格 {i+1}: {len(table.rows)}行 × {len(table.columns)}列")
        
        return True
    except Exception as e:
        print(f"分析文档失败: {e}")
        return False

def main():
    """主函数"""
    # 输入输出路径
    input_path = r"D:\panze（用户分身）\user\羽生结弦(2).docx"
    output_dir = r"D:\panze（用户分身）\user\trae\file\羽生结弦翻译"
    
    # 创建输出目录
    os.makedirs(output_dir, exist_ok=True)
    
    # 生成输出文件名（带时间戳）
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"Yuzuru_Hanyu_English_{timestamp}.docx"
    output_path = os.path.join(output_dir, output_filename)
    
    print("=" * 60)
    print("羽生结弦文档翻译工具")
    print("=" * 60)
    
    # 分析文档结构
    analyze_document_structure(input_path)
    
    print("\n" + "=" * 60)
    print("开始翻译过程...")
    
    # 执行翻译
    start_time = time.time()
    success = translate_word_document(input_path, output_path)
    end_time = time.time()
    
    if success:
        print(f"\n翻译成功!")
        print(f"  输入文件: {input_path}")
        print(f"  输出文件: {output_path}")
        print(f"  耗时: {end_time - start_time:.2f} 秒")
        
        # 提供其他格式输出选项
        print(f"\n其他输出选项:")
        print(f"  1. PDF版本: 可用Word另存为PDF")
        print(f"  2. 纯文本版本: 可提取翻译后的文本")
        print(f"  3. 双语对照版本: 可创建中英对照文档")
    else:
        print(f"\n翻译失败，请检查错误信息")
    
    print("=" * 60)
    
    # 提供后续建议
    print(f"\n后续建议:")
    print(f"  1. 如果需要更高质量的翻译，建议使用专业翻译API")
    print(f"  2. 可调整翻译函数以保持特定术语的一致性")
    print(f"  3. 可添加术语表确保专业词汇准确翻译")
    
    return success

if __name__ == "__main__":
    main()