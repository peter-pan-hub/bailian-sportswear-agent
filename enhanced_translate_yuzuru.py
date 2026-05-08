#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
增强版羽生结弦文档翻译脚本
使用扩展词汇表提供更完整的翻译
"""

import docx
import os
import re
import time
from datetime import datetime

def create_extended_dictionary():
    """创建扩展翻译词典"""
    dictionary = {
        # 基本词汇
        '人物简介': 'Profile Introduction',
        '简介': 'Introduction',
        '职业路径时间线': 'Career Path Timeline',
        '时间线': 'Timeline',
        '主要转折点': 'Major Turning Points',
        '转折点': 'Turning Point',
        '维度': 'Dimension',
        '内容': 'Content',
        '特点': 'Characteristics',
        '优势': 'Advantages',
        '成就': 'Achievements',
        '荣誉': 'Honors',
        '奖项': 'Awards',
        '比赛': 'Competition',
        '赛事': 'Event',
        '锦标赛': 'Championship',
        '冬奥会': 'Winter Olympics',
        '奥运会': 'Olympic Games',
        '奥运冠军': 'Olympic Champion',
        '金牌': 'Gold Medal',
        '银牌': 'Silver Medal',
        '铜牌': 'Bronze Medal',
        '奖牌': 'Medal',
        
        # 羽生结弦相关
        '羽生结弦': 'Yuzuru Hanyu',
        '仙台市': 'Sendai City',
        '宫城县': 'Miyagi Prefecture',
        '日本': 'Japan',
        '亚洲': 'Asia',
        '首位': 'First',
        '蝉联': 'Consecutive',
        '卫冕': 'Defend Title',
        '夺冠': 'Win Gold',
        '获胜': 'Victory',
        '冠军': 'Champion',
        '亚军': 'Runner-up',
        '季军': 'Third Place',
        '第四名': 'Fourth Place',
        '选手': 'Player',
        '运动员': 'Athlete',
        '职业选手': 'Professional Player',
        '业余选手': 'Amateur Player',
        
        # 花样滑冰术语
        '花样滑冰': 'Figure Skating',
        '男子单人滑': 'Men\'s Singles',
        '女子单人滑': 'Women\'s Singles',
        '双人滑': 'Pairs',
        '冰舞': 'Ice Dance',
        '自由滑': 'Free Skate',
        '短节目': 'Short Program',
        '表演滑': 'Exhibition',
        '冰演': 'Ice Show',
        '个人冰演': 'Solo Ice Show',
        '跳跃': 'Jump',
        '旋转': 'Spin',
        '步法': 'Footwork',
        '衔接': 'Transitions',
        '编排': 'Choreography',
        '技术分': 'Technical Score',
        '节目内容分': 'Program Components Score',
        '总分': 'Total Score',
        '破纪录': 'Break Record',
        '世界纪录': 'World Record',
        '赛季': 'Season',
        '大奖赛': 'Grand Prix',
        '总决赛': 'Final',
        '世锦赛': 'World Championships',
        '四大洲锦标赛': 'Four Continents Championships',
        
        # 具体技术动作
        '阿克塞尔跳': 'Axel Jump',
        '后外点冰跳': 'Toe Loop',
        '勾手跳': 'Lutz Jump',
        '飞利浦跳': 'Flip Jump',
        '萨霍夫跳': 'Salchow Jump',
        '鲁普跳': 'Loop Jump',
        '组合跳': 'Combination Jump',
        '连跳': 'Jump Sequence',
        
        # 时间相关
        '年': 'Year',
        '岁': 'Years Old',
        '月': 'Month',
        '日': 'Day',
        '开始': 'Begin',
        '结束': 'End',
        '至今': 'To Present',
        '同年': 'Same Year',
        '次年': 'Following Year',
        '随后': 'Subsequently',
        
        # 动词和描述
        '出生于': 'Born in',
        '参加': 'Participate in',
        '获得': 'Win',
        '夺得': 'Capture',
        '成为': 'Become',
        '宣布': 'Announce',
        '转为': 'Transition to',
        '担任': 'Serve as',
        '推动': 'Promote',
        '发展': 'Develop',
        '影响': 'Influence',
        '引领': 'Lead',
        '突破': 'Breakthrough',
        '创新': 'Innovation',
        '展现': 'Demonstrate',
        '体现': 'Embody',
        '代表': 'Represent',
        '标志': 'Symbolize',
        
        # 形容词
        '成功': 'Successful',
        '出色': 'Outstanding',
        '卓越': 'Excellent',
        '杰出': 'Distinguished',
        '独特': 'Unique',
        '创新性': 'Innovative',
        '艺术性': 'Artistic',
        '技术性': 'Technical',
        '全面': 'Comprehensive',
        '稳定': 'Stable',
        '优雅': 'Elegant',
        '感染力': 'Expressiveness',
        
        # 其他词汇
        '教练': 'Coach',
        '团队': 'Team',
        '训练': 'Training',
        '伤病': 'Injury',
        '康复': 'Recovery',
        '复出': 'Comeback',
        '退役': 'Retirement',
        '职业生涯': 'Career',
        '个人生活': 'Personal Life',
        '粉丝': 'Fans',
        '影响力': 'Influence',
        '传奇': 'Legend',
        '偶像': 'Idol',
        '榜样': 'Role Model',
        '精神': 'Spirit',
        '毅力': 'Perseverance',
        '奉献': 'Dedication',
        '热情': 'Passion',
        '梦想': 'Dream',
    }
    
    # 添加一些短语模式
    phrase_patterns = [
        (r'(\d+)年', r'\1 Year'),
        (r'(\d+)岁', r'\1 Years Old'),
        (r'第(\d+)名', r'\1th Place'),
        (r'首次', 'First Time'),
        (r'再次', 'Again'),
        (r'多次', 'Multiple Times'),
        (r'各类', 'Various'),
        (r'各项', 'Various'),
        (r'各级', 'Various Levels'),
        (r'全国性', 'National'),
        (r'国际性', 'International'),
        (r'世界级', 'World-class'),
    ]
    
    return dictionary, phrase_patterns

def enhanced_translate_chinese_to_english(text, dictionary, phrase_patterns):
    """
    使用扩展词典翻译中文到英文
    """
    if not text or not text.strip():
        return text
    
    # 移除多余空格
    text = text.strip()
    
    # 如果是纯数字或标点，直接返回
    if re.match(r'^[\d\s\.\,\;\:\!\?\-]+$', text):
        return text
    
    result = text
    
    # 首先应用短语模式
    for pattern, replacement in phrase_patterns:
        result = re.sub(pattern, replacement, result)
    
    # 然后应用词典替换（按长度排序，先替换长短语）
    sorted_items = sorted(dictionary.items(), key=lambda x: len(x[0]), reverse=True)
    for chinese, english in sorted_items:
        result = result.replace(chinese, english)
    
    # 处理一些常见的中文标点转换
    result = result.replace('，', ', ')
    result = result.replace('。', '. ')
    result = result.replace('；', '; ')
    result = result.replace('：', ': ')
    result = result.replace('！', '! ')
    result = result.replace('？', '? ')
    result = result.replace('（', ' (')
    result = result.replace('）', ') ')
    
    # 清理多余空格
    result = re.sub(r'\s+', ' ', result).strip()
    
    # 如果文本没有太大变化，添加标记
    if result == text and len(text) > 15:
        # 对于长文本，至少尝试翻译一些部分
        words = text.split()
        if len(words) > 3:
            return f"[Translation needed: {text[:60]}...]"
    
    return result

def translate_document_with_extended_dict(input_path, output_path):
    """使用扩展词典翻译文档"""
    print(f"开始增强翻译: {input_path}")
    
    if not os.path.exists(input_path):
        print(f"错误: 输入文件不存在: {input_path}")
        return False
    
    # 创建扩展词典
    dictionary, phrase_patterns = create_extended_dictionary()
    print(f"使用扩展词典，包含 {len(dictionary)} 个词汇条目")
    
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
    translated_count = 0
    
    for i, paragraph in enumerate(doc.paragraphs):
        original_text = paragraph.text.strip()
        if original_text:
            translated_text = enhanced_translate_chinese_to_english(
                original_text, dictionary, phrase_patterns
            )
            
            if translated_text != original_text:
                # 清空并添加翻译文本
                paragraph.clear()
                paragraph.add_run(translated_text)
                translated_count += 1
        
        if (i + 1) % 10 == 0:
            print(f"  已处理 {i+1}/{total_paragraphs} 个段落")
    
    # 翻译表格
    print("翻译表格...")
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    original_text = paragraph.text.strip()
                    if original_text:
                        translated_text = enhanced_translate_chinese_to_english(
                            original_text, dictionary, phrase_patterns
                        )
                        if translated_text != original_text:
                            paragraph.clear()
                            paragraph.add_run(translated_text)
    
    # 保存文档
    try:
        doc.save(output_path)
        print(f"翻译完成，保存到: {output_path}")
        
        # 统计信息
        file_size = os.path.getsize(output_path) / 1024
        print(f"输出文件大小: {file_size:.1f} KB")
        print(f"翻译段落数: {translated_count}/{total_paragraphs}")
        
        return True
    except Exception as e:
        print(f"保存文档失败: {e}")
        return False

def main():
    """主函数"""
    input_path = r"D:\panze（用户分身）\user\羽生结弦(2).docx"
    output_dir = r"D:\panze（用户分身）\user\trae\file\羽生结弦翻译"
    
    os.makedirs(output_dir, exist_ok=True)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_filename = f"Yuzuru_Hanyu_English_Enhanced_{timestamp}.docx"
    output_path = os.path.join(output_dir, output_filename)
    
    print("=" * 60)
    print("羽生结弦文档增强翻译工具")
    print("=" * 60)
    
    start_time = time.time()
    success = translate_document_with_extended_dict(input_path, output_path)
    end_time = time.time()
    
    if success:
        print(f"\n增强翻译成功!")
        print(f"  输入文件: {input_path}")
        print(f"  输出文件: {output_path}")
        print(f"  耗时: {end_time - start_time:.2f} 秒")
        
        # 与原始翻译比较
        original_translation = r"D:\panze（用户分身）\user\trae\file\羽生结弦翻译\Yuzuru_Hanyu_English_20260402_193557.docx"
        if os.path.exists(original_translation):
            orig_size = os.path.getsize(original_translation) / 1024
            new_size = os.path.getsize(output_path) / 1024
            print(f"\n比较结果:")
            print(f"  原始翻译大小: {orig_size:.1f} KB")
            print(f"  增强翻译大小: {new_size:.1f} KB")
            print(f"  大小差异: {new_size - orig_size:.1f} KB")
    else:
        print(f"\n增强翻译失败")
    
    print("=" * 60)
    
    # 提供进一步改进建议
    print(f"\n进一步改进建议:")
    print(f"  1. 可添加专业翻译API支持")
    print(f"  2. 可创建领域特定术语库")
    print(f"  3. 可添加机器学习翻译模型")
    print(f"  4. 可支持双语对照输出格式")
    
    return success

if __name__ == "__main__":
    main()