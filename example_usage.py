#!/usr/bin/env python3
"""
使用config模块的示例脚本
"""

import sys
import os

# 添加当前目录到Python路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import config

def main():
    """主函数"""
    print("使用config模块示例")
    print("=" * 40)
    
    # 获取API密钥
    agent_api_key = config.get_api_key('AGENT')
    qianwen_api_key = config.get_api_key('QIANWEN')
    
    print(f"智能体API密钥: {'已配置' if agent_api_key else '未配置'}")
    print(f"千问API密钥: {'已配置' if qianwen_api_key else '未配置'}")
    
    # 获取数据收集配置
    output_dir = config.get_output_dir()
    max_retries = config.get_max_retries()
    timeout = config.get_timeout()
    
    print(f"输出目录: {output_dir}")
    print(f"最大重试次数: {max_retries}")
    print(f"超时时间: {timeout}秒")
    
    # 获取运动鞋服配置
    companies = config.get_companies()
    years_range = config.get_years_range()
    
    print(f"公司数量: {len(companies)}")
    print(f"年份范围: {years_range[0]}-{years_range[1]}")
    
    # 使用API密钥的示例
    if agent_api_key:
        # 这里可以添加使用智能体API的代码
        print("\n可以使用智能体API进行数据收集")
    
    if qianwen_api_key:
        # 这里可以添加使用千问API的代码
        print("可以使用千问API进行文本分析")

if __name__ == "__main__":
    main()
