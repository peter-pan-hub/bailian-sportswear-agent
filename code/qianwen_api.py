import requests
import json
from datetime import datetime

class QianWenAPI:
    def __init__(self, api_key):
        self.api_key = api_key
        # 千问API的正确端点
        self.base_url = "https://ark-cn-beijing.bytedance.net/api/v3/chat/completions"
        self.headers = {
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}"
        }
    
    def chat(self, messages, model="qwen2.5-72b-instruct", temperature=0.7, max_tokens=1024):
        """
        调用千问API进行对话
        :param messages: 消息列表，格式为 [{"role": "user", "content": "内容"}]
        :param model: 模型名称
        :param temperature: 温度参数，控制输出随机性
        :param max_tokens: 最大输出token数
        :return: API响应结果
        """
        payload = {
            "model": model,
            "messages": messages,
            "temperature": temperature,
            "max_tokens": max_tokens
        }
        
        try:
            response = requests.post(self.base_url, headers=self.headers, json=payload, timeout=60)
            response.raise_for_status()
            return response.json()
        except requests.RequestException as e:
            print(f"API调用失败: {e}")
            if 'response' in locals():
                print(f"响应内容: {response.text}")
            return None

# 测试函数
def test_qianwen_api():
    # 使用提供的API密钥
    api_key = "sk-8b3ea2a6462a439d91c9fe53884f1972"
    
    print("初始化千问API客户端...")
    client = QianWenAPI(api_key)
    
    print("测试API连接...")
    test_messages = [
        {"role": "user", "content": "你好，请介绍一下你自己"}
    ]
    
    response = client.chat(test_messages)
    
    if response:
        print("\nAPI调用成功！")
        print("响应结果:")
        print(f"模型: {response.get('model')}")
        print(f"生成时间: {response.get('usage', {}).get('total_tokens')} tokens")
        print("\n回答:")
        print(response['choices'][0]['message']['content'])
    else:
        print("\nAPI调用失败，请检查网络或API密钥")

def main():
    print("="*60)
    print("千问API 接入测试")
    print("="*60)
    test_qianwen_api()

if __name__ == "__main__":
    main()
