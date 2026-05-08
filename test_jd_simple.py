import requests
import re
import json
from bs4 import BeautifulSoup

def scrape_jd():
    print("尝试爬取京东...")

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
        'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
        'Accept-Encoding': 'gzip, deflate, br',
        'Connection': 'keep-alive',
    }

    try:
        keyword = "手机"
        url = f"https://search.jd.com/Search?keyword={keyword}&enc=utf-8"

        print(f"访问: {url}")
        response = requests.get(url, headers=headers, timeout=30)

        print(f"状态码: {response.status_code}")
        print(f"页面长度: {len(response.text)} 字符")

        # 保存原始页面
        with open('jd_page.html', 'w', encoding='utf-8') as f:
            f.write(response.text)
        print("原始页面已保存到 jd_page.html")

        # 解析页面
        soup = BeautifulSoup(response.text, 'html.parser')

        # 尝试提取商品
        products = []

        # 方法1: 查找 script 标签中的 JSON 数据
        scripts = soup.find_all('script')
        for script in scripts:
            if script.string and 'skuName' in script.string:
                print("找到包含商品数据的script标签")
                # 尝试提取 JSON 数据
                json_match = re.search(r'\{[^{}]*"skuName"[^{}]*\}', script.string)
                if json_match:
                    print(f"找到JSON片段: {json_match.group()[:200]}")

        # 方法2: 直接搜索商品名称
        print("\n尝试提取商品名称...")
        titles = soup.find_all(['em', 'span'], class_=re.compile(r'title|name', re.I))
        for title in titles[:10]:
            text = title.get_text(strip=True)
            if text and len(text) > 5:
                print(f"  - {text}")
                products.append(text)

        # 方法3: 查找价格
        print("\n尝试提取价格...")
        prices = soup.find_all(['span', 'i', 'strong'], class_=re.compile(r'price', re.I))
        for price in prices[:10]:
            text = price.get_text(strip=True)
            if text and re.match(r'^\d+\.?\d*$', text):
                print(f"  - 价格: {text}")

        print(f"\n共找到 {len(products)} 个商品名称")

        # 检查是否有反爬提示
        if '验证' in response.text or 'captcha' in response.text.lower():
            print("\n⚠️ 检测到验证码/验证页面!")
        if '访问' in response.text and '频繁' in response.text:
            print("\n⚠️ 检测到访问频繁提示!")

    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    scrape_jd()