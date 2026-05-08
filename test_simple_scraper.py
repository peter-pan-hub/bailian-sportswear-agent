import requests
from bs4 import BeautifulSoup
import json

def scrape_36kr():
    print("=" * 60)
    print("测试爬取36kr科技新闻")
    print("=" * 60)

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    }

    try:
        url = "https://36kr.com/"
        print(f"\n访问: {url}")

        response = requests.get(url, headers=headers, timeout=30)
        print(f"状态码: {response.status_code}")

        soup = BeautifulSoup(response.text, 'html.parser')

        # 提取文章标题
        articles = soup.find_all('a', class_=lambda x: x and 'title' in x.lower())

        print(f"\n找到 {len(articles)} 篇文章:\n")

        results = []
        for i, art in enumerate(articles[:10]):
            title = art.get_text(strip=True)
            href = art.get('href', '')
            if href and not href.startswith('http'):
                href = 'https://36kr.com' + href

            if title and len(title) > 5:
                print(f"{i+1}. {title}")
                print(f"   链接: {href[:80]}...")
                results.append({'title': title, 'link': href})

        # 保存结果
        with open('36kr_articles.json', 'w', encoding='utf-8') as f:
            json.dump(results, f, ensure_ascii=False, indent=2)

        print(f"\n结果已保存到 36kr_articles.json")

    except Exception as e:
        print(f"错误: {e}")

def scrape_github():
    print("\n" + "=" * 60)
    print("测试爬取GitHub热门项目")
    print("=" * 60)

    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
    }

    try:
        url = "https://github.com/trending"
        print(f"\n访问: {url}")

        response = requests.get(url, headers=headers, timeout=30)
        print(f"状态码: {response.status_code}")

        soup = BeautifulSoup(response.text, 'html.parser')

        # 提取项目
        articles = soup.find_all('article', class_='Box-row')

        print(f"\n找到 {len(articles)} 个热门项目:\n")

        results = []
        for i, art in enumerate(articles[:10]):
            title_elem = art.find('h2', class_='h3')
            title = title_elem.get_text(strip=True) if title_elem else "未找到"

            desc_elem = art.find('p')
            desc = desc_elem.get_text(strip=True) if desc_elem else "无描述"

            lang_elem = art.find('span', class_='text-normal')
            lang = lang_elem.get_text(strip=True) if lang_elem else ""

            if title:
                print(f"{i+1}. {title}")
                print(f"   描述: {desc[:60]}...")
                print(f"   语言: {lang}")
                results.append({'title': title, 'desc': desc, 'lang': lang})

        with open('github_trending.json', 'w', encoding='utf-8') as f:
            json.dump(results, f, ensure_ascii=False, indent=2)

        print(f"\n结果已保存到 github_trending.json")

    except Exception as e:
        print(f"错误: {e}")

if __name__ == "__main__":
    scrape_36kr()
    scrape_github()
    print("\n" + "=" * 60)
    print("爬取完成!")
    print("=" * 60)