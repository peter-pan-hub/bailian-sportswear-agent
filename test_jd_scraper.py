from playwright.sync_api import sync_playwright
import json

def scrape_jd():
    print("尝试爬取京东...")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=True,
            args=[
                '--disable-blink-features=AutomationControlled',
                '--no-sandbox',
                '--disable-setuid-sandbox'
            ]
        )

        context = browser.new_context(
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )

        page = context.new_page()

        # 绕过检测
        page.add_init_script("""
            Object.defineProperty(navigator, 'webdriver', {
                get: () => undefined
            });
        """)

        try:
            print("访问京东搜索页面...")
            # 搜索关键词
            keyword = "手机"
            url = f"https://search.jd.com/Search?keyword={keyword}&enc=utf-8"

            page.goto(url, wait_until="networkidle", timeout=60000)

            print("页面标题:", page.title())

            # 等待商品加载
            page.wait_for_timeout(3000)

            # 尝试提取商品信息
            products = []

            # 尝试多种选择器
            selectors = [
                '.gl-item',
                '[class*="gl-item"]',
                '.item',
                '[class*="item"]'
            ]

            for selector in selectors:
                items = page.query_selector_all(selector)
                if items:
                    print(f"找到 {len(items)} 个商品 (选择器: {selector})")
                    break

            # 提取前5个商品
            for i, item in enumerate(items[:5]):
                try:
                    # 尝试提取标题
                    title_elem = item.query_selector('.p-name em, .p-name a, [class*="title"]')
                    title = title_elem.inner_text().strip() if title_elem else "未找到"

                    # 尝试提取价格
                    price_elem = item.query_selector('.p-price i, .p-price strong, [class*="price"]')
                    price = price_elem.inner_text().strip() if price_elem else "未找到"

                    # 尝试提取链接
                    link_elem = item.query_selector('.p-name a, a[class*="title"]')
                    link = link_elem.get_attribute('href') if link_elem else ""
                    if link and not link.startswith('http'):
                        link = "https://jd.com" + link

                    print(f"\n商品 {i+1}:")
                    print(f"  标题: {title}")
                    print(f"  价格: {price}")
                    print(f"  链接: {link[:80]}...")

                    products.append({
                        'title': title,
                        'price': price,
                        'link': link
                    })
                except Exception as e:
                    print(f"提取商品{i+1}失败: {e}")

            print(f"\n\n共提取到 {len(products)} 个商品")

            # 保存结果
            with open('jd_results.json', 'w', encoding='utf-8') as f:
                json.dump(products, f, ensure_ascii=False, indent=2)
            print("结果已保存到 jd_results.json")

        except Exception as e:
            print(f"错误: {e}")
        finally:
            browser.close()

if __name__ == "__main__":
    scrape_jd()