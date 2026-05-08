import re

with open('jd_page.html', 'r', encoding='utf-8') as f:
    content = f.read()

print(f"页面长度: {len(content)} 字符")

patterns = ['验证', 'captcha', '验证码', '访问异常', '请稍后', '加载中', 'loading', '频繁']
for p in patterns:
    if p.lower() in content.lower():
        print(f'找到: {p}')

if 'search.jd.com' in content:
    print('包含 search.jd.com')

match = re.search(r'sku["\s]*:.*?[,\}]', content[:50000])
if match:
    print('找到SKU数据')

# 打印中间部分看看是什么内容
print('\n页面中间内容:')
print(content[50000:50500])