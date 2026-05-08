with open('jd_page.html', 'r', encoding='utf-8') as f:
    content = f.read()

print(f"页面长度: {len(content)} 字符")

if '手机' in content:
    print('✓ 页面包含"手机"关键词')
else:
    print('✗ 页面不包含"手机"关键词')

if '商品' in content or 'product' in content.lower():
    print('✓ 页面包含商品相关词汇')

if '验证' in content or 'captcha' in content.lower():
    print('⚠️ 页面包含验证/验证码相关内容')

if '访问' in content and '频繁' in content:
    print('⚠️ 页面包含访问频繁提示')

print()
print('页面开头内容:')
print(content[:800])