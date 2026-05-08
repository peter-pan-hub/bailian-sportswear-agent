import requests
import json
from datetime import datetime

def search_crossref(query, max_results=50):
    """使用Crossref API搜索文献"""
    url = "https://api.crossref.org/works"
    params = {
        "query": query,
        "rows": max_results,
        "sort": "is-referenced-by-count"
    }

    try:
        response = requests.get(url, params=params, timeout=30)
        if response.status_code == 200:
            data = response.json()
            items = data.get("message", {}).get("items", [])
            return items
    except Exception as e:
        print(f"Crossref搜索出错: {e}")
    return []

def extract_paper_info(paper):
    """提取论文关键信息"""
    title_list = paper.get("title", [])
    title = title_list[0] if title_list else "N/A"

    authors = paper.get("author", [])
    author_names = []
    for a in authors:
        family = a.get("family", "")
        given = a.get("given", "")
        if family:
            name = given + " " + family if given else family
            author_names.append(name.strip())

    year = (paper.get("published-print", {}).get("date-parts", [[None]])[0][0] or
            paper.get("published-online", {}).get("date-parts", [[None]])[0][0])

    journal = paper.get("container-title", ["N/A"])[0] if paper.get("container-title") else "N/A"

    return {
        "title": title,
        "authors": author_names,
        "year": year,
        "journal": journal,
        "doi": paper.get("DOI", ""),
        "citations": paper.get("is-referenced-by-count", 0),
        "abstract": (paper.get("abstract", "")[:500] if paper.get("abstract") else ""),
        "source": "Crossref"
    }

# 针对性更强的搜索主题
queries = [
    "financial resource allocation efficiency industry",
    "financial mismatch industrial structure",
    "financial supply demand matching mechanism",
    "finance industry integration development",
    "financial support manufacturing upgrade",
    "industrial financial ecosystem regional",
    "credit allocation efficiency industry transformation",
]

all_papers = []

print("="*60)
print("精准文献检索 - 金融供给与产业需求适配")
print("="*60)

for query in queries:
    print(f"\n检索: {query}")

    results = search_crossref(query)
    print(f"  找到 {len(results)} 篇")

    for item in results:
        info = extract_paper_info(item)
        if info["title"] and info["title"] != "N/A":
            all_papers.append(info)

# 去重
unique_papers = []
seen_titles = set()
for p in all_papers:
    title = p.get('title', '')
    if title and title not in seen_titles:
        seen_titles.add(title)
        unique_papers.append(p)

# 按引用数排序
unique_papers.sort(key=lambda x: x.get('citations', 0), reverse=True)

print(f"\n\n{'='*60}")
print(f"去重后共 {len(unique_papers)} 篇高相关文献")
print('='*60)

# 保存结果
output = {
    "search_time": datetime.now().isoformat(),
    "query_count": len(queries),
    "total_papers": len(unique_papers),
    "papers": unique_papers
}

with open('literature_results.json', 'w', encoding='utf-8') as f:
    json.dump(output, f, ensure_ascii=False, indent=2)
print("结果已保存到 literature_results.json")

# 打印Top 30
print("\n\n" + "="*60)
print("TOP 30 高引用文献")
print("="*60)
for i, p in enumerate(unique_papers[:30]):
    title = p.get('title', 'N/A')[:65]
    year = p.get('year', 'N/A')
    citations = p.get('citations', 0)
    authors = p.get('authors', [])
    if authors:
        authors_str = ', '.join(authors[:2])
    else:
        authors_str = 'N/A'
    journal = p.get('journal', 'N/A')
    if len(journal) > 25:
        journal = journal[:25] + "..."

    print(f"\n{i+1:2d}. {title}")
    print(f"    [{year}] {authors_str}")
    print(f"    期刊: {journal} | 引用: {citations}")

print("\n\n检索完成!")