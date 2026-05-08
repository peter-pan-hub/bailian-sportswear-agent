import asyncio
import json
import sys
sys.path.insert(0, r'D:\panze（用户分身）\user\trae\.trae\skills\论文\academic-literature-search')

from agent import AcademicLiteratureSearchSkill

async def search_literature():
    skill = AcademicLiteratureSearchSkill()

    queries = [
        ("金融供给 产业需求 适配度", ["semantic_scholar"]),
        ("金融结构 产业结构 匹配度", ["semantic_scholar"]),
        ("financial supply industrial demand", ["semantic_scholar", "crossref"]),
        ("regional financial industrial matching", ["semantic_scholar", "crossref"]),
    ]

    all_papers = []

    for query, dbs in queries:
        print(f"\n{'='*60}")
        print(f"检索: {query}")
        print('='*60)

        params = {
            "query": query,
            "databases": dbs,
            "max_results": 50,
            "sort_by": "citations",
            "output_format": "json"
        }

        try:
            result = await skill.execute(params)

            # 解析JSON字符串
            if isinstance(result, dict):
                raw = result.get("results", "")
                if isinstance(raw, str):
                    data = json.loads(raw)
                    papers = data.get("papers", [])
                else:
                    papers = []

                print(f"找到 {len(papers)} 篇文献")

                for i, paper in enumerate(papers[:10]):
                    title = paper.get('title', 'N/A')
                    if isinstance(title, str):
                        title = title[:80]
                    authors = paper.get('authors', [])
                    if isinstance(authors, list):
                        authors_str = ', '.join([str(a) for a in authors[:3]])
                    else:
                        authors_str = str(authors)[:50]
                    year = paper.get('year', 'N/A')
                    citations = paper.get('citations', 0)
                    venue = paper.get('venue', 'N/A')

                    print(f"\n  [{i+1}] {title}")
                    print(f"      作者: {authors_str}")
                    print(f"      年份: {year} | 引用: {citations} | 来源: {venue}")

                    all_papers.append(paper)

        except Exception as e:
            import traceback
            print(f"检索出错: {e}")
            traceback.print_exc()

    # 去重
    unique_papers = []
    seen_titles = set()
    for p in all_papers:
        title = p.get('title', '')
        if title and title not in seen_titles:
            seen_titles.add(title)
            unique_papers.append(p)

    print(f"\n\n{'='*60}")
    print(f"去重后共 {len(unique_papers)} 篇高相关文献")
    print('='*60)

    # 按引用数排序
    unique_papers.sort(key=lambda x: x.get('citations', 0), reverse=True)

    # 保存结果
    with open('literature_results.json', 'w', encoding='utf-8') as f:
        json.dump(unique_papers, f, ensure_ascii=False, indent=2)
    print("结果已保存到 literature_results.json")

    # 打印Top 20
    print("\n\n" + "="*60)
    print("TOP 20 高引用文献")
    print("="*60)
    for i, p in enumerate(unique_papers[:20]):
        title = p.get('title', 'N/A')[:70]
        year = p.get('year', 'N/A')
        citations = p.get('citations', 0)
        print(f"{i+1:2d}. [{year}] {title} (引用:{citations})")

    return unique_papers

if __name__ == "__main__":
    results = asyncio.run(search_literature())