import asyncio
import json
import sys
sys.path.insert(0, r'D:\panze（用户分身）\user\trae\.trae\skills\论文\academic-literature-search')

from agent import AcademicLiteratureSearchSkill

async def search_literature():
    skill = AcademicLiteratureSearchSkill()

    queries = [
        ("financial supply side structural reform industrial transformation", ["semantic_scholar", "crossref"]),
        ("financial support industry upgrading regional economy", ["semantic_scholar", "crossref"]),
        ("SME financing industrial structure matching", ["semantic_scholar", "crossref"]),
        ("县域经济 金融 产业", ["semantic_scholar"]),
        ("金融供给侧 产业升级", ["semantic_scholar"]),
    ]

    all_papers = []

    for query, dbs in queries:
        print(f"\n{'='*60}")
        print(f"检索: {query}")
        print('='*60)

        params = {
            "query": query,
            "databases": dbs,
            "max_results": 80,
            "sort_by": "citations",
            "output_format": "json"
        }

        try:
            result = await skill.execute(params)

            if isinstance(result, dict):
                raw = result.get("results", "")
                if isinstance(raw, str):
                    data = json.loads(raw)
                    papers = data.get("papers", [])
                else:
                    papers = []

                print(f"找到 {len(papers)} 篇文献")

                for paper in papers[:5]:
                    title = paper.get('title', 'N/A')
                    if isinstance(title, str):
                        title = title[:80]
                    year = paper.get('year', 'N/A')
                    citations = paper.get('citations', 0)
                    venue = paper.get('venue', 'N/A')

                    print(f"  - {title} [{year}] (引用:{citations})")

                    all_papers.append(paper)

        except Exception as e:
            print(f"检索出错: {e}")

    # 去重并按引用数排序
    unique_papers = []
    seen_titles = set()
    for p in all_papers:
        title = p.get('title', '')
        if title and title not in seen_titles:
            seen_titles.add(title)
            unique_papers.append(p)

    unique_papers.sort(key=lambda x: x.get('citations', 0), reverse=True)

    print(f"\n\n{'='*60}")
    print(f"去重后共 {len(unique_papers)} 篇高相关文献")
    print('='*60)

    with open('literature_results.json', 'w', encoding='utf-8') as f:
        json.dump(unique_papers, f, ensure_ascii=False, indent=2)
    print("结果已保存到 literature_results.json")

    # 打印Top 30
    print("\n\n" + "="*60)
    print("TOP 30 高引用文献")
    print("="*60)
    for i, p in enumerate(unique_papers[:30]):
        title = p.get('title', 'N/A')[:70]
        year = p.get('year', 'N/A')
        citations = p.get('citations', 0)
        authors = p.get('authors', [])
        if isinstance(authors, list) and authors:
            authors_str = ', '.join([str(a)[:30] for a in authors[:2]])
        else:
            authors_str = 'N/A'
        print(f"{i+1:2d}. [{year}] {title}")
        print(f"      作者: {authors_str} | 引用: {citations}")

    return unique_papers

if __name__ == "__main__":
    asyncio.run(search_literature())