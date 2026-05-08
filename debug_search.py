import asyncio
import json
import sys
sys.path.insert(0, r'D:\panze（用户分身）\user\trae\.trae\skills\论文\academic-literature-search')

from agent import AcademicLiteratureSearchSkill

async def search_literature():
    skill = AcademicLiteratureSearchSkill()

    params = {
        "query": "financial supply industrial demand adaptation",
        "databases": ["semantic_scholar"],
        "max_results": 5,
        "output_format": "json"
    }

    result = await skill.execute(params)

    print("Result type:", type(result))
    print("Result:", json.dumps(result, ensure_ascii=False, indent=2)[:3000])

if __name__ == "__main__":
    asyncio.run(search_literature())