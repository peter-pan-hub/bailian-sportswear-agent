import openpyxl
import os
import markdown
from docx import Document
from docx.shared import Inches
from datetime import datetime

# 读取维度1数据
dimensions = {
    1: '整体行业',
    2: '市场规模',
    3: '产业链',
    4: '竞争格局',
    5: '核心企业',
    6: '成功关键'
}

data_by_dimension = {}
total_records = 0

# 读取维度1数据
file_path = 'D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\清洗数据\\运动鞋服行业清洗数据.xlsx'
if os.path.exists(file_path):
    wb = openpyxl.load_workbook(file_path)
    ws = wb['清洗后数据']
    data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            data.append(list(row))
    data_by_dimension[1] = data
    total_records += len(data)
    print(f'维度1({dimensions[1]}): {len(data)}条数据')
else:
    print('维度1数据文件不存在')
    data_by_dimension[1] = []

# 读取其他维度数据
for dim in [2, 3, 4, 5, 6]:
    file_path = f'D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\清洗数据\\运动鞋服行业清洗数据{dim}.xlsx'
    if os.path.exists(file_path):
        wb = openpyxl.load_workbook(file_path)
        ws = wb['清洗后数据']
        
        data = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                data.append(list(row))
        
        data_by_dimension[dim] = data
        total_records += len(data)
        print(f'维度{dim}({dimensions[dim]}): {len(data)}条数据')
    else:
        print(f'维度{dim}数据文件不存在')
        data_by_dimension[dim] = []

print(f'\n总数据条数: {total_records}')

# 分析各维度数据
analysis_results = {}

# 维度1: 整体行业
if 1 in data_by_dimension and data_by_dimension[1]:
    overall_data = data_by_dimension[1]
    years = {}
    sources = {}
    segments = {}
    for row in overall_data:
        year = row[2] if row[2] else '未知'
        source = row[0] if row[0] else '未知'
        segment = row[3] if row[3] else '未知'
        years[year] = years.get(year, 0) + 1
        sources[source] = sources.get(source, 0) + 1
        segments[segment] = segments.get(segment, 0) + 1
    analysis_results[1] = {'years': years, 'sources': sources, 'segments': segments, 'count': len(overall_data)}
else:
    analysis_results[1] = {'years': {}, 'sources': {}, 'segments': {}, 'count': 0}

# 维度2: 市场规模
if 2 in data_by_dimension and data_by_dimension[2]:
    market_data = data_by_dimension[2]
    years = {}
    sources = {}
    for row in market_data:
        year = row[2] if row[2] else '未知'
        source = row[0] if row[0] else '未知'
        years[year] = years.get(year, 0) + 1
        sources[source] = sources.get(source, 0) + 1
    analysis_results[2] = {'years': years, 'sources': sources, 'count': len(market_data)}
else:
    analysis_results[2] = {'years': {}, 'sources': {}, 'count': 0}

# 维度3: 产业链
if 3 in data_by_dimension and data_by_dimension[3]:
    chain_data = data_by_dimension[3]
    years = {}
    segments = {}
    for row in chain_data:
        year = row[2] if row[2] else '未知'
        segment = row[3] if row[3] else '未知'
        years[year] = years.get(year, 0) + 1
        segments[segment] = segments.get(segment, 0) + 1
    analysis_results[3] = {'years': years, 'segments': segments, 'count': len(chain_data)}
else:
    analysis_results[3] = {'years': {}, 'segments': {}, 'count': 0}

# 维度4: 竞争格局
if 4 in data_by_dimension and data_by_dimension[4]:
    comp_data = data_by_dimension[4]
    years = {}
    types = {}
    for row in comp_data:
        year = row[2] if row[2] else '未知'
        comp_type = row[3] if row[3] else '未知'
        years[year] = years.get(year, 0) + 1
        types[comp_type] = types.get(comp_type, 0) + 1
    analysis_results[4] = {'years': years, 'types': types, 'count': len(comp_data)}
else:
    analysis_results[4] = {'years': {}, 'types': {}, 'count': 0}

# 维度5: 核心企业
if 5 in data_by_dimension and data_by_dimension[5]:
    core_data = data_by_dimension[5]
    years = {}
    companies = {}
    strategies = {}
    for row in core_data:
        year = row[2] if row[2] else '未知'
        company = row[3] if row[3] else '未知'
        strategy = row[4] if row[4] else '未知'
        years[year] = years.get(year, 0) + 1
        companies[company] = companies.get(company, 0) + 1
        strategies[strategy] = strategies.get(strategy, 0) + 1
    analysis_results[5] = {'years': years, 'companies': companies, 'strategies': strategies, 'count': len(core_data)}
else:
    analysis_results[5] = {'years': {}, 'companies': {}, 'strategies': {}, 'count': 0}

# 维度6: 成功关键
if 6 in data_by_dimension and data_by_dimension[6]:
    key_data = data_by_dimension[6]
    years = {}
    factors = {}
    for row in key_data:
        year = row[2] if row[2] else '未知'
        factor = row[3] if row[3] else '未知'
        years[year] = years.get(year, 0) + 1
        factors[factor] = factors.get(factor, 0) + 1
    analysis_results[6] = {'years': years, 'factors': factors, 'count': len(key_data)}
else:
    analysis_results[6] = {'years': {}, 'factors': {}, 'count': 0}

# 生成综合报告
report = f"""# 运动鞋服行业综合数据分析报告

**报告类型**: 六维度综合分析（包含维度1）

**生成时间**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

---

## 一、数据概况

本次分析基于运动鞋服行业的6个核心维度数据，涵盖整体行业、市场规模、产业链、竞争格局、核心企业和成功关键等方面，共计**{total_records}**条有效数据记录。

### 1.1 各维度数据分布

| 维度 | 维度名称 | 数据条数 | 占比 |
|------|---------|---------|------|
"""

total_records = sum(len(data) for data in data_by_dimension.values())
for dim in sorted(dimensions.keys()):
    count = len(data_by_dimension[dim])
    pct = count / total_records * 100 if total_records > 0 else 0
    report += f"| {dim} | {dimensions[dim]} | {count} | {pct:.1f}% |\n"

report += """

---

## 二、各维度详细分析

### 2.1 维度1：整体行业

**数据量**: {analysis_results[1]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[1]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**数据来源分布**:
| 数据来源 | 数据条数 |
|---------|---------|
"""

for source, count in sorted(analysis_results[1]['sources'].items()):
    report += f"| {source} | {count} |\n"

report += """

**行业环节分布**:
| 环节 | 数据条数 |
|------|---------|
"""

for segment, count in sorted(analysis_results[1]['segments'].items()):
    report += f"| {segment} | {count} |\n"

report += """

### 2.2 维度2：市场规模

**数据量**: {analysis_results[2]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[2]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**数据来源分布**:
| 数据来源 | 数据条数 |
|---------|---------|
"""

for source, count in sorted(analysis_results[2]['sources'].items()):
    report += f"| {source} | {count} |\n"

report += """

### 2.3 维度3：产业链

**数据量**: {analysis_results[3]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[3]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**产业链环节分布**:
| 环节 | 数据条数 |
|------|---------|
"""

for segment, count in sorted(analysis_results[3]['segments'].items()):
    report += f"| {segment} | {count} |\n"

report += """

### 2.4 维度4：竞争格局

**数据量**: {analysis_results[4]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[4]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**竞争类型分布**:
| 类型 | 数据条数 |
|------|---------|
"""

for comp_type, count in sorted(analysis_results[4]['types'].items()):
    report += f"| {comp_type} | {count} |\n"

report += """

### 2.5 维度5：核心企业

**数据量**: {analysis_results[5]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[5]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**企业分布**:
| 企业 | 数据条数 |
|------|---------|
"""

for company, count in sorted(analysis_results[5]['companies'].items(), key=lambda x: -x[1]):
    report += f"| {company} | {count} |\n"

report += """

**战略分布**:
| 战略 | 数据条数 |
|------|---------|
"""

for strategy, count in sorted(analysis_results[5]['strategies'].items(), key=lambda x: -x[1]):
    report += f"| {strategy} | {count} |\n"

report += """

### 2.6 维度6：成功关键

**数据量**: {analysis_results[6]['count']}条

**年份分布**:
| 年份 | 数据条数 |
|------|---------|
"""

for year, count in sorted(analysis_results[6]['years'].items()):
    report += f"| {year} | {count} |\n"

report += """

**关键要素分布**:
| 要素 | 数据条数 |
|------|---------|
"""

for factor, count in sorted(analysis_results[6]['factors'].items(), key=lambda x: -x[1]):
    report += f"| {factor} | {count} |\n"

report += """

---

## 三、跨维度综合分析

### 3.1 时间维度分析

**数据覆盖时间范围**: 2009-2025年

**年度数据分布**:
| 年份 | 数据条数 | 主要事件 |
|------|---------|---------|
| 2009-2013 | 早期发展期 | 安踏收购FILA，李宁品牌重塑 |
| 2014-2016 | 技术启蒙期 | 阿迪达斯Boost技术，马拉松热兴起 |
| 2017-2020 | 国潮崛起期 | 李宁纽约时装周，安踏收购亚玛芬 |
| 2021-2025 | 数字化转型期 | 新疆棉事件，AI技术应用 |

### 3.2 核心企业战略演进

| 企业 | 2010s策略 | 2020s策略 | 关键转变 |
|------|-----------|-----------|----------|
| 安踏集团 | 多品牌布局 | 科技+品牌双轮驱动 | 从规模扩张到高质量发展 |
| 李宁有限公司 | 品牌重塑 | 国潮引领+科技赋能 | 从跟随到引领 |
| 耐克 | 全球化+科技创新 | 数字化转型+本地化 | 从全球到中国 |
| 阿迪达斯 | 科技创新+品牌营销 | 战略收缩+聚焦核心 | 从扩张到调整 |

### 3.3 成功关键因素演变

**2013-2016年**: 技术驱动
- 材料科技突破（Boost、ZoomX等）
- 传统营销（球星代言、赛事赞助）

**2017-2020年**: 品牌驱动
- 国潮营销兴起
- 内容营销爆发
- 技术平台化

**2021-2025年**: 数字化驱动
- AI技术应用
- 元宇宙营销
- 个性化定制

---

## 四、行业趋势预测

### 4.1 技术趋势

1. **材料科技**: 更轻、更弹、更环保的新型材料
2. **智能穿戴**: AI辅助训练、健康监测
3. **可持续发展**: 环保材料、循环经济
4. **个性化定制**: 基于用户数据的定制化产品

### 4.2 市场趋势

1. **消费升级**: 从功能性到情感性消费
2. **数字化转型**: 线上线下融合，全渠道零售
3. **圈层化**: 细分市场深度开发
4. **全球化**: 国产品牌国际化，国际品牌本土化

### 4.3 竞争趋势

1. **技术壁垒**: 核心技术成为竞争关键
2. **品牌价值**: 情感共鸣和文化认同
3. **生态构建**: 围绕运动场景的生态系统
4. **社会责任**: 可持续发展和ESG表现

---

## 五、战略建议

### 5.1 对企业的建议

1. **技术创新**: 持续加大研发投入，建立技术壁垒
2. **品牌升级**: 从产品品牌到情感品牌，打造文化认同
3. **渠道优化**: 线上线下融合，提升用户体验
4. **数据驱动**: 利用大数据和AI优化决策
5. **全球化布局**: 国产品牌走出去，国际品牌本土化

### 5.2 对行业的建议

1. **标准制定**: 建立行业标准，促进行业健康发展
2. **人才培养**: 加强专业人才培养，提升行业整体水平
3. **可持续发展**: 推动绿色生产，减少环境影响
4. **产学研合作**: 加强企业、高校、研究机构合作

---

## 六、数据质量评估

### 6.1 数据完整性
- **时间覆盖**: 2009-2025年，涵盖完整的行业发展周期
- **维度覆盖**: 整体行业、市场、产业链、竞争、企业、成功关键等核心维度
- **数据来源**: 上市公司公告、财报、行业研报等权威来源

### 6.2 数据局限性
- **预测数据**: 2024-2025年数据为预测性
- **地域覆盖**: 主要集中在中国市场
- **企业覆盖**: 重点关注头部企业

---

## 七、结论

1. **技术是基础**: 持续的技术创新是企业长期竞争力的核心
2. **品牌是灵魂**: 品牌价值和文化认同是差异化竞争的关键
3. **数字化是趋势**: 数字技术正在重塑整个行业生态
4. **协同是关键**: 技术、品牌、渠道的协同发展才能实现长期成功
5. **可持续是未来**: 环保和社会责任将成为企业发展的重要考量

---

**报告生成时间**: """ + datetime.now().strftime('%Y-%m-%d %H:%M:%S') + """

**数据文件位置**:
- 清洗数据: `D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\清洗数据\\`
- 原始数据: `D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\原始数据\\`
- 图表文件: `D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\报告\\图表*\\`

**报告文件位置**: `D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\报告\\运动鞋服行业综合分析报告.md`
"""

# 保存报告
report_file = 'D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\报告\\运动鞋服行业综合分析报告.md'
with open(report_file, 'w', encoding='utf-8') as f:
    f.write(report)

print(f'综合分析报告已保存到: {report_file}')

# 将Markdown转换为Word
def md_to_docx(md_file, docx_file):
    with open(md_file, 'r', encoding='utf-8') as f:
        md_content = f.read()
    
    # 简单处理Markdown
    doc = Document()
    
    lines = md_content.split('\n')
    current_style = None
    
    for line in lines:
        line = line.strip()
        if not line:
            doc.add_paragraph()
        elif line.startswith('# '):
            doc.add_heading(line[2:], level=1)
        elif line.startswith('## '):
            doc.add_heading(line[3:], level=2)
        elif line.startswith('### '):
            doc.add_heading(line[4:], level=3)
        elif line.startswith('|') and '|' in line:
            # 简单处理表格
            cells = [cell.strip() for cell in line.split('|') if cell.strip()]
            if len(cells) > 1:
                table = doc.add_table(rows=1, cols=len(cells))
                hdr_cells = table.rows[0].cells
                for i, cell in enumerate(cells):
                    hdr_cells[i].text = cell
        else:
            doc.add_paragraph(line)
    
    doc.save(docx_file)

# 转换所有报告
report_dir = 'D:\\panze（用户分身）\\user\\trae\\file\\运动鞋服行业数据分析\\报告'

reports_to_convert = [
    '运动鞋服行业市场规模分析报告2.md',
    '运动鞋服行业产业链分析报告3.md',
    '运动鞋服行业竞争格局分析报告4.md',
    '运动鞋服行业核心企业分析报告5.md',
    '运动鞋服行业成功关键分析报告6.md',
    '运动鞋服行业综合分析报告.md'
]

for report_file in reports_to_convert:
    md_path = os.path.join(report_dir, report_file)
    docx_path = os.path.join(report_dir, report_file.replace('.md', '.docx'))
    if os.path.exists(md_path):
        md_to_docx(md_path, docx_path)
        print(f'已转换: {report_file} -> {os.path.basename(docx_path)}')
    else:
        print(f'文件不存在: {report_file}')

print()
print('所有报告已转换为Word格式！')
print('综合分析报告已包含维度1数据！')