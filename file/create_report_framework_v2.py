# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

def set_cell_shading(cell, color):
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), color)
    cell._tc.get_or_add_tcPr().append(shading_elm)

def create_report():
    doc = Document()

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    # 标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('运动鞋服行业研究报告总体框架')
    run.bold = True
    run.font.size = Pt(22)

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = subtitle.add_run('复赛阶段 | 战略投资顾问视角')
    run.font.size = Pt(14)
    doc.add_paragraph()

    # ========== 第一部分：赛道与角色配置 ==========
    h1 = doc.add_paragraph()
    h1.add_run('第一部分：赛道与角色配置').bold = True
    h1.runs[0].font.size = Pt(16)

    table_intro = doc.add_table(rows=5, cols=2)
    table_intro.style = 'Table Grid'

    intro_data = [
        ['赛道名称', '颜值经济前线：美妆穿搭 → 运动鞋服'],
        ['赛道定义', '融合运动科技（如碳板缓震）与潮流美学的鞋服产品。既满足马拉松、体测等硬核运动需求，也适配日常街头穿搭，主打"专业科技"与"运动生活方式"的结合。'],
        ['线上数据源', '得物APP销量及用户评价；小红书穿搭笔记；品牌天猫旗舰店月销；运动APP社区'],
        ['线下调研点', '校园内穿logo服装的比例；体育课装备品牌分布；折扣店/奥莱客群分布'],
        ['典型企业', '李宁、安踏、特步、FILA、MAIA ACTIVE']
    ]

    for row_idx, row_data in enumerate(intro_data):
        for col_idx, cell_text in enumerate(row_data):
            cell = table_intro.rows[row_idx].cells[col_idx]
            cell.text = cell_text
            if col_idx == 0:
                cell.paragraphs[0].runs[0].bold = True
                set_cell_shading(cell, 'D9E2F3')

    doc.add_paragraph()

    # 角色配置
    p_role = doc.add_paragraph()
    p_role.add_run('选定角色：').bold = True
    p_role.add_run('战略投资顾问')
    p_role.runs[1].bold = True

    p_focus = doc.add_paragraph()
    p_focus.add_run('角色聚焦：').bold = True
    p_focus.add_run('"发展方向"，判断行业发展走势')

    p_tasks = doc.add_paragraph()
    p_tasks.add_run('核心任务：').bold = True
    doc.add_paragraph('• 分析行业生命周期阶段、驱动力、拐点')
    doc.add_paragraph('• 研究技术演进路径、政策走向、消费趋势')
    doc.add_paragraph('• 判断行业供需变化、竞争态势演变')
    doc.add_paragraph('• 给出战略建议（进入/扩张/转型/退出）')

    doc.add_paragraph()

    # ========== 第二部分：共性研究维度 ==========
    h2 = doc.add_paragraph()
    h2.add_run('第二部分：共性研究维度（共3个，固定不变）').bold = True
    h2.runs[0].font.size = Pt(16)

    doc.add_paragraph('共性维度是所有参赛队伍都需要完成的部分，体现研究的规范性和完整性。')

    table_common = doc.add_table(rows=4, cols=4)
    table_common.style = 'Table Grid'

    headers = ['序号', '维度名称', '核心问题', '撰写要点']
    for i, header in enumerate(headers):
        cell = table_common.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'D9E2F3')

    common_data = [
        ['共性维度1', '行业定义', '运动鞋服行业的本质是什么？与普通运动装备、潮流服饰有何区别？', '• 一句话核心定义\n• 突出"专业科技+运动生活方式"融合\n• 引用权威来源佐证'],
        ['共性维度2', '行业分类', '运动鞋服行业如何细分？各细分市场的规模与特征？', '• 按品类分（鞋/服/配件）\n• 按场景分（专业运动/休闲运动）\n• 按价格带分（高端/中端/大众）'],
        ['共性维度3', '宏观PEST分析', '哪些宏观因素影响运动鞋服行业发展？', '• P政治：体育政策、国货支持政策\n• E经济：居民消费能力、体育消费支出\n• S社会：健康意识、Z世代消费观\n• T技术：材料创新、智能穿戴\n• E环境：可持续发展、环保材料\n• L法律：行业标准、知识产权']
    ]

    for row_idx, row_data in enumerate(common_data):
        for col_idx, cell_text in enumerate(row_data):
            table_common.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第三部分：场景维度选择 ==========
    h3 = doc.add_paragraph()
    h3.add_run('第三部分：场景研究维度（5个，从以下选项中选择）').bold = True
    h3.runs[0].font.size = Pt(16)

    doc.add_paragraph('场景维度需要结合"战略投资顾问"角色定位，从行业发展方向角度选择最能体现投资价值的维度。')

    # 备选维度总览
    p_alternative = doc.add_paragraph()
    p_alternative.add_run('【备选维度总览】（20个备选）').bold = True

    all_dimensions = [
        ['市场规模与增速测算', '主流商业模式分类', '估值建模与对标', '融资轮次与资本路径'],
        ['供应链集中度与壁垒', '行业品牌梯队与竞争格局', '全渠道营销矩阵', '社媒声量与舆情分析'],
        ['核心消费人群画像', '价格体系与定价策略', '产品生命周期管理', '核心卖点与差异化'],
        ['研发趋势与技术壁垒', '消费者痛点与需求', '市场集中度分析', '竞争阵营与梯队划分'],
        ['行业进入壁垒分析', '替代品威胁分析', '渠道渗透率与覆盖度', '数据合规和信息安全']
    ]

    table_all = doc.add_table(rows=5, cols=4)
    table_all.style = 'Table Grid'
    for row_idx, row_data in enumerate(all_dimensions):
        for col_idx, cell_text in enumerate(row_data):
            table_all.rows[row_idx].cells[col_idx].text = cell_text
            table_all.rows[row_idx].cells[col_idx].paragraphs[0].runs[0].font.size = Pt(9)

    doc.add_paragraph()

    # 推荐5个维度
    p_recommend = doc.add_paragraph()
    p_recommend.add_run('【推荐5个场景维度】').bold = True
    p_recommend.add_run('（基于战略投资顾问角色，与往届冠军作品对标）')
    p_recommend.runs[0].font.size = Pt(12)

    table_scene = doc.add_table(rows=6, cols=4)
    table_scene.style = 'Table Grid'

    headers_scene = ['序号', '维度名称', '核心问题', '数据来源与研究方法']
    for i, header in enumerate(headers_scene):
        cell = table_scene.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    scene_data = [
        ['场景维度1', '市场规模与增速测算', '运动鞋服行业整体市场规模多大？增速如何？哪些细分赛道增长最快？', '• 数据来源：艾瑞咨询、Statita、上市公司财报\n• 研究方法：市场测算模型、趋势外推'],
        ['场景维度2', '竞争阵营与梯队划分', '运动鞋服市场玩家如何分层？国产品牌vs国际品牌的竞争态势？', '• 数据来源：得物销量、天猫月销、线下门店调研\n• 研究方法：市场份额测算、竞争地图绘制'],
        ['场景维度3', '核心消费人群画像', '谁是运动鞋服的核心买家？Z世代/女性运动者的需求有何不同？', '• 数据来源：小红书评论、得物评价、问卷调研\n• 研究方法：用户画像分析、行为路径研究'],
        ['场景维度4', '研发趋势与技术壁垒', '碳板缓震、环保材料等技术创新的商业化前景？哪些技术构成核心壁垒？', '• 数据来源：品牌发布会、专利检索、行业专家访谈\n• 研究方法：技术成熟度评估、专利分析'],
        ['场景维度5', '行业进入壁垒分析', '新品牌进入运动鞋服行业的难度如何？头部品牌的护城河是什么？', '• 数据来源：行业报告、财报分析、竞品调研\n• 研究方法：五力模型、价值链分析']
    ]

    for row_idx, row_data in enumerate(scene_data):
        for col_idx, cell_text in enumerate(row_data):
            table_scene.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # 备选维度建议
    p_alt = doc.add_paragraph()
    p_alt.add_run('【备选扩展维度】（如需从20个选项中替换，可考虑）').bold = True

    table_alt = doc.add_table(rows=4, cols=3)
    table_alt.style = 'Table Grid'

    headers_alt = ['可替换维度', '核心问题', '替换理由']
    for i, header in enumerate(headers_alt):
        cell = table_alt.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    alt_data = [
        ['价格体系与定价策略', '不同价格带的产品分布如何？国产品牌是否有溢价能力？', '可替换"行业进入壁垒"，深化竞争分析'],
        ['社媒声量与舆情分析', '国货品牌在社交媒体上的声量如何？"国货之光"是否成立？', '可替换"核心消费人群画像"，强化品牌分析'],
        ['替代品威胁分析', '运动鞋服的替代品有哪些？休闲时尚服饰对运动鞋服的冲击？', '可替换"研发趋势与技术壁垒"，从需求端分析']
    ]

    for row_idx, row_data in enumerate(alt_data):
        for col_idx, cell_text in enumerate(row_data):
            table_alt.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第四部分：往届优秀作品建议 ==========
    h4 = doc.add_paragraph()
    h4.add_run('第四部分：往届优秀作品各部分撰写建议').bold = True
    h4.runs[0].font.size = Pt(16)

    doc.add_paragraph('基于对往届TOP3获奖作品（冠军-智能穿戴、亚军-美妆护肤、季军-新能源出行）的分析：')

    table_advice = doc.add_table(rows=9, cols=3)
    table_advice.style = 'Table Grid'

    headers_advice = ['报告章节', '冠军作品亮点', '撰写建议']
    for i, header in enumerate(headers_advice):
        cell = table_advice.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    advice_data = [
        ['行业定义（共性1）', '冠军作品用"一句话定义+市场规模图表"快速建立认知', '开篇简洁有力，用数据图表直观展示行业规模，避免冗长文字叙述'],
        ['行业分类（共性2）', '亚军作品用"树状图"展示行业细分，清晰直观', '用图表展示行业分类体系，标注各细分市场规模'],
        ['PEST分析（共性3）', '季军作品将政策梳理成时间线，逻辑清晰可追溯', '政策分析要有时间线，配合政策文件截图或汇总表'],
        ['市场规模（场景1）', '冠军作品给出2017-2030年市场规模预测，增速先高后缓', '引用权威数据源，标注数据来源；给出未来5年预测和驱动因素'],
        ['竞争格局（场景2）', '冠军作品用"核心概括+机遇挑战"双栏对比，视觉冲击强', '用表格或图表对比头部品牌策略；分析市场份额变化趋势'],
        ['消费者洞察（场景3）', '亚军作品突出"成分党崛起""国货崛起"等热点洞察', '结合热点概念（如"城市夜跑""运动社交化"）进行消费者分析'],
        ['技术壁垒（场景4）', '冠军作品用"技术突破+商业化困境"辩证分析', '技术分析不要只讲优点，要分析技术可靠性和商业化挑战'],
        ['进入壁垒（场景5）', '冠军作品用"核心概括"提炼产业链特点，一目了然', '用图表展示进入壁垒要素，量化分析壁垒强度']
    ]

    for row_idx, row_data in enumerate(advice_data):
        for col_idx, cell_text in enumerate(row_data):
            table_advice.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第五部分：团队协作指南 ==========
    h5 = doc.add_paragraph()
    h5.add_run('第五部分：团队协作与分工建议').bold = True
    h5.runs[0].font.size = Pt(16)

    doc.add_paragraph('为确保小组成员内容协调性最大，建议按以下方式分工：')

    table_collab = doc.add_table(rows=5, cols=3)
    table_collab.style = 'Table Grid'

    headers_collab = ['成员', '负责维度', '交付物']
    for i, header in enumerate(headers_collab):
        cell = table_collab.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'DDEBF7')

    collab_data = [
        ['成员A（负责人）', '共性维度全部 + 统筹协调', '行业定义+行业分类+PEST分析章节 + 报告统筹整合'],
        ['成员B', '场景维度1（市场规模）+ 场景维度2（竞争格局）', '市场规模章节 + 竞争格局章节'],
        ['成员C', '场景维度3（消费人群）+ 场景维度4（技术壁垒）', '消费者洞察章节 + 技术创新章节'],
        ['成员D', '场景维度5（进入壁垒）+ AI智能体搭建', '进入壁垒章节 + 智能体访问链接 + Skills文档']
    ]

    for row_idx, row_data in enumerate(collab_data):
        for col_idx, cell_text in enumerate(row_data):
            table_collab.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第六部分：关键时间节点 ==========
    h6 = doc.add_paragraph()
    h6.add_run('第六部分：关键时间节点').bold = True
    h6.runs[0].font.size = Pt(16)

    table_time = doc.add_table(rows=6, cols=2)
    table_time.style = 'Table Grid'

    headers_time = ['时间节点', '任务']
    for i, header in enumerate(headers_time):
        cell = table_time.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'E2EFDA')

    time_data = [
        ['5月5日前', '完成框架确认 + 各维度数据采集方案制定'],
        ['5月10日前', '共性维度初稿完成 + 场景维度数据采集完成'],
        ['5月15日前', '各维度章节初稿完成（各成员负责章节汇总）'],
        ['5月20日前', '交叉审核 + 数据溯源核查 + AI智能体搭建'],
        ['5月25日前', '终稿定稿 + 格式统一 + 提交']
    ]

    for row_idx, row_data in enumerate(time_data):
        for col_idx, cell_text in enumerate(row_data):
            table_time.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第七部分：数据来源汇总 ==========
    h7 = doc.add_paragraph()
    h7.add_run('第七部分：推荐数据来源').bold = True
    h7.runs[0].font.size = Pt(16)

    table_data = doc.add_table(rows=9, cols=2)
    table_data.style = 'Table Grid'

    headers_data = ['数据类型', '推荐来源']
    for i, header in enumerate(headers_data):
        cell = table_data.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FFF2CC')

    data_sources = [
        ['市场规模', '艾瑞咨询、Statita、前瞻产业研究院、上市公司财报（李宁/安踏年报）'],
        ['电商数据', '得物销量/评价、天猫旗舰店月销、京东运动类目排名'],
        ['社交媒体', '小红书穿搭笔记、抖音运动话题、微博运动KOL讨论'],
        ['用户评价', '得物评论（重点）、天猫追评、知乎运动话题'],
        ['线下调研', '校园问卷、门店访谈、奥莱客流观察'],
        ['政策文件', '国家体育总局、商务部、国务院政策文件'],
        ['技术专利', '国家知识产权局、智慧芽专利数据库'],
        ['行业媒体', '36氪、懒熊体育、虎嗅、亿邦动力']
    ]

    for row_idx, row_data in enumerate(data_sources):
        for col_idx, cell_text in enumerate(row_data):
            table_data.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # ========== 第八部分：评分维度提示 ==========
    h8 = doc.add_paragraph()
    h8.add_run('第八部分：复赛评分维度提示').bold = True
    h8.runs[0].font.size = Pt(16)

    doc.add_paragraph('根据往届比赛规则，复赛评分主要关注：')

    table_score = doc.add_table(rows=5, cols=2)
    table_score.style = 'Table Grid'

    headers_score = ['评分维度', '关键要点']
    for i, header in enumerate(headers_score):
        cell = table_score.rows[0].cells[i]
        cell.text = header
        cell.paragraphs[0].runs[0].bold = True
        set_cell_shading(cell, 'FCE4D6')

    score_data = [
        ['观点质量', '核心观点是否鲜明？判断是否基于数据？有无战略投资顾问的洞察力？'],
        ['逻辑清晰度', '框架是否清晰？维度之间是否环环相扣？结论是否有据可循？'],
        ['数据支撑度', '数据是否真实可靠？是否有多元化数据源？数据来源是否可溯源？'],
        ['AI工具应用', 'AI智能体是否基于研报知识搭建？Skills是否规范？Workflow是否清晰？']
    ]

    for row_idx, row_data in enumerate(score_data):
        for col_idx, cell_text in enumerate(row_data):
            table_score.rows[row_idx + 1].cells[col_idx].text = cell_text

    doc.add_paragraph()

    # 结尾
    ending = doc.add_paragraph()
    ending.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = ending.add_run('—— 预祝你们在复赛中取得优异成绩！')
    run.italic = True
    run.font.size = Pt(12)

    # 保存
    output_dir = r'D:\panze（用户分身）\user\trae\file'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '运动鞋服行业研究报告总体框架_复赛版_2026-05-02.docx')
    doc.save(output_path)
    print(f'报告已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_report()