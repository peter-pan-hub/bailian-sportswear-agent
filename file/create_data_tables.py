# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

def set_cell_style(cell, font_bold=False, fill_color=None, font_size=10, alignment='center'):
    cell.font = Font(name='微软雅黑', bold=font_bold, size=font_size)
    if fill_color:
        cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
    cell.alignment = Alignment(horizontal=alignment, vertical='center', wrap_text=True)
    cell.border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

def create_data_tables():
    wb = openpyxl.Workbook()
    header_fill = '1F4E79'
    header_font_color = 'FFFFFF'
    sub_header_fill = 'D6E4F0'

    # ======== Sheet 1: 市场规模数据 ========
    ws1 = wb.active
    ws1.title = '市场规模数据'

    # Title
    ws1.merge_cells('A1:D1')
    ws1['A1'] = '中国运动鞋服行业市场规模（多源数据汇总）'
    set_cell_style(ws1['A1'], font_bold=True, font_size=14, alignment='left')

    # Section 1: 艾媒咨询数据
    ws1.merge_cells('A3:D3')
    ws1['A3'] = '数据源1：艾媒咨询 - 中国运动鞋服行业市场规模（2021-2030E）'
    set_cell_style(ws1['A3'], font_bold=True, fill_color='E2EFDA', font_size=11, alignment='left')

    headers = ['年份', '市场规模（亿元）', '数据类型', '说明']
    for i, h in enumerate(headers, 1):
        cell = ws1.cell(row=4, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    iimedia_data = [
        ['2021', '3,858', '实测', '艾媒咨询实测数据'],
        ['2022', '4,398', '实测', '艾媒咨询实测数据'],
        ['2023', '4,926', '实测', '同比增长约12%'],
        ['2024', '5,425', '实测', '同比增长10.13%'],
        ['2025E', '5,989', '预测', '艾媒咨询预测值'],
        ['2026E', '6,522', '预测', '艾媒咨询预测值'],
        ['2027E', '7,044', '预测', '艾媒咨询预测值'],
        ['2028E', '7,713', '预测', '艾媒咨询预测值'],
        ['2029E', '8,361', '预测', '艾媒咨询预测值'],
        ['2030E', '8,963', '预测', '十年翻倍增长'],
    ]
    for r, row_data in enumerate(iimedia_data, 5):
        for c, val in enumerate(row_data, 1):
            cell = ws1.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # Section 2: 其他机构数据
    ws1.merge_cells('A17:D17')
    ws1['A17'] = '数据源2：其他权威机构数据（交叉验证）'
    set_cell_style(ws1['A17'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    other_headers = ['年份', '市场规模（亿元）', '数据来源', '备注']
    for i, h in enumerate(other_headers, 1):
        cell = ws1.cell(row=18, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    other_data = [
        ['2017', '2,215', '观研天下', '2017年实测数据'],
        ['2019', '3,197', '前瞻产业研究院', '2019年实测数据'],
        ['2022', '4,157', '观研天下', '口径差异：艾媒为4,398亿'],
    ]
    for r, row_data in enumerate(other_data, 19):
        for c, val in enumerate(row_data, 1):
            cell = ws1.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # Section 3: 综合汇总
    ws1.merge_cells('A24:D24')
    ws1['A24'] = '数据源3：多源数据汇总表（仅含明确来源数据点）'
    set_cell_style(ws1['A24'], font_bold=True, fill_color='FFF2CC', font_size=11, alignment='left')

    summary_headers = ['年份', '市场规模（亿元）', '权威来源', '备注']
    for i, h in enumerate(summary_headers, 1):
        cell = ws1.cell(row=25, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    summary_data = [
        ['2017', '2,215', '观研天下', '—'],
        ['2019', '3,197', '前瞻产业研究院', '—'],
        ['2021', '3,858', '艾媒咨询', '—'],
        ['2022', '4,398', '艾媒咨询', '亦可见观研天下4,157亿（口径差异）'],
        ['2023', '4,926', '艾媒咨询', '同比增长约12%'],
        ['2024', '5,425', '艾媒咨询', '同比增长10.13%'],
        ['2025E', '5,989', '艾媒咨询预测', '2021-2025 CAGR约11.62%'],
        ['2030E', '8,963', '艾媒咨询预测', '十年翻倍增长'],
    ]
    for r, row_data in enumerate(summary_data, 26):
        for c, val in enumerate(row_data, 1):
            cell = ws1.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # Set column widths
    ws1.column_dimensions['A'].width = 14
    ws1.column_dimensions['B'].width = 20
    ws1.column_dimensions['C'].width = 18
    ws1.column_dimensions['D'].width = 40

    # ======== Sheet 2: 安踏十年财务 ========
    ws2 = wb.create_sheet('安踏十年财务')
    ws2.merge_cells('A1:G1')
    ws2['A1'] = '安踏体育（02020.HK）十年核心财务数据（2015-2024）'
    set_cell_style(ws2['A1'], font_bold=True, font_size=14, alignment='left')

    headers2 = ['年份', '营收(亿元)', '同比增速', '净利润(亿元)', '同比增速', '毛利率', '经营溢利率']
    for i, h in enumerate(headers2, 1):
        cell = ws2.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    anta_data = [
        ['2015', '111.3', '+24.7%', '20.4', '+19.6%', '46.7%', '—'],
        ['2016', '133.5', '+19.9%', '23.9', '+17.0%', '48.4%', '—'],
        ['2017', '166.9', '+25.0%', '30.9', '+29.3%', '49.4%', '—'],
        ['2018', '241.0', '+44.4%', '41.0', '+32.9%', '52.6%', '—'],
        ['2019', '339.3', '+40.8%', '53.4', '+30.2%', '55.3%', '—'],
        ['2020', '355.1', '+4.7%', '51.6', '-3.4%', '54.2%', '25.8%'],
        ['2021', '493.3', '+38.9%', '77.2', '+49.6%', '61.6%', '22.3%'],
        ['2022', '536.5', '+8.8%', '75.9', '-1.7%', '60.2%', '20.9%'],
        ['2023', '623.6', '+16.2%', '102.4', '+34.9%', '62.6%', '24.6%'],
        ['2024', '708.3', '+13.6%', '156.0', '+52.4%', '62.2%', '23.4%'],
    ]
    for r, row_data in enumerate(anta_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 品牌拆分
    ws2.merge_cells('A16:E16')
    ws2['A16'] = '安踏品牌拆分（2020-2024）'
    set_cell_style(ws2['A16'], font_bold=True, fill_color='E2EFDA', font_size=11, alignment='left')

    brand_headers = ['年份', '安踏品牌(亿元)', 'FILA品牌(亿元)', '其他品牌(亿元)', '合计(亿元)']
    for i, h in enumerate(brand_headers, 1):
        cell = ws2.cell(row=17, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    brand_data = [
        ['2020', '157.5', '174.5', '23.1', '355.1'],
        ['2021', '240.1', '218.2', '34.9', '493.3'],
        ['2022', '277.2', '215.2', '44.1', '536.5'],
        ['2023', '303.1', '251.0', '69.5', '623.6'],
        ['2024', '335.2', '266.3', '106.8', '708.3'],
    ]
    for r, row_data in enumerate(brand_data, 18):
        for c, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 产品类别拆分
    ws2.merge_cells('A25:E25')
    ws2['A25'] = '安踏产品类别拆分（2015 vs 2024）'
    set_cell_style(ws2['A25'], font_bold=True, fill_color='E2EFDA', font_size=11, alignment='left')

    prod_headers = ['年份', '鞋类(亿元)', '占比', '服装(亿元)', '配饰(亿元)']
    for i, h in enumerate(prod_headers, 1):
        cell = ws2.cell(row=26, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    prod_data = [
        ['2015', '51', '~46%', '56', '—'],
        ['2024', '292', '41.2%', '393.85', '22.39'],
    ]
    for r, row_data in enumerate(prod_data, 27):
        for c, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 其他关键指标
    ws2.merge_cells('A30:D30')
    ws2['A30'] = '安踏其他关键财务指标（2024年）'
    set_cell_style(ws2['A30'], font_bold=True, fill_color='E2EFDA', font_size=11, alignment='left')

    fin_headers = ['指标', '2024年', '2023年', '变化']
    for i, h in enumerate(fin_headers, 1):
        cell = ws2.cell(row=31, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    fin_data = [
        ['经营现金流(亿元)', '167.4', '196.3', '-14.7%'],
        ['自由现金流(亿元)', '132.5', '—', '—'],
        ['每股基本盈利(元)', '5.55', '3.69', '+50.4%'],
        ['每股股息(港仙)', '236', '197', '+19.8%'],
        ['门店总数', '12,396家', '12,154家', '+242家'],
        ['库存周转天数', '123日', '—', '—'],
        ['负债比率', '18.5%', '—', '—'],
        ['平均ROE', '27.6%', '—', '—'],
        ['电商收入占比', '35.1%', '32.8%', '+2.3pp'],
    ]
    for r, row_data in enumerate(fin_data, 32):
        for c, val in enumerate(row_data, 1):
            cell = ws2.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws2.column_dimensions['A'].width = 18
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 15
    ws2.column_dimensions['D'].width = 15
    ws2.column_dimensions['E'].width = 15
    ws2.column_dimensions['F'].width = 12
    ws2.column_dimensions['G'].width = 14

    # ======== Sheet 3: 李宁十年财务 ========
    ws3 = wb.create_sheet('李宁十年财务')
    ws3.merge_cells('A1:G1')
    ws3['A1'] = '李宁（02331.HK）十年核心财务数据（2015-2024）'
    set_cell_style(ws3['A1'], font_bold=True, font_size=14, alignment='left')

    for i, h in enumerate(headers2, 1):
        cell = ws3.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    lining_data = [
        ['2015', '70.89', '+17.2%', '0.14', '扭亏为盈', '45.03%', '0.86%'],
        ['2016', '80.15', '+13.1%', '6.43', '+4,493%', '46.22%', '8.74%'],
        ['2017', '88.74', '+10.7%', '5.15', '-19.9%', '47.06%', '5.80%'],
        ['2018', '105.11', '+18.5%', '7.15', '+38.8%', '48.07%', '6.80%'],
        ['2019', '138.70', '+32.0%', '14.99', '+109.7%', '49.06%', '10.80%'],
        ['2020', '144.57', '+4.2%', '16.98', '+13.3%', '49.07%', '11.74%'],
        ['2021', '225.72', '+56.1%', '40.11', '+136.2%', '53.02%', '17.76%'],
        ['2022', '258.03', '+14.3%', '40.64', '+1.3%', '48.38%', '15.74%'],
        ['2023', '275.98', '+7.0%', '31.87', '-21.6%', '48.37%', '11.54%'],
        ['2024', '286.76', '+3.9%', '30.13', '-5.5%', '49.40%', '10.50%'],
    ]
    for r, row_data in enumerate(lining_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws3.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 李宁渠道拆分
    ws3.merge_cells('A16:D16')
    ws3['A16'] = '李宁2024年渠道拆分'
    set_cell_style(ws3['A16'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    ch_headers = ['渠道', '占比', '说明']
    for i, h in enumerate(ch_headers, 1):
        cell = ws3.cell(row=17, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    ch_data = [
        ['批发（经销商）', '46.6%', '4,821家分销商'],
        ['电商', '29.5%', '天猫/京东/抖音等'],
        ['直营门店', '22.5%', '含旗舰店/中国李宁店'],
        ['国际市场', '1.4%', '东南亚/欧美试点'],
    ]
    for r, row_data in enumerate(ch_data, 18):
        for c, val in enumerate(row_data, 1):
            cell = ws3.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 李宁财务指标
    ws3.merge_cells('A24:D24')
    ws3['A24'] = '李宁其他关键财务指标'
    set_cell_style(ws3['A24'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    fin_h = ['指标', '2024年', '2023年', '变化']
    for i, h in enumerate(fin_h, 1):
        cell = ws3.cell(row=25, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    lining_fin = [
        ['经营现金流(亿元)', '52.68', '46.88', '+12.4%'],
        ['现金余额(亿元)', '181.41', '179.75', '+0.9%'],
        ['每股基本收益(分)', '116.98', '123.21', '-5.1%'],
        ['全年派息比率', '50%', '45%', '+5pp'],
        ['ROE', '11.9%', '13.1%', '-1.2pp'],
        ['现金循环周期', '35天', '—', '—'],
    ]
    for r, row_data in enumerate(lining_fin, 26):
        for c, val in enumerate(row_data, 1):
            cell = ws3.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws3.column_dimensions['A'].width = 18
    ws3.column_dimensions['B'].width = 18
    ws3.column_dimensions['C'].width = 16
    ws3.column_dimensions['D'].width = 15
    ws3.column_dimensions['E'].width = 15
    ws3.column_dimensions['F'].width = 12
    ws3.column_dimensions['G'].width = 14

    # ======== Sheet 4: 特步十年财务 ========
    ws4 = wb.create_sheet('特步十年财务')
    ws4.merge_cells('A1:D1')
    ws4['A1'] = '特步国际（01368.HK）十年营收数据（2015-2024）'
    set_cell_style(ws4['A1'], font_bold=True, font_size=14, alignment='left')

    headers4 = ['年份', '营收(亿元)', '同比增速', '备注']
    for i, h in enumerate(headers4, 1):
        cell = ws4.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    xtep_data = [
        ['2015', '53.0', '+10.8%', '年报数据'],
        ['2016', '55.0', '+3.8%', '年报数据'],
        ['2017', '53.4', '-2.9%', '年报数据'],
        ['2018', '63.8', '+19.6%', '年报数据'],
        ['2019', '81.8', '+28.2%', '年报数据'],
        ['2020', '81.7', '-0.1%', '疫情影响'],
        ['2021', '100.1', '+22.5%', '首破百亿'],
        ['2022', '129.3', '+29.2%', '年报数据'],
        ['2023', '143.5', '+11.0%', '年报数据'],
        ['2024', '135.77', '+6.5%', '分拆KP Global后口径调整'],
    ]
    for r, row_data in enumerate(xtep_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws4.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws4.column_dimensions['A'].width = 12
    ws4.column_dimensions['B'].width = 16
    ws4.column_dimensions['C'].width = 16
    ws4.column_dimensions['D'].width = 35

    # ======== Sheet 5: 361°十年财务 ========
    ws5 = wb.create_sheet('361度十年财务')
    ws5.merge_cells('A1:D1')
    ws5['A1'] = "361°（01361.HK）十年营收数据（2015-2024）"
    set_cell_style(ws5['A1'], font_bold=True, font_size=14, alignment='left')

    for i, h in enumerate(headers4, 1):
        cell = ws5.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    degree_data = [
        ['2015', '44.6', '+14.1%', '年报数据'],
        ['2016', '50.2', '+12.6%', '年报数据'],
        ['2017', '51.6', '+2.8%', '年报数据'],
        ['2018', '51.9', '+0.6%', '年报数据'],
        ['2019', '56.3', '+8.5%', '年报数据'],
        ['2020', '51.7', '-8.2%', '疫情影响'],
        ['2021', '59.5', '+15.1%', '年报数据'],
        ['2022', '69.6', '+17.0%', '年报数据'],
        ['2023', '84.2', '+21.0%', '年报数据'],
        ['2024', '100.7', '+19.6%', '首破百亿，连续4年双位数增长'],
    ]
    for r, row_data in enumerate(degree_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws5.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws5.column_dimensions['A'].width = 12
    ws5.column_dimensions['B'].width = 16
    ws5.column_dimensions['C'].width = 16
    ws5.column_dimensions['D'].width = 40

    # ======== Sheet 6: 四大品牌横向对比 ========
    ws6 = wb.create_sheet('四大品牌横向对比')
    ws6.merge_cells('A1:F1')
    ws6['A1'] = '四大国产品牌十年营收横向对比（2015-2024）'
    set_cell_style(ws6['A1'], font_bold=True, font_size=14, alignment='left')

    headers6 = ['年份', '安踏(亿元)', '李宁(亿元)', '特步(亿元)', "361°(亿元)", '四大品牌合计(亿元)']
    for i, h in enumerate(headers6, 1):
        cell = ws6.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    compare_data = [
        ['2015', '111.3', '70.9', '53.0', '44.6', '279.8'],
        ['2016', '133.5', '80.2', '55.0', '50.2', '318.9'],
        ['2017', '166.9', '88.7', '53.4', '51.6', '360.6'],
        ['2018', '241.0', '105.1', '63.8', '51.9', '461.8'],
        ['2019', '339.3', '138.7', '81.8', '56.3', '616.1'],
        ['2020', '355.1', '144.6', '81.7', '51.7', '633.1'],
        ['2021', '493.3', '225.7', '100.1', '59.5', '878.6'],
        ['2022', '536.5', '258.0', '129.3', '69.6', '993.4'],
        ['2023', '623.6', '275.9', '143.5', '84.2', '1,127.2'],
        ['2024', '708.3', '286.8', '135.8', '100.7', '1,231.6'],
    ]
    for r, row_data in enumerate(compare_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws6.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 十年增长总结
    ws6.merge_cells('A16:F16')
    ws6['A16'] = '十年增长总结（2015→2024）'
    set_cell_style(ws6['A16'], font_bold=True, fill_color='E2EFDA', font_size=11, alignment='left')

    summary_headers6 = ['品牌', '2015营收(亿)', '2024营收(亿)', '十年累计增长', '十年CAGR']
    for i, h in enumerate(summary_headers6, 1):
        cell = ws6.cell(row=17, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    summary_data6 = [
        ['安踏', '111.3', '708.3', '+536%', '~20.3%'],
        ['李宁', '70.9', '286.8', '+304%', '~15.0%'],
        ['特步', '53.0', '135.8', '+156%', '~11.5%'],
        ["361°", '44.6', '100.7', '+126%', '~7.9%'],
        ['四大品牌合计', '279.8', '1,231.6', '+340%', '—'],
    ]
    for r, row_data in enumerate(summary_data6, 18):
        for c, val in enumerate(row_data, 1):
            cell = ws6.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 2024年国产vs国际对比
    ws6.merge_cells('A25:D25')
    ws6['A25'] = '2024年国产品牌 vs 国际品牌中国区对比'
    set_cell_style(ws6['A25'], font_bold=True, fill_color='FFF2CC', font_size=11, alignment='left')

    vs_headers = ['品牌', '2024年中国区营收(亿元)', '增速']
    for i, h in enumerate(vs_headers, 1):
        cell = ws6.cell(row=26, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    vs_data = [
        ['安踏集团', '708.3', '+13.6%'],
        ['李宁', '286.8', '+3.9%'],
        ['特步', '135.8', '+6.5%'],
        ["361°", '100.7', '+19.6%'],
        ['国产品牌合计', '~1,231.6', '—'],
        ['耐克中国(估算)', '~450-500', '低个位数增长'],
        ['阿迪达斯中国', '~270', '+7%连续七季正增长'],
        ['国际品牌合计(估算)', '~750', '—'],
    ]
    for r, row_data in enumerate(vs_data, 27):
        for c, val in enumerate(row_data, 1):
            cell = ws6.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws6.column_dimensions['A'].width = 22
    ws6.column_dimensions['B'].width = 20
    ws6.column_dimensions['C'].width = 18
    ws6.column_dimensions['D'].width = 18
    ws6.column_dimensions['E'].width = 18
    ws6.column_dimensions['F'].width = 22

    # ======== Sheet 7: 竞争格局数据 ========
    ws7 = wb.create_sheet('竞争格局数据')
    ws7.merge_cells('A1:D1')
    ws7['A1'] = '运动鞋服行业竞争格局数据'
    set_cell_style(ws7['A1'], font_bold=True, font_size=14, alignment='left')

    # 全球品牌梯队
    ws7.merge_cells('A3:D3')
    ws7['A3'] = '全球运动品牌梯队（2024年）'
    set_cell_style(ws7['A3'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    tier_h = ['梯队', '品牌', '2024年全球营收', '核心市场']
    for i, h in enumerate(tier_h, 1):
        cell = ws7.cell(row=4, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    tier_data = [
        ['第一梯队(千亿+)', '耐克(Nike)', '~3,500亿元(约480亿美元)', '全球'],
        ['第一梯队(千亿+)', '阿迪达斯(Adidas)', '~1,600亿元(约220亿欧元)', '全球'],
        ['第一梯队(千亿+)', '安踏系(含亚玛芬)', '1,080.86亿元', '中国为主，全球布局'],
        ['第二梯队', '李宁', '286.8亿元', '中国为主'],
        ['第二梯队', 'lululemon', '~760亿元(106亿美元)', '北美为主，全球扩张'],
        ['第三梯队', '特步', '135.8亿元', '中国'],
        ['第三梯队', "361°", '100.7亿元', '中国'],
    ]
    for r, row_data in enumerate(tier_data, 5):
        for c, val in enumerate(row_data, 1):
            cell = ws7.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 中国市场份额
    ws7.merge_cells('A14:D14')
    ws7['A14'] = '中国运动鞋服市场份额分布（2024年估算）'
    set_cell_style(ws7['A14'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    share_h = ['排名', '品牌', '市场份额（估算）', '核心优势']
    for i, h in enumerate(share_h, 1):
        cell = ws7.cell(row=15, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    share_data = [
        ['1', '耐克中国', '~18-20%', '品牌力、产品创新、全球资源'],
        ['2', '安踏（主品牌+FILA等）', '~16-18%', '多品牌矩阵、渠道深耕'],
        ['3', '阿迪达斯中国', '~10-12%', '国际品牌认知度、复苏中'],
        ['4', '李宁', '~9-11%', '国潮IP、专业运动形象'],
        ['5', '特步', '~4-5%', '跑步垂直领域、专业马拉松'],
        ['6', "361°", '~3-4%', '性价比、下沉市场'],
        ['—', '其他（斯凯奇/New Balance等）', '~30-35%', '细分赛道'],
    ]
    for r, row_data in enumerate(share_data, 16):
        for c, val in enumerate(row_data, 1):
            cell = ws7.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 国产崛起关键节点
    ws7.merge_cells('A25:D25')
    ws7['A25'] = '国产品牌崛起关键节点'
    set_cell_style(ws7['A25'], font_bold=True, fill_color='FFF2CC', font_size=11, alignment='left')

    rise_h = ['阶段', '时间', '标志性事件', '国产品牌市占率变化']
    for i, h in enumerate(rise_h, 1):
        cell = ws7.cell(row=26, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    rise_data = [
        ['阵痛调整', '2015-2017', '安踏率先完成零售转型；李宁扭亏为盈', '~30%→~32%'],
        ['多品牌扩张', '2018-2020', '安踏收购亚玛芬(2019)；李宁国潮爆发(2018)', '~32%→~38%'],
        ['国潮爆发', '2021-2023', '新疆棉事件(2021)；安踏营收首超阿迪中国', '~38%→~45%'],
        ['全面超越', '2024-2025', '四大国产品牌营收超耐克+阿迪中国总和', '~45%→~50%+'],
    ]
    for r, row_data in enumerate(rise_data, 27):
        for c, val in enumerate(row_data, 1):
            cell = ws7.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws7.column_dimensions['A'].width = 24
    ws7.column_dimensions['B'].width = 28
    ws7.column_dimensions['C'].width = 40
    ws7.column_dimensions['D'].width = 30

    # ======== Sheet 8: 消费者洞察数据 ========
    ws8 = wb.create_sheet('消费者洞察数据')
    ws8.merge_cells('A1:D1')
    ws8['A1'] = '运动鞋服消费者洞察与市场调研数据'
    set_cell_style(ws8['A1'], font_bold=True, font_size=14, alignment='left')

    # 消费频率
    ws8.merge_cells('A3:C3')
    ws8['A3'] = '运动鞋服消费频率调研（艾媒咨询2022年）'
    set_cell_style(ws8['A3'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    freq_h = ['消费频率', '消费者占比', '数据来源']
    for i, h in enumerate(freq_h, 1):
        cell = ws8.cell(row=4, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    freq_data = [
        ['3-6个月购买一次', '超40%', '艾媒咨询2022年调研'],
        ['日常场景青睐穿着运动鞋服', '超50%', '艾媒咨询2022年调研'],
    ]
    for r, row_data in enumerate(freq_data, 5):
        for c, val in enumerate(row_data, 1):
            cell = ws8.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 消费者画像
    ws8.merge_cells('A9:C9')
    ws8['A9'] = '消费者画像数据（艾媒咨询调研）'
    set_cell_style(ws8['A9'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    img_h = ['维度', '数据', '趋势']
    for i, h in enumerate(img_h, 1):
        cell = ws8.cell(row=10, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    img_data = [
        ['消费人群性别', '女性占比持续提升', '女性运动消费增速>男性'],
        ['线上渗透率', '持续提高', '电商渠道重要性日益提升'],
        ['价格带分布', '中高端增长更快', '消费升级趋势明显'],
        ['购买运动鞋主要因素', '功能性和舒适度', '—'],
        ['购买运动服主要因素', '舒适度', '—'],
        ['购买诉求', '日常穿着（非专业运动场景）', '—'],
        ['城市层级', '一二线城市消费者购买更频繁', '中高收入群体比例较高'],
    ]
    for r, row_data in enumerate(img_data, 11):
        for c, val in enumerate(row_data, 1):
            cell = ws8.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 国潮数据
    ws8.merge_cells('A20:C20')
    ws8['A20'] = '国潮消费趋势数据（艾媒咨询）'
    set_cell_style(ws8['A20'], font_bold=True, fill_color='FFF2CC', font_size=11, alignment='left')

    trend_h = ['指标', '数据']
    for i, h in enumerate(trend_h, 1):
        cell = ws8.cell(row=21, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    trend_data = [
        ['2018年中国元素关键词累计搜索量', '126亿次（阿里巴巴平台）'],
        ['2019年"国潮"关键词搜索量同比增长', '392.66%'],
        ['2023无锡马拉松"破三"选手李宁穿着率', '42.0%（雄踞榜首）'],
        ['2023无锡马拉松国产跑鞋前十占比', '7个为国产品牌'],
        ['国产品牌在前20大品牌市场份额', '约60%（懒熊体育2024）'],
    ]
    for r, row_data in enumerate(trend_data, 22):
        for c, val in enumerate(row_data, 1):
            cell = ws8.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws8.column_dimensions['A'].width = 35
    ws8.column_dimensions['B'].width = 45
    ws8.column_dimensions['C'].width = 35

    # ======== Sheet 9: 品牌重大里程碑 ========
    ws9 = wb.create_sheet('品牌重大里程碑')
    ws9.merge_cells('A1:D1')
    ws9['A1'] = '四大国产品牌重大里程碑事件'
    set_cell_style(ws9['A1'], font_bold=True, font_size=14, alignment='left')

    mile_h = ['品牌', '年份', '事件', '类型']
    for i, h in enumerate(mile_h, 1):
        cell = ws9.cell(row=3, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    mile_data = [
        ['安踏', '2007', '香港联交所主板上市（2020.HK）', '上市'],
        ['安踏', '2009', '以3.32亿元收购FILA中国商标使用权和经营权', '收购'],
        ['安踏', '2019', '以46.6亿欧元要约收购亚玛芬体育(Amer Sports)', '收购'],
        ['安踏', '2024', '亚玛芬体育在纽交所上市(NYSE:AS)', '上市'],
        ['安踏', '2024', '安踏系总营收(含亚玛芬)突破千亿', '里程碑'],
        ['李宁', '1990', '李宁公司创立，首个中国国家级体育用品品牌', '创立'],
        ['李宁', '2004', '香港联交所主板上市（2331.HK）', '上市'],
        ['李宁', '2012-2014', '库存危机，2012年亏损19.79亿元', '危机'],
        ['李宁', '2015', '李宁回归，扭亏为盈，重启"一切皆有可能"', '转折'],
        ['李宁', '2018', '营收突破百亿，"中国李宁"系列引爆国潮', '里程碑'],
        ['李宁', '2021', '新疆棉事件后业绩爆发，净利润40.11亿元', '爆发'],
        ['李宁', '2025', '再度成为2025-2028年中国奥委会官方合作伙伴', '合作'],
        ['特步', '2021', '营收首破百亿', '里程碑'],
        ['特步', '2024', '净利润12.38亿元创历史新高', '里程碑'],
        ['361°', '2024', '营收首破百亿，第四个百亿国产运动品牌', '里程碑'],
        ['361°', '2021-2024', '连续4年营收双位数增长', '增长'],
    ]
    for r, row_data in enumerate(mile_data, 4):
        for c, val in enumerate(row_data, 1):
            cell = ws9.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws9.column_dimensions['A'].width = 12
    ws9.column_dimensions['B'].width = 16
    ws9.column_dimensions['C'].width = 55
    ws9.column_dimensions['D'].width = 14

    # ======== Sheet 10: 数据来源清单 ========
    ws10 = wb.create_sheet('数据来源清单')
    ws10.merge_cells('A1:D1')
    ws10['A1'] = '数据来源清单（所有数据均可追溯）'
    set_cell_style(ws10['A1'], font_bold=True, font_size=14, alignment='left')

    # 上市公司年报
    ws10.merge_cells('A3:D3')
    ws10['A3'] = '上市公司年报（港交所披露，经审计）'
    set_cell_style(ws10['A3'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    ref_h = ['公司', '股份代号', '数据年份', '获取方式']
    for i, h in enumerate(ref_h, 1):
        cell = ws10.cell(row=4, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    ref_data = [
        ['安踏体育', '02020.HK', '2015-2024', '港交所披露易(hkexnews.hk)'],
        ['李宁', '02331.HK', '2015-2024', '港交所披露易(hkexnews.hk)'],
        ['特步国际', '01368.HK', '2015-2024', '港交所披露易(hkexnews.hk)'],
        ["361°", '01361.HK', '2015-2024', '港交所披露易(hkexnews.hk)'],
    ]
    for r, row_data in enumerate(ref_data, 5):
        for c, val in enumerate(row_data, 1):
            cell = ws10.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    # 研究机构报告
    ws10.merge_cells('A11:D11')
    ws10['A11'] = '研究机构报告'
    set_cell_style(ws10['A11'], font_bold=True, fill_color='D9E2F3', font_size=11, alignment='left')

    report_h = ['机构', '报告/数据集名称', '发布时间', '引用章节']
    for i, h in enumerate(report_h, 1):
        cell = ws10.cell(row=12, column=i, value=h)
        set_cell_style(cell, font_bold=True, fill_color=sub_header_fill, font_size=10)

    report_data = [
        ['艾媒咨询', '中国体育产业发展状况与马拉松赛事相关监测数据', '2026年4月', '第一章市场规模'],
        ['艾媒咨询', '2024-2025年中国运动鞋服市场运行状况及消费需求数据监测报告', '2024年10月', '第一章/第七章/第八章'],
        ['艾媒咨询', '2022-2023年中国运动鞋服行业发展现状与市场调研分析报告', '2023年3月', '第八章消费者洞察'],
        ['前瞻产业研究院', '运动鞋服行业研究报告', '2020-2025', '第一章市场规模'],
        ['观研天下', '中国运动鞋服行业发展深度分析与投资前景预测', '2023年', '第一章市场规模'],
        ['数字100', '2026年户外运动鞋服消费趋势报告', '2026年', '消费者洞察'],
        ['懒熊体育', '2024全球体育用品行业报告：行动起来', '2024年', '第七章竞争格局'],
        ['中国经营报', '国产运动品牌"百亿俱乐部"专题', '2025年', '第六章对比分析'],
        ['证券时报', '锚定7万亿目标 体育产业构建消费增长新动能', '2025年11月', '第一章背景数据'],
        ['零售商业评论', '超5000亿运动鞋服赛道，本土品牌要"扛大旗"', '2025年5月', '第六章/第七章'],
    ]
    for r, row_data in enumerate(report_data, 13):
        for c, val in enumerate(row_data, 1):
            cell = ws10.cell(row=r, column=c, value=val)
            set_cell_style(cell, font_size=10)

    ws10.column_dimensions['A'].width = 20
    ws10.column_dimensions['B'].width = 60
    ws10.column_dimensions['C'].width = 18
    ws10.column_dimensions['D'].width = 25

    # ========== 保存 ==========
    output_dir = r'D:\panze（用户分身）\user\全国赛'
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    output_path = os.path.join(output_dir, '运动鞋服行业数据表_2026-05-07.xlsx')
    wb.save(output_path)
    print(f'数据表已保存至: {output_path}')
    return output_path

if __name__ == '__main__':
    create_data_tables()
