from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import os

# 创建Word文档
doc = Document()

# 设置默认字体
style = doc.styles['Normal']
style.font.name = '微软雅黑'
style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
style.font.size = Pt(12)

# 添加标题
title = doc.add_heading('复赛文档图片信息提取报告', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# 添加概述
doc.add_heading('一、文档概述', level=1)
doc.add_paragraph('本文档从"复赛.docx"文件中提取了所有图片信息，并进行了详细分析。该文档共包含11张图片，所有图片均为PNG格式，具有透明背景（RGBA模式）。')

# 添加图片统计
doc.add_heading('二、图片统计信息', level=1)

# 创建统计表格
table = doc.add_table(rows=12, cols=5)
table.style = 'Table Grid'

# 表头
header_cells = table.rows[0].cells
header_cells[0].text = '图片编号'
header_cells[1].text = '尺寸（像素）'
header_cells[2].text = '文件大小（KB）'
header_cells[3].text = '亮度水平'
header_cells[4].text = '类型判断'

# 图片数据
images_data = [
    ('图片1', '1836 x 944', '1300.2', '中等亮度', '横向宽幅图片'),
    ('图片2', '1820 x 1010', '1697.8', '较暗', '横向宽幅图片'),
    ('图片3', '1745 x 968', '945.8', '中等亮度', '横向宽幅图片'),
    ('图片4', '1847 x 985', '1354.9', '较暗', '横向宽幅图片'),
    ('图片5', '1791 x 1014', '1328.8', '较暗', '横向宽幅图片'),
    ('图片6', '1811 x 1011', '1191.7', '中等亮度', '横向宽幅图片'),
    ('图片7', '1828 x 999', '1079.1', '中等亮度', '横向宽幅图片'),
    ('图片8', '1740 x 997', '1184.6', '中等亮度', '横向宽幅图片'),
    ('图片9', '1778 x 977', '864.1', '中等亮度', '横向宽幅图片'),
    ('图片10', '1832 x 985', '1638.2', '较暗', '横向宽幅图片'),
    ('图片11', '1911 x 983', '1779.1', '较暗', '横向宽幅图片'),
]

for i, data in enumerate(images_data):
    row_cells = table.rows[i+1].cells
    for j, value in enumerate(data):
        row_cells[j].text = value

# 添加特征分析
doc.add_heading('三、图片特征分析', level=1)

doc.add_heading('3.1 尺寸特征', level=2)
doc.add_paragraph('所有图片均为横向宽幅格式，宽高比约为1.8:1至1.9:1。这种比例通常用于展示流程图、架构图、数据图表或系统界面截图。')

doc.add_heading('3.2 亮度分布', level=2)
doc.add_paragraph('明亮图片（白底图表）：图片1、3、6、7、8、9')
doc.add_paragraph('较暗图片（深色背景）：图片2、4、5、10、11')

doc.add_heading('3.3 内容推测', level=2)
doc.add_paragraph('基于图片的尺寸、亮度和颜色分布，推测这些图片可能包含以下内容：')
doc.add_paragraph('流程图或工作流程图')
doc.add_paragraph('系统架构图')
doc.add_paragraph('数据统计图表')
doc.add_paragraph('界面截图或演示文稿')

# 添加图片存储位置
doc.add_heading('四、图片存储位置', level=1)
doc.add_paragraph('所有图片已提取并保存到以下目录：')
doc.add_paragraph(r'D:\panze（用户分身）\user\trae\file\复赛图片提取\word\media')

# 添加总结
doc.add_heading('五、总结', level=1)
doc.add_paragraph('本次从"复赛.docx"文档中成功提取了11张PNG格式图片。所有图片均为横向宽幅格式，尺寸在1700x970至1910x990像素之间，文件大小在864KB至1780KB之间。图片内容推测为流程图、架构图或数据图表等专业技术文档图片。')

# 添加备注
doc.add_heading('六、备注', level=1)
doc.add_paragraph('由于OCR工具不可用，未能提取图片中的文字内容。如需获取图片中的具体文字信息，建议使用专业OCR软件进行识别，或手动查看图片内容。')

# 保存文档
output_path = r'D:\panze（用户分身）\user\trae\file\复赛图片信息提取报告.docx'
doc.save(output_path)
print(f'报告已保存到: {output_path}')
