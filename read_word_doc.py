import docx

# 读取文档内容
def read_word_document(file_path):
    try:
        doc = docx.Document(file_path)
        full_text = []
        for para in doc.paragraphs:
            full_text.append(para.text)
        return '\n'.join(full_text)
    except Exception as e:
        return f"Error reading document: {str(e)}"

# 读取两个文档
report_path = r"D:\panze（用户分身）\user\信宜市县域金融供给与产业需求适配性研究报告.docx"
detail_path = r"D:\panze（用户分身）\user\信宜市县域金融供给与产业需求适配性研究 - 详细计算过程.docx"

print("=== 研究报告内容 ===")
print(read_word_document(report_path))
print("\n=== 详细计算过程内容 ===")
print(read_word_document(detail_path))
