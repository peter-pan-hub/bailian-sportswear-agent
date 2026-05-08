from docx import Document

doc = Document('d:\\panze（用户分身）\\user\\trae\\_model_copy.docx')
print('段落数:', len(doc.paragraphs))
print('=== 全部段落内容 ===')
for i, p in enumerate(doc.paragraphs):
    text = p.text.strip()
    if text:
        print(f'[{i:3d}] {text}')

print(f'\n=== 表格数: {len(doc.tables)} ===')
for ti, table in enumerate(doc.tables):
    print(f'\n--- 表格 {ti+1} ({len(table.rows)}行 x {len(table.columns)}列) ---')
    for ri, row in enumerate(table.rows):
        cells = [cell.text.strip() for cell in row.cells]
        print(f'  行{ri}: {cells}')
