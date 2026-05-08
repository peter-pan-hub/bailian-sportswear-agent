import docx
import os
import sys

def read_word_document(file_path):
    try:
        doc = docx.Document(file_path)
        print(f"成功读取Word文档: {file_path}")
        print(f"文档段落数: {len(doc.paragraphs)}")
        print(f"文档表格数: {len(doc.tables)}")
        
        print("\n=== 文档前50个段落内容 ===")
        for i, para in enumerate(doc.paragraphs[:50]):
            if para.text.strip():
                print(f"段落{i+1}: {para.text[:200]}...")
        
        print("\n=== 所有表格内容 ===")
        for table_idx, table in enumerate(doc.tables):
            print(f"\n表格 {table_idx+1} (行数: {len(table.rows)}, 列数: {len(table.columns)})")
            for row_idx, row in enumerate(table.rows):
                row_data = [cell.text.strip() for cell in row.cells]
                print(f"  行{row_idx+1}: {row_data}")
        
        return doc
    except Exception as e:
        print(f"读取Word文档时出错: {e}")
        return None

if __name__ == "__main__":
    file_path = r"D:\panze（用户分身）\user\模型论文.docx"
    if not os.path.exists(file_path):
        print(f"文件不存在: {file_path}")
        sys.exit(1)
    
    doc = read_word_document(file_path)
    if doc:
        print("\n=== 搜索关键词'供给'、'需求'、'F'、'D'、'适配度'等 ===")
        keywords = ['供给', '需求', 'F', 'D', '适配度', '金融供给', '产业需求', 'A_t', 'F_t', 'D_t', '2016', '2017', '2018', '2019', '2020', '2021', '2022', '2023', '2024', '2025']
        
        found_data = []
        for i, para in enumerate(doc.paragraphs):
            text = para.text
            for keyword in keywords:
                if keyword in text:
                    found_data.append((i+1, text[:500]))
                    break
        
        print(f"\n找到{len(found_data)}个相关段落:")
        for idx, (para_num, text) in enumerate(found_data[:20]):
            print(f"{idx+1}. 段落{para_num}: {text}")
        
        print("\n=== 检查表格中是否有数值数据 ===")
        for table_idx, table in enumerate(doc.tables):
            has_numbers = False
            for row in table.rows:
                for cell in row.cells:
                    cell_text = cell.text.strip()
                    if any(char.isdigit() for char in cell_text):
                        has_numbers = True
                        break
                if has_numbers:
                    break
            
            if has_numbers:
                print(f"表格{table_idx+1}包含数值数据:")
                for row_idx, row in enumerate(table.rows[:10]):
                    row_data = [cell.text.strip() for cell in row.cells]
                    print(f"  行{row_idx+1}: {row_data}")
                if len(table.rows) > 10:
                    print(f"  ... 还有{len(table.rows)-10}行")
                print()