import docx

def extract_text_from_docx(docx_path):
    doc = docx.Document(docx_path)
    full_text = []
    for para in doc.paragraphs:
        full_text.append(para.text)
    return '\n'.join(full_text)

if __name__ == "__main__":
    docx_path = r"D:\panze（用户分身）\user\比赛模板.docx"
    try:
        text = extract_text_from_docx(docx_path)
        print(text)
        # Save to a text file for easier reading
        with open(r"D:\panze（用户分身）\user\trae\比赛模板内容.txt", "w", encoding="utf-8") as f:
            f.write(text)
        print("\nContent saved to 比赛模板内容.txt")
    except Exception as e:
        print(f"Error reading file: {str(e)}")
        import traceback
        traceback.print_exc()