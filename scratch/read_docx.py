import os
import re
import zipfile

def read_docx(file_path):
    try:
        import docx
        doc = docx.Document(file_path)
        fullText = []
        for para in doc.paragraphs:
            fullText.append(para.text)
        for table in doc.tables:
            for row in table.rows:
                row_text = [cell.text.strip() for cell in row.cells]
                fullText.append(" | ".join(row_text))
        return '\n'.join(fullText)
    except ImportError:
        # Fallback to direct xml parsing
        try:
            with zipfile.ZipFile(file_path) as z:
                xml_content = z.read('word/document.xml').decode('utf-8')
                # Find all text elements
                # XML elements like <w:t>text</w:t>
                texts = re.findall(r'<w:t.*?>(.*?)</w:t>', xml_content)
                return '\n'.join(texts)
        except Exception as e:
            return f"Error reading zip: {e}"

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/考勤记录生成目标.docx"
    content = read_docx(file_path)
    output_path = "/Users/gaga/.gemini/antigravity/brain/baeae1ce-c9ce-4d7f-aa78-7f4bd44b175d/docx_requirements.md"
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)
    print("Done")
