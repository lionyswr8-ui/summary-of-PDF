# 通用 PDF 文本提取工具
# 用法: python extract_pdf_to_txt.py <pdf路径> [输出txt路径]
import sys
import os
from pypdf import PdfReader

def extract_pdf(pdf_path, txt_path=None):
    """从 PDF 文件提取文本并保存为 TXT"""
    if not os.path.exists(pdf_path):
        print(f"错误：找不到文件 {pdf_path}")
        return None

    if txt_path is None:
        base = os.path.splitext(pdf_path)[0]
        txt_path = base + ".txt"

    reader = PdfReader(pdf_path)
    full_text = ""
    for i, page in enumerate(reader.pages):
        text = page.extract_text()
        full_text += f"\n--- 第{i+1}页 ---\n{text}"

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(full_text)

    print(f"提取完成！共 {len(reader.pages)} 页，{len(full_text)} 字符")
    print(f"已保存至: {txt_path}")
    return txt_path

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python extract_pdf_to_txt.py <pdf文件路径> [输出txt路径]")
        print("示例: python extract_pdf_to_txt.py C:\\docs\\教材.pdf")
        print("示例: python extract_pdf_to_txt.py C:\\docs\\教材.pdf C:\\docs\\教材.txt")
        sys.exit(1)

    pdf_path = sys.argv[1]
    txt_path = sys.argv[2] if len(sys.argv) > 2 else None
    extract_pdf(pdf_path, txt_path)
