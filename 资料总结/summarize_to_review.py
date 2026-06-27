# -*- coding: utf-8 -*-
"""
通用 PDF 复习资料生成器
功能：读取任意 TXT 文本，调用 Agnes AI 总结成结构化背诵资料（Word）

用法:
  python summarize_to_review.py <输入txt路径> [输出docx路径] [API密钥] [模型名]

示例:
  python summarize_to_review.py chapter_9.txt
  python summarize_to_review.py chapter_9.txt 复习资料.docx sk-xxxxx agnes-2.0-flash

环境变量（推荐）:
  $env:AGNES_API_KEY = "sk-xxxxx"
  $env:AGNES_BASE_URL = "https://apihub.agnes-ai.com/v1"  (可选，默认值即为此)
  $env:AGNES_MODEL = "agnes-2.0-flash"  (可选，默认值即为此)
"""
import sys
import io
# 修复 Windows 控制台 emoji 输出问题
if sys.platform == "win32":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
import os
import datetime
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    import openai
except ImportError:
    print("❌ 缺少 openai 库，请先安装: pip install openai (用于兼容 Agnes API)")
    sys.exit(1)


def read_txt_file(txt_path):
    """读取 TXT 文件内容"""
    if not os.path.exists(txt_path):
        print(f"❌ 找不到文件: {txt_path}")
        return None
    with open(txt_path, "r", encoding="utf-8") as f:
        return f.read()


def split_text_into_chunks(text, max_chars=10000):
    """将长文本按页数切分成多个 chunk，避免超过 API 上下文限制"""
    pages = text.split("\n--- 第")
    chunks = []
    current_chunk = ""
    for page in pages:
        if len(current_chunk) + len(page) > max_chars and current_chunk:
            chunks.append(current_chunk)
            current_chunk = page
        else:
            current_chunk += "\n--- 第" + page if current_chunk else page
    if current_chunk:
        chunks.append(current_chunk)
    return chunks


def call_llm_for_summary(text, client, model_name):
    """调用 LLM 将文本总结为结构化复习资料"""
    prompt = f"""你是一个专业的学习资料整理助手。请仔细阅读以下教材/课件文本，将其整理成一份结构化的核心背诵清单。

文本内容：
{text[:15000]}

请按以下格式输出（使用严格的 JSON 格式，不要输出其他内容）：
{{
  "course_name": "课程名称（从文本中推断）",
  "sections": [
    {{
      "category": "名词解释",
      "items": [
        {{"term": "术语名称★★★", "definition": "定义内容"}}
      ]
    }},
    {{
      "category": "简答题",
      "items": [
        {{"question": "题目内容★★★", "answer": ["要点1", "要点2", "要点3"]}}
      ]
    }},
    {{
      "category": "论述题",
      "items": [
        {{"question": "题目内容★★★", "answer": ["段落1", "段落2", "段落3"]}}
      ]
    }},
    {{
      "category": "计算题",
      "items": [
        {{"formula": "公式名称★★★", "answer": ["要点1", "要点2"]}}
      ]
    }}
  ]
}}

要求：
1. 从文本中提取最重要的知识点，按名词解释、简答题、论述题、计算题分类
2. 每个知识点用 ★★★、★★、★ 标注重要程度
3. 名词解释要给出准确定义和关键特征
4. 简答题要列出清晰的要点（3-5个）
5. 论述题要有逻辑结构（定义→原理→意义→应用）
6. 计算题要给出公式、变量含义和应用步骤
7. 如果文本中没有某类题型，该类的 items 可以为空数组
8. 只输出 JSON，不要输出任何其他文字
"""
    try:
        response = client.chat.completions.create(
            model=model_name,
            messages=[
                {"role": "system", "content": "你是一个专业的学习资料整理助手，擅长将教材内容整理成结构化背诵清单。"},
                {"role": "user", "content": prompt}
            ],
            temperature=0.3,
            max_tokens=8000,
        )
        return response.choices[0].message.content
    except Exception as e:
        err_str = str(e)
        print(f"❌ LLM 调用失败: {e}")
        print(f"   错误类型: {type(e).__name__}")
        if "connection" in err_str.lower() or "connect" in err_str.lower() or "timed out" in err_str.lower():
            _key = os.environ.get("AGNES_API_KEY", "")
            _key_disp = "(未设置)" if not _key else _key[:10] + "..."
            _url = os.environ.get("AGNES_BASE_URL", "https://apihub.agnes-ai.com/v1")
            print(f"   提示: 连接错误，请检查:")
            print(f"      1. API 密钥: {_key_disp}")
            print(f"      2. Base URL: {_url}")
            print("      3. 请在终端设置: $env:AGNES_API_KEY=\x27sk-xxxxx\x27")
        return None


def parse_json_response(llm_output):
    """解析 LLM 返回的 JSON"""
    import json
    try:
        return json.loads(llm_output)
    except json.JSONDecodeError:
        pass

    try:
        import re
        match = re.search(r'\{[\s\S]*\}', llm_output)
        if match:
            return json.loads(match.group())
    except (json.JSONDecodeError, AttributeError):
        pass

    return {"raw": llm_output}


def create_word_doc(data, txt_path, output_path):
    """根据解析后的数据创建 Word 复习资料文档"""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    style = doc.styles["Normal"]
    font = style.font
    font.name = "微软雅黑"
    font.size = Pt(10.5)

    course_name = data.get("course_name", "复习资料")
    today = datetime.date.today().strftime("%Y年%m月%d日")
    source_file = os.path.basename(txt_path)

    title = doc.add_heading(course_name, level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        run.font.color.rgb = RGBColor(0, 51, 102)
        run.font.bold = True

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub_text = f"生成日期：{today}  |  来源：{source_file}"
    run = subtitle.add_run(sub_text)
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(128, 128, 128)

    doc.add_paragraph()

    # 目录
    doc.add_heading("目录", level=1)
    sections = data.get("sections", [])
    for idx, sec in enumerate(sections, 1):
        cat = sec.get("category", f"第{idx}部分")
        items = sec.get("items", [])
        if items:
            p = doc.add_paragraph(f"{idx}. {cat}（共 {len(items)} 条）")
            p.paragraph_format.space_after = Pt(4)
    doc.add_paragraph()

    # 正文内容
    for sec in sections:
        cat = sec.get("category", "其他")
        items = sec.get("items", [])
        if not items:
            continue

        style_map = {
            "名词解释": "term",
            "简答题": "question",
            "论述题": "question",
            "计算题": "formula",
        }
        style_name = style_map.get(cat, "")

        doc.add_heading(cat, level=1)

        if style_name == "term":
            for item in items:
                term = item.get("term", "")
                definition = item.get("definition", "")
                h = doc.add_heading(term, level=2)
                if definition:
                    doc.add_paragraph(definition)

        elif style_name == "question":
            for item in items:
                question = item.get("question", "")
                answer = item.get("answer", [])
                if question:
                    h = doc.add_heading(question, level=2)
                if answer:
                    for a in answer:
                        if a == "":
                            doc.add_paragraph("")
                        else:
                            doc.add_paragraph(a)

        elif style_name == "calc":
            for item in items:
                formula = item.get("formula", "")
                answer = item.get("answer", [])
                if formula:
                    doc.add_heading(formula, level=2)
                if answer:
                    for a in answer:
                        doc.add_paragraph(a)

        else:
            title_key = cat + "_name" if cat + "_name" in items[0] else list(items[0].keys())[0] if items else ""
            for item in items:
                item_title = item.get(title_key, str(item))
                item_content = item.get("answer", item.get("definition", ""))
                if isinstance(item_content, list):
                    doc.add_heading(str(item_title), level=2)
                    for c in item_content:
                        doc.add_paragraph(c)
                else:
                    doc.add_heading(str(item_title), level=2)
                    doc.add_paragraph(str(item_content))

    doc.add_heading("考试策略提示", level=1)
    tips = [
        "📌 名词解释：每个答案写2-3句话，给出定义+1个例子或1个关键特征。",
        "📌 简答题：每个答案写3-5个要点，用序号列出，每个要点1-2句话。",
        "📌 论述题：每个答案写3-4个大段，每段有小标题，逻辑清晰（定义→原理→意义→应用/案例）。",
        "📌 计算题：写出公式→代入数据→得出结果→简要说明含义。",
    ]
    for tip in tips:
        doc.add_paragraph(tip)

    footer = doc.add_paragraph()
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run("—— 祝考试顺利！——")
    run.font.size = Pt(14)
    run.font.color.rgb = RGBColor(0, 102, 153)
    run.font.bold = True

    doc.save(output_path)
    print(f"✅ Word 文档已生成: {output_path}")


def main():
    if len(sys.argv) < 2:
        print("=" * 60)
        print("  通用 PDF 复习资料生成器")
        print("=" * 60)
        print()
        print("使用步骤：")
        print("  第1步：提取PDF文本  python extract_pdf_to_txt.py <pdf文件>")
        print("  第2步：生成复习资料 python summarize_to_review.py <txt文件> [输出docx] [API密钥] [模型名]")
        print()
        print("示例：")
        print("  python summarize_to_review.py chapter_9.txt")
        print("  python summarize_to_review.py chapter_9.txt 复习资料.docx sk-xxxxx agnes-2.0-flash")
        print()
        print("环境变量设置 API 密钥（推荐）：")
        print("  设置: $env:AGNES_API_KEY='sk-xxxxx'")
        print("  查看: echo $env:AGNES_API_KEY")
        print("  设置 Base URL: $env:AGNES_BASE_URL='https://apihub.agnes-ai.com/v1'")
        sys.exit(1)

    txt_path = sys.argv[1]
    output_path = sys.argv[2] if len(sys.argv) > 2 else None
    api_key = sys.argv[3] if len(sys.argv) > 3 else None
    model_name = sys.argv[4] if len(sys.argv) > 4 else None

    if output_path is None:
        base = os.path.splitext(txt_path)[0]
        basename = os.path.basename(base)
        output_path = f"{base}_复习资料.docx"

    print(f"📖 正在读取文本文件: {txt_path}")
    text = read_txt_file(txt_path)
    if text is None:
        sys.exit(1)
    print(f"   共 {len(text)} 字符")

    if api_key is None:
        api_key = os.environ.get("AGNES_API_KEY", "")
    if not api_key:
        print("⚠️  未提供 Agnes API 密钥！")
        print("   请通过以下方式之一提供：")
        print("   1. 命令行参数: python summarize_to_review.py file.txt key agnes-2.0-flash")
        print("   2. 环境变量:    $env:AGNES_API_KEY='sk-xxxxx'")
        sys.exit(1)

    base_url = os.environ.get("AGNES_BASE_URL", "https://apihub.agnes-ai.com/v1")
    if model_name is None:
        model_name = os.environ.get("AGNES_MODEL", "agnes-2.0-flash")

    client = openai.OpenAI(
        api_key=api_key,
        base_url=base_url,
        timeout=120.0,       # 请求超时 30 秒
        max_retries=2,      # 自动重试 2 次
    )
    print(f"🔗 API 地址: {base_url}")
    print(f"🤖 使用模型: {model_name}")

    print("🔄 正在调用 AI 总结...（可能需要几分钟）")
    llm_output = call_llm_for_summary(text, client, model_name)
    if llm_output is None:
        sys.exit(1)

    print("📋 正在解析 AI 输出...")
    data = parse_json_response(llm_output)

    if "raw" in data:
        print("⚠️  JSON 解析不完全，将使用原始文本生成文档")

    print("📝 正在生成 Word 文档...")
    create_word_doc(data, txt_path, output_path)

    print()
    print("=" * 60)
    print("  ✅ 完成！复习资料已生成")
    print(f"  文件位置: {output_path}")
    print("=" * 60)


if __name__ == "__main__":
    main()
