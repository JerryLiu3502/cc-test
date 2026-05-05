#!/usr/bin/env python3
import base64
import html
import mimetypes
import re
import shutil
import sys
import tempfile
from pathlib import Path

try:
    import fitz
except Exception as exc:
    raise SystemExit(f"缺少依赖：PyMuPDF（导入名 fitz）。错误：{exc}")

try:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except Exception as exc:
    raise SystemExit(f"缺少依赖：python-docx。错误：{exc}")


中文数字 = {
    "零": 0,
    "一": 1,
    "二": 2,
    "两": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
    "十一": 11,
    "十二": 12,
    "十三": 13,
    "十四": 14,
    "十五": 15,
    "十六": 16,
    "十七": 17,
    "十八": 18,
    "十九": 19,
    "二十": 20,
}


def 中文序号转数字(text):
    if text in 中文数字:
        return 中文数字[text]
    if "十" in text:
        left, _, right = text.partition("十")
        tens = 中文数字.get(left, 1) if left else 1
        ones = 中文数字.get(right, 0) if right else 0
        return tens * 10 + ones
    return None


def 排序键(path):
    name = path.stem
    if "前言" in name:
        return (0, 0, name)

    m = re.search(r"(?:认知篇|基础|第|章节?|课时)\s*0*(\d+)", name)
    if m:
        return (1, int(m.group(1)), name)

    m = re.search(r"(?:基础|第|章节?|课时)(二十[一二三四五六七八九]?|十[一二三四五六七八九]?|[一二三四五六七八九])(?:篇|章|节|、|：|:)?", name)
    if m:
        value = 中文序号转数字(m.group(1))
        if value is not None:
            return (1, value, name)

    m = re.search(r"^(二十[一二三四五六七八九]?|十[一二三四五六七八九]?|[一二三四五六七八九]|\d+)(?:[、：:.\s_-])", name)
    if m:
        raw = m.group(1)
        return (1, int(raw) if raw.isdigit() else 中文序号转数字(raw), name)

    m = re.search(r"(\d+)", name)
    if m:
        return (1, int(m.group(1)), name)

    return (9, 0, name)


def 本地名(element):
    return element.tag.rsplit("}", 1)[-1]


def 遍历块(document):
    body = document.element.body
    for child in body.iterchildren():
        if 本地名(child) == "p":
            yield Paragraph(child, document)
        elif 本地名(child) == "tbl":
            yield Table(child, document)


def 读取文本和换行(run):
    parts = []
    for child in run._r:
        name = 本地名(child)
        if name == "t":
            parts.append(child.text or "")
        elif name == "tab":
            parts.append("    ")
        elif name in ("br", "cr"):
            parts.append("\n")
    return "".join(parts) if parts else (run.text or "")


def 图片标签(document, blip, drawing=None):
    rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
    if not rid or rid not in document.part.rels:
        return ""
    part = document.part.rels[rid].target_part
    ctype = getattr(part, "content_type", None) or mimetypes.guess_type(str(part.partname))[0] or "image/png"
    data = base64.b64encode(part.blob).decode("ascii")
    style = "max-width:100%; height:auto;"
    try:
        extents = drawing.xpath(".//wp:extent") if drawing is not None else []
        if extents:
            px = int(extents[0].get("cx")) / 9525
            if px > 0:
                style = f"width:{min(px, 680):.0f}px; max-width:100%; height:auto;"
    except Exception:
        pass
    return f'<div class="image-wrap"><img style="{style}" src="data:{ctype};base64,{data}" /></div>'


def 运行转标签(document, run):
    text = html.escape(读取文本和换行(run)).replace("\n", "<br>")
    if text:
        if run.bold:
            text = f"<strong>{text}</strong>"
        if run.italic:
            text = f"<em>{text}</em>"
        if run.underline:
            text = f"<u>{text}</u>"

    images = []
    for drawing in run._r.xpath(".//w:drawing"):
        for blip in drawing.xpath(".//a:blip"):
            images.append(图片标签(document, blip, drawing))
    return text + "".join(images)


def 链接转标签(document, hyperlink):
    rid = hyperlink.get(qn("r:id"))
    href = None
    if rid and rid in document.part.rels:
        href = document.part.rels[rid].target_ref

    labels = []
    for r in hyperlink:
        if 本地名(r) != "r":
            continue
        raw = []
        for child in r:
            name = 本地名(child)
            if name == "t":
                raw.append(child.text or "")
            elif name in ("br", "cr"):
                raw.append("\n")
            elif name == "tab":
                raw.append("    ")
        labels.append(html.escape("".join(raw)).replace("\n", "<br>"))

    label = "".join(labels)
    if href and label:
        return f'<a href="{html.escape(href, quote=True)}">{label}</a>'
    return label


def 段落转标签(document, paragraph, css_class):
    fragments = []
    for child in paragraph._p:
        name = 本地名(child)
        if name == "r":
            run = next((r for r in paragraph.runs if r._r is child), None)
            if run is not None:
                fragments.append(运行转标签(document, run))
        elif name == "hyperlink":
            fragments.append(链接转标签(document, child))

    content = "".join(fragments).strip()
    if not content:
        return ""
    return f'<p class="{css_class}">{content}</p>'


def 表格转标签(table):
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            content = "<br>".join(html.escape(p.text.strip()) for p in cell.paragraphs if p.text.strip())
            cells.append(f"<td>{content}</td>")
        rows.append("<tr>" + "".join(cells) + "</tr>")
    return '<table class="doc-table">' + "".join(rows) + "</table>"


def 文档转片段(path):
    document = Document(path)
    parts = [f'<section class="doc" data-source="{html.escape(path.name)}">']
    saw_title = False

    for block in 遍历块(document):
        if isinstance(block, Table):
            parts.append(表格转标签(block))
            continue

        plain = (block.text or "").strip()
        has_image = bool(block._p.xpath(".//a:blip"))
        css_class = "body"

        if plain and not saw_title:
            css_class = "doc-title"
            saw_title = True
        elif (
            plain
            and len(plain) <= 32
            and not plain.endswith(("。", "！", "？", ".", "!", "?", "）", ")"))
            and not re.fullmatch(r"\d+\.?", plain)
        ):
            css_class = "subhead"

        rendered = 段落转标签(document, block, css_class)
        if rendered:
            parts.append(rendered)
        elif has_image:
            for blip in block._p.xpath(".//a:blip"):
                parts.append(图片标签(document, blip))

    parts.append("</section>")
    return "\n".join(x for x in parts if x)


def 构建网页(files, title):
    css = """
@page { size: A4; margin: 22mm 20mm 24mm 20mm; }
body {
  color: #202124;
  font-family: "Arial Unicode MS", "PingFang SC", "Hiragino Sans GB", "Noto Sans CJK SC", sans-serif;
  font-size: 14px;
  line-height: 1.78;
}
.doc { break-before: page; page-break-before: always; }
.doc:first-of-type { break-before: auto; page-break-before: auto; }
p { margin: 0 0 11px 0; orphans: 2; widows: 2; }
.doc-title {
  font-size: 25px;
  line-height: 1.35;
  font-weight: 700;
  color: #111827;
  margin: 0 0 18px 0;
}
.subhead {
  font-size: 17px;
  line-height: 1.5;
  font-weight: 700;
  color: #111827;
  margin-top: 16px;
  margin-bottom: 8px;
}
a { color: #0b57d0; text-decoration: none; }
.image-wrap { margin: 14px 0 18px 0; break-inside: avoid; page-break-inside: avoid; text-align: center; }
.image-wrap img { border: 1px solid #e5e7eb; }
.doc-table { border-collapse: collapse; width: 100%; margin: 12px 0 16px 0; }
.doc-table td { border: 1px solid #d1d5db; padding: 6px 8px; vertical-align: top; }
strong { font-weight: 700; }
"""
    sections = [文档转片段(path) for path in files]
    return (
        '<!doctype html><html><head><meta charset="utf-8">'
        f"<title>{html.escape(title)}</title></head><body>\n"
        + "\n".join(sections)
        + "\n</body></html>"
    ), css


def 选择输出路径(folder, output):
    if output:
        return Path(output).expanduser()
    return folder / f"{folder.name}合集.pdf"


def 保存到可写位置(tmp_pdf, preferred):
    try:
        preferred.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(tmp_pdf, preferred)
        return preferred, None
    except Exception as exc:
        fallback = Path.cwd() / preferred.name
        shutil.copy2(tmp_pdf, fallback)
        return fallback, exc


def 生成(folder, output=None):
    folder = Path(folder).expanduser()
    if not folder.exists() or not folder.is_dir():
        raise SystemExit(f"目标不是文件夹：{folder}")

    files = sorted(folder.glob("*.docx"), key=排序键)
    files = [p for p in files if not p.name.startswith("~$")]
    if not files:
        raise SystemExit(f"没有找到 .docx 文件：{folder}")

    preferred = 选择输出路径(folder, output)
    work = Path(tempfile.mkdtemp(prefix="合并文档_pdf_"))
    html_path = work / "合并预览.html"
    tmp_pdf = work / preferred.name

    html_doc, css = 构建网页(files, preferred.stem)
    html_path.write_text(html_doc, encoding="utf-8")

    story = fitz.Story(html=html_doc, user_css=css, em=14)
    page = fitz.Rect(0, 0, 595, 842)
    content = fitz.Rect(56, 62, 539, 774)

    def rectfn(_rect_num, _filled):
        return page, content, fitz.Matrix(1, 1)

    doc = story.write_with_links(rectfn)
    doc.save(tmp_pdf, garbage=4, deflate=True)
    doc.close()

    final, copy_error = 保存到可写位置(tmp_pdf, preferred)

    check = fitz.open(final)
    page_count = check.page_count
    image_count = sum(len(page.get_images(full=True)) for page in check)
    sample = "".join(check[i].get_text() for i in range(min(2, page_count)))[:180].replace("\n", " ")
    check.close()

    print(f"源文件夹：{folder}")
    print(f"文档数量：{len(files)}")
    print("合并顺序：")
    for index, path in enumerate(files, 1):
        print(f"  {index:02d}. {path.name}")
    if copy_error:
        print(f"提示：首选输出位置不可写，已改存到当前工作目录。原因：{type(copy_error).__name__}: {copy_error}")
    print(f"输出文件：{final}")
    print(f"页数：{page_count}")
    print(f"图片数：{image_count}")
    print(f"文本抽样：{sample}")
    return final


def main():
    if "-h" in sys.argv or "--help" in sys.argv:
        print(
            "用法：merge_docx_folder_to_pdf.py 文件夹路径 [--output 输出文件]\n\n"
            "说明：把文件夹中的多个 Word 文档合并成一个 PDF。\n\n"
            "参数：\n"
            "  文件夹路径        包含 .docx 文件的文件夹路径\n\n"
            "选项：\n"
            "  --output 路径     指定输出 PDF 路径；不指定时默认输出到源文件夹\n"
            "  -h, --help        显示帮助"
        )
        return

    args = sys.argv[1:]
    output = None
    folder = None
    index = 0
    while index < len(args):
        item = args[index]
        if item == "--output":
            if index + 1 >= len(args):
                raise SystemExit("参数错误：--output 后面需要填写输出文件路径。")
            output = args[index + 1]
            index += 2
            continue
        if item.startswith("-"):
            raise SystemExit(f"参数错误：不支持的选项：{item}")
        if folder is not None:
            raise SystemExit(f"参数错误：只能指定一个文件夹路径，多余参数：{item}")
        folder = item
        index += 1

    if folder is None:
        raise SystemExit("参数错误：请提供包含 .docx 文件的文件夹路径。可使用 --help 查看帮助。")

    生成(folder, output)


if __name__ == "__main__":
    main()
