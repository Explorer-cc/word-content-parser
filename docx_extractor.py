"""
DOCX内容提取核心模块
提供从Word文档中提取各种内容的功能
"""
import os
from docx import Document
from lxml import etree


def clean_text(text):
    """
    清理文本噪音，基于有意义字符占比判断

    Args:
        text: 待清理的文本

    Returns:
        清理后的文本，如果是噪音则返回空字符串
    """
    text = text.strip()
    if not text:
        return ""

    # 计算有意义字符（中文字符、英文字母、数字）
    meaningful_count = 0
    for c in text:
        if c.isalnum():  # 字母或数字
            meaningful_count += 1
        elif '\u4e00' <= c <= '\u9fff':  # 中文字符
            meaningful_count += 1

    # 判断是否为噪音
    if len(text) < 10:
        # 短文本：需要至少一半是有意义的
        if meaningful_count < len(text) * 0.5:
            return ""
    else:
        # 长文本：至少30%是有意义的
        if meaningful_count < len(text) * 0.3:
            return ""

    return text


def extract_equations_from_paragraph(paragraph):
    """
    从段落中提取数学公式

    Args:
        paragraph: python-docx段落对象

    Returns:
        公式列表
    """
    equations = []
    para_element = paragraph._element

    for elem in para_element.iter():
        tag_name = etree.QName(elem).localname if hasattr(etree.QName(elem), 'localname') else elem.tag.split('}')[-1]

        if tag_name in ['oMath', 'oMathPara', 'omath', 'omathPara']:
            try:
                math_text = etree.tostring(elem, encoding='unicode', method='text')
                if math_text.strip():
                    equations.append(f"[Equation: {math_text.strip()}]")
            except:
                equations.append("[Equation]")

    return equations


def extract_header(doc):
    """
    提取文档页眉

    Args:
        doc: python-docx文档对象

    Returns:
        页眉文本
    """
    headers_list = []
    for section in doc.sections:
        text = "\n".join([p.text.strip() for p in section.header.paragraphs if p.text.strip()])
        if text:
            headers_list.append(text)

    if headers_list:
        seen = set()
        unique = [x for x in headers_list if not (x in seen or seen.add(x))]
        return " | ".join(unique)
    return ""


def extract_footer(doc):
    """
    提取文档页脚

    Args:
        doc: python-docx文档对象

    Returns:
        页脚文本
    """
    footers_list = []
    for section in doc.sections:
        text = "\n".join([p.text.strip() for p in section.footer.paragraphs if p.text.strip()])
        if text:
            footers_list.append(text)

    if footers_list:
        seen = set()
        unique = [x for x in footers_list if not (x in seen or seen.add(x))]
        return " | ".join(unique)
    return ""


def extract_footnotes(doc):
    """
    提取文档脚注

    Args:
        doc: python-docx文档对象

    Returns:
        脚注文本
    """
    footnotes_list = []
    try:
        footnotes_part = doc.part.package.part_related_by_content_type('application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml')
        if footnotes_part:
            footnotes_xml = etree.fromstring(footnotes_part.blob)
            for footnote in footnotes_xml.findall(".//*[local-name()='footnote']"):
                texts = []
                for t in footnote.findall(".//*[local-name()='t']"):
                    if t.text:
                        texts.append(t.text)
                if texts:
                    footnotes_list.append("".join(texts).strip())
    except:
        try:
            for elem in doc._element.findall(".//*[local-name()='footnote']"):
                texts = []
                for t in elem.findall(".//*[local-name()='t']"):
                    if t.text:
                        texts.append(t.text)
                if texts:
                    footnotes_list.append("".join(texts).strip())
        except:
            pass

    return "\n\n".join(footnotes_list) if footnotes_list else ""


def extract_endnotes(doc):
    """
    提取文档尾注

    Args:
        doc: python-docx文档对象

    Returns:
        尾注文本
    """
    endnotes_list = []
    try:
        endnotes_part = doc.part.package.part_related_by_content_type('application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml')
        if endnotes_part:
            endnotes_xml = etree.fromstring(endnotes_part.blob)
            for endnote in endnotes_xml.findall(".//*[local-name()='endnote']"):
                texts = []
                for t in endnote.findall(".//*[local-name()='t']"):
                    if t.text:
                        texts.append(t.text)
                if texts:
                    endnotes_list.append("".join(texts).strip())
    except:
        try:
            for elem in doc._element.findall(".//*[local-name()='endnote']"):
                texts = []
                for t in elem.findall(".//*[local-name()='t']"):
                    if t.text:
                        texts.append(t.text)
                if texts:
                    endnotes_list.append("".join(texts).strip())
        except:
            pass

    return "\n\n".join(endnotes_list) if endnotes_list else ""


def extract_body_text(doc):
    """
    提取文档正文文本（包括表格）

    Args:
        doc: python-docx文档对象

    Returns:
        正文文本
    """
    text_parts = []

    for para in doc.paragraphs:
        cleaned = clean_text(para.text)
        if cleaned:
            text_parts.append(cleaned)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                cleaned = clean_text(cell.text)
                if cleaned:
                    text_parts.append(cleaned)

    return "\n".join(text_parts)


def extract_equations(doc):
    """
    提取文档中的所有公式（包括表格中的公式）

    Args:
        doc: python-docx文档对象

    Returns:
        公式文本
    """
    equation_parts = []

    for para in doc.paragraphs:
        equations = extract_equations_from_paragraph(para)
        if equations:
            equation_parts.extend(equations)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    equations = extract_equations_from_paragraph(para)
                    if equations:
                        equation_parts.extend(equations)

    return "\n".join(equation_parts) if equation_parts else ""


def process_file(file_path, extract_parts):
    """
    处理单个docx文件

    Args:
        file_path: 文件路径
        extract_parts: 要提取的部分列表，可选值: "header", "footer", "footnotes", "endnotes", "text", "equations"

    Returns:
        包含文件信息和提取内容的字典
    """
    file_info = {
        "filename": os.path.basename(file_path),
        "filepath": file_path,
        "status": "success"
    }

    try:
        doc = Document(file_path)

        # 提取各个部分
        if "header" in extract_parts:
            file_info["header"] = extract_header(doc)

        if "footer" in extract_parts:
            file_info["footer"] = extract_footer(doc)

        if "footnotes" in extract_parts:
            file_info["footnotes"] = extract_footnotes(doc)

        if "endnotes" in extract_parts:
            file_info["endnotes"] = extract_endnotes(doc)

        if "text" in extract_parts:
            file_info["text"] = extract_body_text(doc)

        if "equations" in extract_parts:
            file_info["equations"] = extract_equations(doc)

    except Exception as e:
        error_msg = f"Read error: {str(e)}"
        for part in extract_parts:
            file_info[part] = error_msg
        file_info["status"] = "error"

    return file_info


def extract_from_files(file_paths, extract_parts, output_file):
    """
    从多个文件中提取内容并保存到输出文件

    Args:
        file_paths: 文件路径列表
        extract_parts: 要提取的部分列表
        output_file: 输出文件路径

    Returns:
        提取结果字典
    """
    data = {
        "summary": {"total_files": len(file_paths)},
        "files": []
    }

    for file_path in file_paths:
        file_info = process_file(file_path, extract_parts)
        data["files"].append(file_info)

    # 写入输出文件
    try:
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write("=== Scan Results ===\n")
            f.write(f"Total Files: {data['summary']['total_files']}\n")
            f.write(f"\n=== Details ===\n\n")

            for file_info in data["files"]:
                f.write(f"File: {file_info['filepath']}\n")
                f.write(f"Status: {file_info['status']}\n")

                part_names = {
                    "header": "[Header]",
                    "footer": "[Footer]",
                    "footnotes": "[Footnotes]",
                    "endnotes": "[Endnotes]",
                    "text": "[Body]",
                    "equations": "[Equations]"
                }

                for part, display_name in part_names.items():
                    if part in extract_parts and part in file_info:
                        if file_info[part] or part in ["header", "footer", "text"]:
                            f.write(f"\n{display_name}\n{file_info[part]}\n")

                f.write(f"\n{'='*60}\n\n")

        return data
    except Exception as e:
        raise Exception(f"Failed to write output file: {e}")


def scan_directory(folder_path, recursive=False):
    """
    扫描目录获取所有docx文件

    Args:
        folder_path: 文件夹路径
        recursive: 是否递归扫描子目录

    Returns:
        docx文件路径列表
    """
    docx_files = []

    if not os.path.exists(folder_path):
        raise FileNotFoundError(f"Path not found: {folder_path}")

    if recursive:
        for root, dirs, files in os.walk(folder_path):
            for filename in files:
                if (filename.endswith(".docx")
                    and not filename.startswith("~$")
                    and not filename.startswith("._")):
                    docx_files.append(os.path.join(root, filename))
    else:
        for filename in os.listdir(folder_path):
            file_path = os.path.join(folder_path, filename)
            if (os.path.isfile(file_path)
                and filename.endswith(".docx")
                and not filename.startswith("~$")
                and not filename.startswith("._")):
                docx_files.append(file_path)

    return docx_files
