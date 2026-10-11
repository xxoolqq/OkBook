# -*- coding: utf-8 -*-
"""检测 docx 中的行内图片 / MathType 公式，并提取对象左右两侧紧邻的数字与英文字母。

提取规则（以对象为起点向两侧扫描）：
1. 先跳过紧邻对象的空白字符（空格/制表符等）；
2. 随后连续的数字或英文字母 [0-9A-Za-z] 被提取；
3. 一旦遇到汉字、标点符号、空格或其他任意非英文字母数字的字符，立即停止提取。

既可命令行使用，也可被其他模块调用 analyze_docx() 获取结构化结果。
"""
import argparse
import zipfile

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
O = "{urn:schemas-microsoft-com:office:office}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

# 行内对象元素：OLE对象(通常是MathType公式)、DrawingML图片、VML图片
OBJ_TAGS = {W + "object", W + "drawing", W + "pict"}
OBJ_MARK = "\x01"  # 对象在文本流中的占位符


def _is_ascii_alnum(ch: str) -> bool:
    return ("0" <= ch <= "9") or ("a" <= ch <= "z") or ("A" <= ch <= "Z")


def _flatten_paragraph(para_elem) -> tuple:
    """按文档顺序把段落展开为文本流。

    返回 (stream, objects)：
    - stream: 文本流，对象位置用 OBJ_MARK 占位，tab/br/cr 视为分隔符
    - objects: [{"pos": 占位符在 stream 中的下标, "elem": 对象元素}, ...]
    注意：不深入对象内部，避免提取到图片文本框中的文字。
    """
    parts = []
    objects = []
    length = 0

    def dfs(elem):
        nonlocal length
        for child in elem:
            tag = child.tag
            if tag == W + "t":
                text = child.text or ""
                parts.append(text)
                length += len(text)
            elif tag in (W + "tab", W + "br", W + "cr"):
                parts.append("\n")
                length += 1
            elif tag in OBJ_TAGS:
                objects.append({"pos": length, "elem": child})
                parts.append(OBJ_MARK)
                length += 1
            elif tag == MC + "AlternateContent":
                # 只遍历 Choice 分支，避免 Fallback 中的备用对象被二次统计
                choice = child.find(MC + "Choice")
                if choice is not None:
                    dfs(choice)
            else:
                dfs(child)

    dfs(para_elem)
    return "".join(parts), objects


def _extract_left(stream: str, pos: int) -> str:
    """从对象左侧 pos-1 处向左提取：先跳过空白，再收集连续的数字/英文字母。"""
    i = pos - 1
    while i >= 0 and stream[i].isspace():
        i -= 1
    chars = []
    while i >= 0 and _is_ascii_alnum(stream[i]):
        chars.append(stream[i])
        i -= 1
    return "".join(reversed(chars))


def _extract_right(stream: str, pos: int) -> str:
    """从对象右侧 pos+1 处向右提取：先跳过空白，再收集连续的数字/英文字母。"""
    i = pos + 1
    n = len(stream)
    while i < n and stream[i].isspace():
        i += 1
    chars = []
    while i < n and _is_ascii_alnum(stream[i]):
        chars.append(stream[i])
        i += 1
    return "".join(chars)


def _object_label(elem) -> str:
    """识别对象类型。"""
    if elem.tag == W + "object":
        ole = elem.find(".//" + O + "OLEObject")
        proid = ole.get("ProgID", "") if ole is not None else ""
        if "Equation" in proid or "MathType" in proid:
            return "MathType公式"
        return f"OLE对象({proid or '未知类型'})"
    if elem.tag == W + "drawing":
        return "行内图片"
    return "图片(VML)"


def _in_inline_object(elem) -> bool:
    """判断元素是否位于某个行内对象内部（如图片文本框中的段落），此类段落跳过。"""
    parent = elem.getparent()
    while parent is not None:
        if parent.tag in OBJ_TAGS:
            return True
        parent = parent.getparent()
    return False


def analyze_docx(docx_path: str) -> list:
    """分析 docx，返回检测结果列表。

    每项为 dict：type(对象类型)、left(左侧提取文本)、right(右侧提取文本)、
    para(所在段落文本预览，对象显示为 [对象])。
    """
    with zipfile.ZipFile(docx_path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))

    results = []
    for para in root.iter(W + "p"):
        if _in_inline_object(para):
            continue
        stream, objects = _flatten_paragraph(para)
        if not objects:
            continue
        para_preview = stream.replace(OBJ_MARK, "[对象]").replace("\n", " ").strip()
        for obj in objects:
            results.append({
                "type": _object_label(obj["elem"]),
                "left": _extract_left(stream, obj["pos"]),
                "right": _extract_right(stream, obj["pos"]),
                "para": para_preview,
            })
    return results


def main():
    parser = argparse.ArgumentParser(description="检测 docx 中行内图片/MathType公式两侧的数字与英文字母")
    parser.add_argument("docx_path", help="待分析的 .docx 文件路径")
    args = parser.parse_args()

    results = analyze_docx(args.docx_path)
    print(f"共检测到 {len(results)} 个行内对象：")
    for i, r in enumerate(results, 1):
        print(f"[{i}] {r['type']} | 左侧: {r['left'] or '无'} | "
              f"右侧: {r['right'] or '无'} | 段落: {r['para'][:40]}")


if __name__ == "__main__":
    main()
