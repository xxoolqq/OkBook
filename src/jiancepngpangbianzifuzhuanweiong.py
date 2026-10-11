from docx import Document
from lxml import etree
import re
import os
import matplotlib.pyplot as plt

# ===================== 配置 =====================
# 允许的数学表达式字符（数字、字母、常用数学符号）
RE_ALLOWED_MATH = re.compile(r"[0-9a-zA-Z()+\-*/=_.^]")
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "o": "urn:schemas-microsoft-com:office:office"
}
OUTPUT_DIR = "./formula_images"  # 图片输出文件夹
os.makedirs(OUTPUT_DIR, exist_ok=True)


# ===================== 表达式转PNG =====================
def preprocess_math_expr(expr: str) -> str:
    func_map = {
        r"\bsin\b": r"\\sin", r"\bcos\b": r"\\cos", r"\btan\b": r"\\tan",
        r"\blog\b": r"\\log", r"\bln\b": r"\\ln", r"\bsqrt\b": r"\\sqrt", r"\bpi\b": r"\\pi"
    }
    for pattern, repl in func_map.items():
        expr = re.sub(pattern, repl, expr)
    return expr

def math_to_png(expr: str, output_file: str, fontsize=24, dpi=300, transparent=True):
    if not expr.strip():
        return
    clean_expr = preprocess_math_expr(expr)
    latex_formula = f"${clean_expr}$"
    fig = plt.figure(figsize=(0.01, 0.01))
    fig.text(0, 0, latex_formula, fontsize=fontsize)
    bbox = fig.get_tightbbox(fig.canvas.get_renderer())
    fig.savefig(output_file, dpi=dpi, bbox_inches=bbox, transparent=transparent, pad_inches=0.05)
    plt.close(fig)


# ===================== Word 检测逻辑 =====================
def collect_math_until_stop(text: str, reverse: bool = False) -> str:
    chars = reversed(text) if reverse else text
    buf = []
    for c in chars:
        if RE_ALLOWED_MATH.match(c):
            buf.append(c)
        else:
            break
    return "".join(reversed(buf)) if reverse else "".join(buf)


def scan_side_text(lxml_p, target_node):
    all_runs = lxml_p.xpath(".//w:r", namespaces=NS)
    target_idx = None
    for idx, r in enumerate(all_runs):
        if target_node in r.iterdescendants():
            target_idx = idx
            break
    if target_idx is None:
        return {"left": "", "right": ""}

    # 向左扫描
    left_buf = []
    for i in range(target_idx - 1, -1, -1):
        run = all_runs[i]
        t_el = run.find("./w:t", namespaces=NS)
        if t_el is None:
            continue
        part = collect_math_until_stop(t_el.text or "", reverse=True)
        if part:
            left_buf.insert(0, part)
        else:
            break

    # 向右扫描
    right_buf = []
    for i in range(target_idx + 1, len(all_runs)):
        run = all_runs[i]
        t_el = run.find("./w:t", namespaces=NS)
        if t_el is None:
            continue
        part = collect_math_until_stop(t_el.text or "", reverse=False)
        if part:
            right_buf.append(part)
        else:
            break

    return {"left": "".join(left_buf), "right": "".join(right_buf)}


def process_docx_and_export_images(docx_path: str):
    doc = Document(docx_path)
    img_index = 1  # 图片序号

    for para_idx, para in enumerate(doc.paragraphs):
        ct_p = para._element
        lxml_p = etree.fromstring(ct_p.xml.encode("utf-8"))

        # 同时检测行内图片和 MathType 公式
        targets = [
            ("inline_image", lxml_p.xpath(".//wp:inline", namespaces=NS)),
            ("mathtype_ole", lxml_p.xpath(".//o:OLEObject", namespaces=NS))
        ]

        for obj_type, nodes in targets:
            for node in nodes:
                side = scan_side_text(lxml_p, node)
                left_text, right_text = side["left"], side["right"]

                # 左侧表达式转PNG
                if left_text:
                    left_path = os.path.join(OUTPUT_DIR, f"{img_index}_left.png")
                    math_to_png(left_text, left_path)
                    print(f"生成左侧图片: {left_path}  内容: {left_text}")

                # 右侧表达式转PNG
                if right_text:
                    right_path = os.path.join(OUTPUT_DIR, f"{img_index}_right.png")
                    math_to_png(right_text, right_path)
                    print(f"生成右侧图片: {right_path}  内容: {right_text}")

                img_index += 1


if __name__ == "__main__":
    process_docx_and_export_images("test.docx")
    print(f"\n所有图片已导出到 {OUTPUT_DIR} 文件夹")
