from docx import Document
from docx.oxml.ns import qn

LATEX_ESCAPES = {
    "\\": r"\textbackslash{}",
    "&": r"\&",
    "%": r"\%",
    "$": r"\$",
    "#": r"\#",
    "_": r"\_",
    "{": r"\{",
    "}": r"\}",
    "^": r"\^{}",
    "~": r"\~{}",
}

def escape_latex(text: str) -> str:
    """转义普通文本中会影响 LaTeX 语法的字符。"""
    return "".join(LATEX_ESCAPES.get(char, char) for char in text)

def run_vertical_align(run) -> str:
    """
    返回 run 的垂直对齐类型：
    - normal
    - superscript
    - subscript
    """
    rpr = run._r.rPr
    if rpr is None:
        return "normal"

    vert_align = rpr.find(qn("w:vertAlign"))
    if vert_align is None:
        return "normal"

    value = vert_align.get(qn("w:val"))
    if value == "superscript":
        return "superscript"
    if value == "subscript":
        return "subscript"
    return "normal"

def paragraph_to_latex(paragraph) -> str:
    """
    将一个段落中的 Word 上标/下标格式转换为 LaTeX。

    例如：
      x + [2(上标)]  -> x^{2}
      H + [2(下标)] + O -> H_{2}O
      x + [n+1(上标)] -> x^{n+1}
    """
    result = []
    index = 0
    runs = paragraph.runs

    while index < len(runs):
        run = runs[index]
        kind = run_vertical_align(run)
        text = escape_latex(run.text)

        if kind == "normal":
            result.append(text)
            index += 1
            continue

        # 合并相邻且同类型的上标/下标 run
        parts = [text]
        next_index = index + 1

        while next_index < len(runs):
            next_run = runs[next_index]
            if run_vertical_align(next_run) != kind:
                break

            parts.append(escape_latex(next_run.text))
            next_index += 1

        marker = "^" if kind == "superscript" else "_"
        result.append(f"{marker}{{{''.join(parts)}}}")
        index = next_index

    return "".join(result)

def iter_paragraphs(document):
    """遍历正文和表格中的所有段落。"""
    yield from document.paragraphs

    for table in document.tables:
        yield from iter_table_paragraphs(table)

def iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            yield from cell.paragraphs
            for nested_table in cell.tables:
                yield from iter_table_paragraphs(nested_table)

def docx_to_latex(input_path: str, output_path: str):
    document = Document(input_path)

    latex_lines = []
    for paragraph in iter_paragraphs(document):
        latex = paragraph_to_latex(paragraph)
        if latex.strip():
            latex_lines.append(latex)

    with open(output_path, "w", encoding="utf-8") as file:
        file.write("\n\n".join(latex_lines))

if __name__ == "__main__":
    docx_to_latex("test.docx", "test_output.tex")