# -*- coding: utf-8 -*-
"""keyboardMath2ommL.py - 键盘输入的简单数学表达式转 OMML（Word 原生公式）

处理键盘可直接输入的简单数学表达式，如 a+b、sin(x)+x，
从文本中提取这类表达式并转为符合 Word 原生规范的 OMML，
可直接插入 Word 2007+ / WPS 文档，支持原生公式编辑器编辑。

在 VSTO 插件中，C# 获取用户用鼠标选取的一段文本，调用本模块转为 OMML
后插入 Word 并渲染。（只需要 LaTeX 文本时使用 keyboardMathtoLatext.py）

转换链路:
  纯文本表达式 → sympy 解析 → Presentation MathML
  → 清洗（实体解码/不可见乘号处理）→ mathml2omml → OMML 片段
  → 函数名重建为 m:func → 补 m:oMath 根节点

公开接口:
  expr_to_omml(expr_str)            单个表达式 → OMML XML 字符串
  extract_char_number_2omml(text)   文本中批量提取表达式 → OMML XML 列表
  extract_math_expressions(text)    仅提取纯文本数学表达式列表
"""

import html
import re
from lxml import etree
from sympy import Eq
from sympy.parsing.sympy_parser import (
    parse_expr, standard_transformations, implicit_multiplication_application)
from sympy.printing.mathml import mathml
import mathml2omml

# OMML 命名空间
_OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _m(tag: str) -> str:
    return f"{{{_OMML_NS}}}{tag}"


# 标准数学函数名（sympy 生成的 MathML 中为多字符 <mi>，mathml2omml 会转为
# 普通正体文本 run；这里把「函数名 run + 括号参数」重建为 Word 原生 m:func 结构）
_FUNCTION_NAMES = frozenset({
    "sin", "cos", "tan", "cot", "sec", "csc",
    "asin", "acos", "atan", "acot", "asec", "acsc",
    "sinh", "cosh", "tanh", "coth", "sech", "csch",
    "asinh", "acosh", "atanh", "acoth", "asech", "acsch",
    "exp", "ln", "lg", "log",
    "arg", "det", "gcd", "dim", "ker", "deg",
    "lim", "liminf", "limsup", "max", "min", "inf", "sup", "Pr",
})


# ===================== 内部工具：预处理移除LaTeX/OMML块 =====================
def _remove_math_markup(raw: str) -> str:
    """从源文本中整体移除所有LaTeX公式块和OMML XML块，避免干扰纯文本公式检测"""
    # 移除完整OMML公式根节点
    cleaned = re.sub(
        r'<m:oMath[\s\S]*?</m:oMath>',
        '',
        raw,
        flags=re.IGNORECASE
    )
    # 兜底移除零散的m:命名空间标签碎片
    cleaned = re.sub(
        r'<m:[^>]+>[\s\S]*?</m:[^>]+>',
        '',
        cleaned,
        flags=re.IGNORECASE
    )
    # 移除LaTeX行间公式 $$...$$
    cleaned = re.sub(r'\$\$[\s\S]*?\$\$', '', cleaned)
    # 移除LaTeX行内公式 $...$
    cleaned = re.sub(r'\$.*?\$', '', cleaned)
    # 移除LaTeX标准行内公式 \(...\)
    cleaned = re.sub(r'\\\(.*?\\\)', '', cleaned, flags=re.DOTALL)
    # 移除LaTeX标准行间公式 \[...\]
    cleaned = re.sub(r'\\\[.*?\\\]', '', cleaned, flags=re.DOTALL)
    return cleaned


# ===================== 基础功能：提取纯文本数学表达式 =====================
def extract_math_expressions(text: str) -> list[str]:
    """
    从文本中提取普通键盘输入的纯文本数学表达式
    ✅ 支持：整数/小数、变量名、+-*/%= 运算符、最多两层括号、运算符前后任意空格
    ❌ 忽略：单独数字、普通英文单词、幂运算（^）、所有LaTeX代码、所有OMML代码
    """
    processed_text = _remove_math_markup(text)

    pattern = r'''
    (?<![\w.])          # 左边界：避免截断普通单词
    [+-]?               # 表达式开头可选正负号
    (?:                 # 操作数的4种合法形式
        \d+\.?\d*       # 整数或小数（如 123、3.14）
        | \.\d+         # 点开头的小数（如 .5）
        | [a-zA-Z_][a-zA-Z0-9_]*  # 变量名（字母/下划线开头）
        | \( (?: [^()] | \( [^()]* \) )* \)  # 最多1层嵌套的圆括号
    )
    (?:                 # 至少1组「运算符 + 操作数」，确保表达式包含运算
        \s*
        [+\-*/%=]       # 支持的运算符集合（不含^）
        \s*
        [+-]?
        (?:
            \d+\.?\d*
            | \.\d+
            | [a-zA-Z_][a-zA-Z0-9_]*
            | \( (?: [^()] | \( [^()]* \) )* \)
        )
    )+
    (?![\w.])           # 右边界：避免截断普通单词
    '''

    matches = re.findall(pattern, processed_text, flags=re.VERBOSE)

    # 兜底过滤：排除含反斜杠的残留LaTeX片段
    result = []
    for expr in matches:
        expr = expr.strip()
        if expr and '\\' not in expr:
            result.append(expr)
    return result


# ===================== 内部工具：解析表达式为 sympy 对象 =====================
def _parse_sympy_expr(expr_str: str):
    """把纯文本表达式解析为 sympy 对象（等式返回 Eq）。

    - 启用隐式乘法：2x → 2*x、x(y+z) → x*(y+z)
    - evaluate=False：保留原式结构，防止 Eq(11, 11) 求值成 True/False
    """
    processed = expr_str.replace('^', '**').strip()
    transformations = standard_transformations + (implicit_multiplication_application,)
    if '=' in processed:
        left_str, right_str = processed.split('=', 1)
        left_expr = parse_expr(left_str.strip(), transformations=transformations, evaluate=False)
        right_expr = parse_expr(right_str.strip(), transformations=transformations, evaluate=False)
        return Eq(left_expr, right_expr, evaluate=False)
    return parse_expr(processed, transformations=transformations, evaluate=False)


# ===================== 内部工具：清洗sympy的MathML输出 =====================
# XML 结构性实体必须保留原样，否则会破坏文档结构
_XML_RESERVED_ENTITIES = {"lt", "gt", "amp", "quot", "apos"}


def _sanitize_sympy_mathml(mathml_str: str) -> str:
    """清洗 sympy 生成的 Presentation MathML，使 mathml2omml 能正常解析。

    1. 命名实体（如 &InvisibleTimes;、&ApplyFunction;）转为 Unicode 字符——
       mathml2omml 内部用 expat 解析，不认未声明的命名实体，会报 undefined entity
    2. 不可见乘号 <mo>⁢</mo>（U+2062）按上下文处理：
       - 两侧操作数都是数字（<mn>）时替换为可见乘号 ×，
         否则剥离后数字会直接粘连（4·2 → 42，语义错误）
       - 其余情况（数×变量 2x、变量×变量 bc、括号并列 (a)(b)）剥离，
         走数学惯例的隐式乘法，与 Word 原生 OMML 一致
    3. 不可见函数应用符 <mo>⁡</mo>（U+2061）直接剥离（sin x 不需要运算符节点）
    """
    def _decode(match):
        name = match.group(1).rstrip(";")
        if name in _XML_RESERVED_ENTITIES:
            return match.group(0)
        return html.unescape(match.group(0))

    cleaned = re.sub(r"&([A-Za-z][A-Za-z0-9]*;?)", _decode, mathml_str)

    # 不可见乘号：定位 <mo>⁢</mo>，向两侧跳过 mrow 包裹层取相邻叶子元素
    def _fix_invisible_times(match):
        left_leaf, left_wrap, right_wrap, right_leaf = match.groups()
        if left_leaf == "</mn>" and right_leaf.startswith("<mn"):
            times = "<mo>×</mo>"  # 数字×数字：必须可见，否则 4·2 粘连成 42
        else:
            times = ""            # 隐式乘法：2x / bc / (a)(b)
        return left_leaf + left_wrap + times + right_wrap + right_leaf

    cleaned = re.sub(
        r"(</m(?:n|i|o)>)((?:</mrow>)*)\s*<mo[^>]*>[\u2062]</mo>\s*"
        r"((?:<mrow>)*)(<m(?:n|i|o)\b[^>]*>)",
        _fix_invisible_times,
        cleaned,
    )
    # 不可见函数应用符直接剥离
    cleaned = re.sub(r"<mo[^>]*>[\u2061]</mo>", "", cleaned)
    return cleaned


def _rebuild_functions(omml_frag: str) -> str:
    """把 mathml2omml 输出中的「函数名文本 + 括号参数」重建为 Word 原生 m:func 结构。

    mathml2omml 把 MathML 的 <mi>sin</mi> 转成普通正体 run（单 run 内含完整
    函数名，并非拆成字母），但 Word 原生公式用 m:func/m:fName 表示函数对象——
    后者才能被 Word 公式编辑器识别为函数（自动间距、自动补全等），
    且反向转回 LaTeX 时能得到 \\sin 而非 \\mathrm{s}\\mathrm{i}\\mathrm{n}。

    识别模式（mathml2omml 的典型输出）:
      <m:r ...><m:t>sin</m:t></m:r>  <m:box><m:e><m:d>...(参数)...</m:d></m:e></m:box>
    重建为:
      <m:func><m:funcPr/><m:fName><m:r ...>sin</m:r></m:fName>
              <m:e><m:d>...(参数)...</m:d></m:e></m:func>
    """
    root = etree.fromstring(
        f'<root xmlns:m="{_OMML_NS}">{omml_frag}</root>'.encode("utf-8"))

    # 收集所有可能承载 run+box 对的容器（各层 m:e 及根节点），先快照再改写
    containers = list(root.iter(_m("e"))) + [root]
    for parent in containers:
        children = list(parent)
        i = 0
        while i < len(children) - 1:
            run, box = children[i], children[i + 1]
            t_el = run.find(_m("t")) if run.tag == _m("r") else None
            name = (t_el.text or "").strip() if t_el is not None else ""
            box_e = box.find(_m("e")) if box.tag == _m("box") else None
            d_el = box_e.find(_m("d")) if box_e is not None else None

            if name in _FUNCTION_NAMES and d_el is not None:
                func = etree.Element(_m("func"))
                etree.SubElement(func, _m("funcPr"))
                fname = etree.SubElement(func, _m("fName"))
                fname.append(run)          # lxml: append 已有父节点的元素会自动移动
                arg_e = etree.SubElement(func, _m("e"))
                for ch in list(box_e):
                    arg_e.append(ch)       # 移入参数（规范情况就是一个 m:d）
                parent.replace(box, func)  # box 被 func 替换；run 已随 fName 移走
                children = list(parent)
            i += 1

    return "".join(etree.tostring(ch, encoding="unicode") for ch in root)


# ===================== 公开接口：单个表达式转Word规范OMML =====================
def expr_to_omml(expr_str: str) -> str:
    """
    将单个纯文本数学表达式转为符合Word规范的OMML字符串
    :param expr_str: 单个纯文本数学表达式字符串
    :return: OMML XML字符串，转换失败返回错误信息
    """
    try:
        expr_obj = _parse_sympy_expr(expr_str)

        # 生成Presentation MathML（显示格式），并清洗命名实体/不可见运算符
        mathml_str = _sanitize_sympy_mathml(mathml(expr_obj, printer='presentation'))
        # 转换为OMML，并把函数名重建为 Word 原生 m:func 结构
        omml_str = _rebuild_functions(mathml2omml.convert(mathml_str))

        # 【Word强制规范】补充 m:oMath 根节点与标准命名空间，确保可直接插入Word文档
        # （mathml2omml 输出的是 <m:box> 等片段，不含根节点）
        if '<m:oMath' not in omml_str:
            omml_str = (
                '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
                + omml_str + '</m:oMath>'
            )
        return omml_str
    except Exception as e:
        return f"转换失败: {expr_str} | 原因: {str(e)}"


# ===================== 批量：提取并转为Word规范OMML格式 =====================
def extract_char_number_2omml(text: str) -> list[str]:
    """
    从文本中提取纯文本数学表达式，批量转换为符合Word原生规范的OMML格式
    生成的OMML可直接插入Word 2007+及WPS文档，支持原生公式编辑器编辑
    :param text: 输入的原始文本（可混合普通文本、LaTeX、OMML等内容）
    :return: 转换后的OMML XML字符串列表，转换失败的项保留错误信息
    """
    return [expr_to_omml(expr) for expr in extract_math_expressions(text)]


# ===================== 测试与演示 =====================
if __name__ == "__main__":
    sample_text = r"""
    这是一段混合内容的测试文本：

    【需要检测转换的纯文本公式】
    1. 基础运算：3 + 4 * 2 = 11，10 / 2.5 = 4.0
    2. 代数表达式：a + b * c = 10，-5.2 * x + 3 = 0
    3. 带括号：3.14 * (r*2)，(x + y) * (x - y) = x*2 - y*2
    （注：sin(x) 这类函数调用语法不参与批量提取，请用 expr_to_omml("sin(x)") 单条转换）

    【应当被完全忽略的内容】
    LaTeX行内公式：$x^2 + y^2 = r^2$
    LaTeX行间公式：
    $$
    \frac{a}{b} + \sqrt{c} = d
    $$
    OMML公式块：
    <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
      <m:r><m:t>x+y</m:t></m:r>
    </m:oMath>
    幂运算表达式：x^2、2^10 = 1024
    """

    print("=" * 60)
    print("【1. 提取到的纯文本数学表达式】")
    for idx, expr in enumerate(extract_math_expressions(sample_text), 1):
        print(f"{idx}. {expr}")

    print("\n" + "=" * 60)
    print("【2. 转换为Word规范OMML格式（节选前150字符）】")
    for idx, omml in enumerate(extract_char_number_2omml(sample_text), 1):
        preview = omml[:150] + "..." if len(omml) > 150 else omml
        print(f"{idx}. {preview}")
