# -*- coding: utf-8 -*-
"""keyboardMathtoLatext.py - 键盘输入的简单数学表达式转 LaTeX

处理键盘可直接输入的简单数学表达式，如 a+b、sin(x)+x，
从文本中提取这类表达式并转为 LaTeX。

在 VSTO 插件中，C# 获取用户用鼠标选取的一段文本，调用本模块转为 LaTeX。
（需要插入 Word 原生公式时使用 keyboardMath2ommL.py 转为 OMML）

公开接口:
  expr_to_latex(expr_str)            单个表达式 → LaTeX 原始代码（不带 $）
  extract_char_number_2latex(text)   文本中批量提取表达式 → LaTeX 行内公式（$...$）
  extract_math_expressions(text)     仅提取纯文本数学表达式列表
"""

import re
from sympy import Eq, latex
from sympy.parsing.sympy_parser import (
    parse_expr, standard_transformations, implicit_multiplication_application)


# ===================== 内部工具：函数名归一化 =====================
# 标准数学函数名（与 keyboardMath2ommL.py 保持一致）
_FUNCTION_NAMES = frozenset({
    "sin", "cos", "tan", "cot", "sec", "csc",
    "asin", "acos", "atan", "acot", "asec", "acsc",
    "sinh", "cosh", "tanh", "coth", "sech", "csch",
    "asinh", "acosh", "atanh", "acoth", "asech", "acsch",
    "exp", "ln", "lg", "log",
    "arg", "det", "gcd", "dim", "ker", "deg",
    "lim", "liminf", "limsup", "max", "min", "inf", "sup", "Pr",
})

# 函数名按长度降序排列，避免 sinh 被 sin 抢先匹配
_FUNC_ALT = "|".join(sorted(_FUNCTION_NAMES, key=len, reverse=True))
# 匹配「函数名 + 紧邻参数（无括号）」，如 sinx、cos2y、lnx；
# 函数名后紧跟 ( 时（sin(x)）不匹配；函数名前允许数字系数（2sinx），
# 但不允许字母/下划线，避免截断 basin 这类普通变量名
_FUNC_CALL_RE = re.compile(
    r"(?<![A-Za-z_])(" + _FUNC_ALT + r")\s*(?!\()"
    r"([A-Za-z0-9_][A-Za-z0-9_.]*)"
)


def _normalize_function_calls(expr_str: str) -> str:
    """把省略括号的函数调用归一化为显式括号形式。

    键盘输入常写 ``sinx``、``cos2y``、``lnx``，数学含义为
    ``sin(x)``、``cos(2y)``、``ln(x)``；sympy 的隐式乘法会把这类
    连写字母拆成单字母乘积（``sinx`` → ``s·i·n·x``），故解析前归一化。

    - 函数名后紧跟 ``(`` 时（如 ``sin(x)``）不处理
    - 函数名前允许数字系数（如 ``2sinx`` → ``2sin(x)``），但不允许
      字母/下划线（避免截断 ``basin`` 这类普通变量名）

    :param expr_str: 原始表达式
    :return: 归一化后的表达式
    """
    return _FUNC_CALL_RE.sub(r"\1(\2)", expr_str)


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
    - 函数名归一化：sinx → sin(x)，避免隐式乘法拆成 s*i*n*x
    - evaluate=False：保留原式结构，防止 Eq(11, 11) 求值成 True/False
    """
    processed = expr_str.replace('^', '**').strip()
    processed = _normalize_function_calls(processed)
    transformations = standard_transformations + (implicit_multiplication_application,)
    if '=' in processed:
        left_str, right_str = processed.split('=', 1)
        left_expr = parse_expr(left_str.strip(), transformations=transformations, evaluate=False)
        right_expr = parse_expr(right_str.strip(), transformations=transformations, evaluate=False)
        return Eq(left_expr, right_expr, evaluate=False)
    return parse_expr(processed, transformations=transformations, evaluate=False)


# ===================== 公开接口：单个表达式转LaTeX =====================
def expr_to_latex(expr_str: str) -> str:
    """
    将单个纯文本数学表达式转为LaTeX原始代码（不带 $...$ 包裹）
    :param expr_str: 单个纯文本数学表达式字符串
    :return: LaTeX代码字符串，转换失败返回错误信息
    """
    try:
        expr_obj = _parse_sympy_expr(expr_str)
        # 数字间乘号用\cdot，变量间自动省略乘号
        # 注意 mul_symbol 必须带前后空格，否则生成非法命令 \cdotc
        return latex(expr_obj, mul_symbol=' \\cdot ')
    except Exception as e:
        return f"转换失败: {expr_str} | 原因: {str(e)}"


# ===================== 批量：提取并转为LaTeX行内格式 =====================
def extract_char_number_2latex(text: str) -> list[str]:
    """
    从文本中提取纯文本数学表达式，批量转换为LaTeX行内公式格式（$...$包裹）
    :param text: 输入的原始文本（可混合普通文本、LaTeX、OMML等内容）
    :return: 转换后的LaTeX行内公式列表，转换失败的项保留错误信息
    """
    latex_results = []
    for expr in extract_math_expressions(text):
        latex_code = expr_to_latex(expr)
        # 成功转换则用$包裹为行内格式，失败则直接返回错误
        if not latex_code.startswith("转换失败"):
            latex_results.append(f"${latex_code}$")
        else:
            latex_results.append(latex_code)
    return latex_results


# ===================== 测试与演示 =====================
if __name__ == "__main__":
    sample_text = r"""
    这是一段混合内容的测试文本：

    【需要检测转换的纯文本公式】
    1. 基础运算：3 + 4 * 2 = 11，10 / 2.5 = 4.0
    2. 代数表达式：a + b * c = 10，-5.2 * x + 3 = 0
    3. 带括号：3.14 * (r*2)，(x + y) * (x - y) = x*2 - y*2
    （注：sin(x) 这类函数调用语法不参与批量提取，请用 expr_to_latex("sin(x)") 单条转换）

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
    print("【2. 转换为LaTeX行内格式】")
    for idx, tex in enumerate(extract_char_number_2latex(sample_text), 1):
        print(f"{idx}. {tex}")
