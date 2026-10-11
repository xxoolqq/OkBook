# -*- coding: utf-8 -*-
"""keyboardMathtoLatext 的单元测试。

运行方式（在 src 目录下）:
    python -m unittest formula2LaTex.tests.test_keyboardMathtoLatext -v
或直接运行本文件:
    python src/formula2LaTex/tests/test_keyboardMathtoLatext.py
"""

import os
import sys
import unittest

# 直接运行本文件时，把 src 目录加入模块搜索路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

from formula2LaTex.keyboardMathtoLatext import (  # noqa: E402
    expr_to_latex,
    extract_math_expressions,
    extract_char_number_2latex,
)

SAMPLE = r"""
1. 基础运算：3 + 4 * 2 = 11，10 / 2.5 = 4.0
2. 代数表达式：a + b * c = 10，-5.2 * x + 3 = 0
3. 带括号：3.14 * (r*2)，(x + y) * (x - y) = x*2 - y*2
LaTeX行内：$x^2 + y^2 = r^2$
LaTeX行间：$$\frac{a}{b}$$
OMML块：<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <m:r><m:t>z+1</m:t></m:r>
</m:oMath>
幂运算忽略：x^2、2^10 = 1024
"""


class TestExtractMathExpressions(unittest.TestCase):
    """纯文本数学表达式提取。"""

    def test_extract_basic(self):
        exprs = extract_math_expressions(SAMPLE)
        # 样例中 6 个完整表达式；"2^10 = 1024" 因 ^ 不支持，被截取出 "10 = 1024"
        self.assertEqual(len(exprs), 7)
        self.assertIn("3 + 4 * 2 = 11", exprs)
        self.assertIn("a + b * c = 10", exprs)
        self.assertIn("10 = 1024", exprs)

    def test_ignore_latex_blocks(self):
        exprs = extract_math_expressions("前文 $x^2 + y^2 = r^2$ 后文")
        self.assertFalse(any("x^2" in e or "y^2" in e for e in exprs))

    def test_ignore_display_latex_block(self):
        exprs = extract_math_expressions("公式 $$\\frac{a}{b} + c = d$$ 结束")
        self.assertEqual(exprs, [])

    def test_ignore_omml_block(self):
        text = ('<m:oMath xmlns:m="http://x"><m:r><m:t>a+b</m:t></m:r></m:oMath>'
                " 普通文字")
        self.assertEqual(extract_math_expressions(text), [])

    def test_ignore_bare_number(self):
        # 单独数字不含运算，不提取
        self.assertEqual(extract_math_expressions("数字 123 和 3.14"), [])

    def test_ignore_plain_words(self):
        self.assertEqual(extract_math_expressions("hello world foo bar"), [])

    def test_ignore_power_operator(self):
        # ^ 不在支持运算符集合内
        self.assertNotIn("x^2", extract_math_expressions("x^2 是幂运算"))

    def test_empty_input(self):
        self.assertEqual(extract_math_expressions(""), [])

    def test_decimal_and_negative(self):
        exprs = extract_math_expressions("结果 .5 + -3.14 = 0")
        self.assertTrue(any(".5" in e for e in exprs))

    def test_ignore_standard_inline_delimiters(self):
        # \(...\) 标准行内 LaTeX 定界符
        self.assertEqual(extract_math_expressions(r"前文 \(a+b=c\) 后文"), [])

    def test_ignore_standard_display_delimiters(self):
        # \[...\] 标准行间 LaTeX 定界符
        self.assertEqual(extract_math_expressions(r"前文 \[x+y=z\] 后文"), [])

    def test_m_namespace_fragment_removed(self):
        # 兜底正则：零散 m: 标签碎片（非 oMath 包裹）也应移除，剩余正常表达式仍提取
        text = '<m:r><m:t>p+q</m:t></m:r> 普通 a+b=c'
        exprs = extract_math_expressions(text)
        self.assertNotIn("p+q", exprs)
        self.assertIn("a+b=c", exprs)

    def test_modulo_operator_extracted(self):
        self.assertIn("a % b = 1", extract_math_expressions("取模 a % b = 1"))

    def test_implicit_concatenation_not_extracted(self):
        # "2x" 无显式运算符，批量提取按设计不识别（单条转换仍支持隐式乘法）
        self.assertEqual(extract_math_expressions("式子 2x + 1"), [])

    def test_dot_leading_decimal_extracted(self):
        self.assertIn(".5*x", extract_math_expressions("结果 .5*x"))

    def test_backslash_residual_filtered(self):
        # 含反斜杠的 LaTeX 残留片段被兜底过滤
        exprs = extract_math_expressions(r"alpha \beta x+y=z")
        self.assertEqual(exprs, ["x+y=z"])

    def test_nested_parens_extracted(self):
        self.assertIn("(a+b)*(c-d)=1",
                      extract_math_expressions("(a+b)*(c-d)=1"))


class TestExprToLatex(unittest.TestCase):
    """单个表达式转 LaTeX。"""

    def test_arithmetic_equation_not_bool(self):
        # 回归：Eq(11,11) 不得求值为 True
        result = expr_to_latex("3 + 4 * 2 = 11")
        self.assertNotIn("True", result)
        self.assertIn("=", result)
        self.assertIn("11", result)

    def test_fraction(self):
        self.assertIn(r"\frac", expr_to_latex("10 / 2.5 = 4.0"))

    def test_cdot_has_spaces(self):
        # 回归：mul_symbol 必须带空格，不能生成非法命令 \cdotc
        result = expr_to_latex("a + b * c = 10")
        self.assertIn(r"\cdot ", result)
        self.assertNotRegex(result, r"\\cdot[a-zA-Z]")

    def test_function_name(self):
        self.assertIn(r"\sin", expr_to_latex("sin(x) + x"))

    def test_invalid_expression_returns_error(self):
        result = expr_to_latex("(")
        self.assertTrue(result.startswith("转换失败"))

    def test_modulo_to_bmod(self):
        # 取模运算符 → \bmod
        self.assertIn(r"\bmod", expr_to_latex("a % b = 1"))

    def test_implicit_multiplication_single_conversion(self):
        # 单条转换支持隐式乘法：2x → 2 \cdot x
        result = expr_to_latex("2x + 1")
        self.assertIn(r"\cdot", result)
        self.assertNotIn("转换失败", result)

    def test_dot_leading_decimal_conversion(self):
        # .5 规范化为 0.5
        result = expr_to_latex(".5*x")
        self.assertIn("0.5", result)

    def test_latex_source_input_fails_gracefully(self):
        # 传入 LaTeX 源码（非键盘表达式）应返回错误信息而非异常
        result = expr_to_latex(r"\frac{a}{b}")
        self.assertTrue(result.startswith("转换失败"))


class TestExtractCharNumber2Latex(unittest.TestCase):
    """批量提取并转 LaTeX 行内格式。"""

    def test_results_wrapped_in_dollars(self):
        results = extract_char_number_2latex("计算 a + b = c 即可")
        self.assertTrue(results)
        for item in results:
            if not item.startswith("转换失败"):
                self.assertTrue(item.startswith("$") and item.endswith("$"))

    def test_count_matches_extraction(self):
        text = "a + b = c，另外 1 + 1 = 2"
        self.assertEqual(
            len(extract_char_number_2latex(text)),
            len(extract_math_expressions(text)),
        )

    def test_empty_input(self):
        self.assertEqual(extract_char_number_2latex("无公式文字"), [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
