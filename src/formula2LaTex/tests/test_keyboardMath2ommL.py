# -*- coding: utf-8 -*-
"""keyboardMath2ommL 的单元测试。

运行方式（在 src 目录下）:
    python -m unittest formula2LaTex.tests.test_keyboardMath2ommL -v
或直接运行本文件:
    python src/formula2LaTex/tests/test_keyboardMath2ommL.py
"""

import os
import sys
import unittest
import xml.etree.ElementTree as ET

# 直接运行本文件时，把 src 目录加入模块搜索路径
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

from formula2LaTex.keyboardMath2ommL import (  # noqa: E402
    expr_to_omml,
    extract_math_expressions,
    extract_char_number_2omml,
)

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _q(tag: str) -> str:
    """带命名空间的限定名。"""
    return f"{{{M_NS}}}{tag}"


def _parse(omml: str) -> ET.Element:
    """解析 OMML 字符串，非法 XML 直接让断言失败。"""
    return ET.fromstring(omml)


class TestExprToOmml(unittest.TestCase):
    """单个表达式转 OMML。"""

    def test_root_is_oMath_with_namespace(self):
        root = _parse(expr_to_omml("a + b = c"))
        self.assertEqual(root.tag, _q("oMath"))

    def test_xml_wellformed_for_all_structures(self):
        for expr in ["3 + 4 * 2 = 11", "10 / 2.5 = 4.0", "a + b * c = 10",
                     "3.14 * (r*2)", "(x + y) * (x - y) = 1", "-5.2 * x + 3 = 0"]:
            _parse(expr_to_omml(expr))  # 不抛异常即合法

    def test_number_times_number_kept_visible(self):
        # 回归：数字间乘号必须可见（×），剥离会导致 4·2 粘连成 42
        omml = expr_to_omml("3 + 4 * 2 = 11")
        self.assertIn("×", omml)
        root = _parse(omml)
        texts = [t.text or "" for t in root.iter(_q("t"))]
        self.assertNotIn("42", texts)   # 4 与 2 不得合并成 42

    def test_implicit_multiplication_no_visible_times(self):
        # 数×变量走隐式乘法（2x），不应出现 ×
        omml = expr_to_omml("2 * x + y")
        self.assertNotIn("×", omml)

    def test_function_rebuilt_as_mfunc(self):
        # 回归：sin 必须重建为 Word 原生 m:func/m:fName 结构
        root = _parse(expr_to_omml("sin(x) + x"))
        funcs = list(root.iter(_q("func")))
        self.assertTrue(funcs, "未生成 m:func 结构")
        fnames = list(root.iter(_q("fName")))
        self.assertTrue(fnames, "未生成 m:fName 结构")
        fname_texts = [t.text for t in fnames[0].iter(_q("t"))]
        self.assertIn("sin", fname_texts)

    def test_nested_function(self):
        root = _parse(expr_to_omml("sin(cos(x))"))
        self.assertEqual(len(list(root.iter(_q("func")))), 2)

    def test_non_function_parens_not_func(self):
        # 普通括号表达式不应误判为函数
        root = _parse(expr_to_omml("(x + y) * z"))
        self.assertEqual(list(root.iter(_q("func"))), [])

    def test_fraction_structure(self):
        root = _parse(expr_to_omml("10 / 2.5 = 4.0"))
        self.assertTrue(list(root.iter(_q("f"))), "除法应生成 m:f 分数结构")

    def test_invalid_expression_returns_error(self):
        result = expr_to_omml("(")
        self.assertTrue(result.startswith("转换失败"))

    def test_modulo_conversion(self):
        omml = expr_to_omml("a % b = 1")
        _parse(omml)  # XML 合法
        self.assertIn("mod", omml)

    def test_other_function_names_rebuilt(self):
        # cos/tan/log 均应重建为 m:func 且 fName 正确
        for fn in ["cos(x)", "tan(x)", "log(x)"]:
            root = _parse(expr_to_omml(fn))
            funcs = list(root.iter(_q("func")))
            self.assertEqual(len(funcs), 1, f"{fn} 未生成 m:func")
            names = [t.text for fnode in root.iter(_q("fName"))
                     for t in fnode.iter(_q("t"))]
            self.assertIn(fn.split("(")[0], names)

    def test_ln_mapped_to_func(self):
        # sympy 中 ln 归一为 log，但仍应重建为函数对象
        root = _parse(expr_to_omml("ln(y)"))
        self.assertEqual(len(list(root.iter(_q("func")))), 1)

    def test_implicit_multiplication_single_conversion(self):
        # 单条转换支持隐式乘法 2x，XML 合法且数字 2 不与变量粘连
        omml = expr_to_omml("2x + 1")
        root = _parse(omml)
        texts = [t.text or "" for t in root.iter(_q("t"))]
        self.assertIn("2", texts)
        self.assertNotIn("2x", texts)


class TestExtractCharNumber2Omml(unittest.TestCase):
    """批量提取并转 OMML。"""

    def test_each_item_is_valid_omml(self):
        text = "计算 a + b = c，还有 3 + 4 * 2 = 11，函数 sin(x) + 1"
        results = extract_char_number_2omml(text)
        self.assertEqual(len(results), len(extract_math_expressions(text)))
        for omml in results:
            if not omml.startswith("转换失败"):
                root = _parse(omml)
                self.assertEqual(root.tag, _q("oMath"))

    def test_function_call_syntax_not_bulk_extracted(self):
        # 提取正则按设计只识别数字/变量/括号/运算符，不支持 sin(x) 函数调用语法；
        # 函数表达式应通过 expr_to_omml() 单条转换（其 m:func 覆盖见 TestExprToOmml）
        self.assertEqual(extract_char_number_2omml("调用 sin(x) + 1 即可"), [])

    def test_empty_input(self):
        self.assertEqual(extract_char_number_2omml("纯中文无公式"), [])

    def test_latex_and_omml_blocks_ignored(self):
        text = (r"行内 $a+b=c$ 行间 $$x+y=z$$ "
                '<m:oMath xmlns:m="%s"><m:r><m:t>p+q</m:t></m:r></m:oMath>' % M_NS)
        self.assertEqual(extract_char_number_2omml(text), [])


class TestExtractMathExpressions(unittest.TestCase):
    """提取逻辑与 LaTeX 版一致，做关键分支冒烟。"""

    def test_basic_extract(self):
        exprs = extract_math_expressions("结果是 a + b * c = 10 没错")
        self.assertIn("a + b * c = 10", exprs)

    def test_ignore_bare_words_and_numbers(self):
        self.assertEqual(extract_math_expressions("hello 123 world"), [])

    def test_empty(self):
        self.assertEqual(extract_math_expressions(""), [])

    def test_standard_latex_delimiters_ignored(self):
        # \(...\) 与 \[...\] 定界符的内容均不提取
        self.assertEqual(
            extract_math_expressions(r"行内 \(a+b=c\) 行间 \[x+y=z\]"), [])

    def test_modulo_extracted(self):
        self.assertIn("a % b = 1", extract_math_expressions("取模 a % b = 1"))

    def test_implicit_concatenation_not_extracted(self):
        self.assertEqual(extract_math_expressions("式子 2x + 1"), [])

    def test_m_namespace_fragment_removed(self):
        text = '<m:r><m:t>p+q</m:t></m:r> 普通 a+b=c'
        exprs = extract_math_expressions(text)
        self.assertNotIn("p+q", exprs)
        self.assertIn("a+b=c", exprs)


if __name__ == "__main__":
    unittest.main(verbosity=2)
