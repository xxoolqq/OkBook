# -*- coding: utf-8 -*-
r"""latex2omml.py - LaTeX 公式转 OMML（Word 原生公式格式）

转换链路:
  LaTeX
    --latex2mathml (纯 Python)-->  MathML
    --MML2OMML.XSL (Microsoft Office 自带, XSLT 1.0, 经 lxml/libxslt 执行)-->  OMML (m:oMath)

说明:
  - MML2OMML.XSL 为本目录已有的 Office 原版样式表（未改动），纯 XSLT 1.0、
    无 MSXML 扩展、无外部导入，libxslt 可直接执行，无需 Java/Saxon
  - latex2mathml 覆盖 LaTeX 数学环境（分数/根式/上下标/矩阵/希腊字母等）
  - display=True 时输出 m:oMathPara 包裹的显示公式（缩进独立成段），
    否则输出行内 m:oMath

依赖:
  pip install latex2mathml lxml

用法示例:
  python latex2omml.py "\\frac{a}{b}"                 # LaTeX 字符串 → OMML XML
  python latex2omml.py formula.tex --display          # 显示公式（oMathPara 包裹）
  python latex2omml.py input.tex -d output.xml        # 从文件读取并保存
"""

import argparse
import sys
from pathlib import Path

from lxml import etree

XSL_DIR = Path(__file__).resolve().parent
MML2OMML_XSL = XSL_DIR / "MML2OMML.XSL"

# OMML 命名空间
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_OMATH = f"{{{M}}}oMath"
M_OMATHPARA = f"{{{M}}}oMathPara"

# lxml XSLT 转换单例（线程内复用，避免重复编译样式表）
_xslt = None


def _get_xslt() -> "etree.XSLT":
    """懒加载 MML2OMML.XSL 转换对象。"""
    global _xslt
    if _xslt is None:
        if not MML2OMML_XSL.exists():
            raise FileNotFoundError(f"缺少样式表: {MML2OMML_XSL}")
        _xslt = etree.XSLT(etree.parse(str(MML2OMML_XSL)))
    return _xslt


def latex_to_mathml(latex: str, display: bool = False) -> str:
    """LaTeX → MathML（latex2mathml）。

    :param latex: LaTeX 数学公式，可不带 $...$ 定界符
    :param display: True 时 MathML 根元素带 display="block"
    :return: MathML XML 字符串
    """
    from latex2mathml.converter import convert
    return convert(latex, display="block" if display else "inline")


def mathml_to_omml(mathml_xml: str) -> str:
    """MathML → OMML（MML2OMML.XSL，lxml/libxslt 执行）。

    :param mathml_xml: 以 mml:math 为根的 MathML XML 字符串
    :return: OMML XML 字符串（m:oMath 或 m:oMathPara）
    """
    doc = etree.fromstring(mathml_xml.encode("utf-8"))
    result = _get_xslt()(doc)
    return etree.tostring(result.getroot(), encoding="unicode")


def latex_to_omml(latex: str, display: bool = False) -> str:
    """LaTeX → OMML 完整链路。

    :param latex: LaTeX 数学公式
    :param display: 显示公式（输出 m:oMathPara 包裹）
    :return: OMML XML 字符串，可直接写入 word/document.xml
    在latex送入latex2mathml之前，应该清洗latex源码，确保最终能转换成omml

    """
    mathml = latex_to_mathml(latex, display=display)
    omml = mathml_to_omml(mathml)
    # XSL 对 block 公式可能不自动加 oMathPara，这里统一保证
    root = etree.fromstring(omml.encode("utf-8"))
    if display and root.tag != M_OMATHPARA:
        para = etree.Element(M_OMATHPARA, nsmap={None: M})
        idx = list(root).index(root.find(M_OMATH)) if root.find(M_OMATH) is not None else 0
        for child in list(root)[idx:idx + 1]:
            para.append(child)
        root.append(para)
        omml = etree.tostring(root, encoding="unicode")
    return omml


def main():
    ap = argparse.ArgumentParser(
        description="LaTeX 公式转 OMML (latex2mathml + MML2OMML.XSL)")
    ap.add_argument("input", help="LaTeX 公式字符串，或 .tex/.txt 文件路径")
    ap.add_argument("--display", action="store_true", help="作为显示公式（oMathPara 包裹）")
    ap.add_argument("-d", "--dump", default=None, help="结果输出到 XML 文件")
    args = ap.parse_args()

    src = Path(args.input)
    latex = src.read_text(encoding="utf-8").strip() if src.exists() else args.input
    omml = latex_to_omml(latex, display=args.display)
    print(omml)

    if args.dump:
        Path(args.dump).write_text(omml, encoding="utf-8")
        print(f"结果已写入: {args.dump}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
