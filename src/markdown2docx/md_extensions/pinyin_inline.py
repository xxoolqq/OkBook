# -*- coding: utf-8 -*-
"""规约B2：同行平级拼音 —— markdown-it-py 插件 + docx 同行拼音渲染

语法::

    <汉字>[<数字声调拼音>]

拼音与汉字同一行、在汉字右侧并列。示例::

    姑娘[xiuhua4]
    三晋大地[san1jin4da4di4]

与规约B（pinyin_ruby，拼音在汉字上方 w:ruby）的区别仅两点：

1. 定界符用方括号 ``[...]``；
2. 渲染为普通段落内两个 run：汉字（正文大小）+ 右侧带调拼音
   （0.85em、#666 灰色、Segoe UI，左侧 0.25em 间隙，对齐 TS style.css）。

识别口径（合法字符、基串裁剪、代码块不解析、``\\[`` 转义、非法原样
保留）与规约B 完全一致，行内规则由 pinyin_ruby.make_annotation_rule
统一构造，拼音转换复用同一引擎。

多音节支持两种写法：连写 ``san1jin4da4di4`` 与空格分隔
``san1 jin4 da4 di4``（规约示例写法；空格分隔为按文档示例在
TS 参考正则之上放宽，两端已同步）。
"""

from __future__ import annotations

from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ._mdit_text import bounded_text_rule
from .pinyin_ruby import (
    convert_pinyin,
    make_annotation_rule,
)

# 对齐 style.css：0.85em（正文 12pt → 10pt）、#666、Segoe UI
_PINYIN_FONT = "Segoe UI"
_PINYIN_SIZE = Pt(10)
_PINYIN_COLOR = RGBColor(0x66, 0x66, 0x66)

_pinyin_inline_rule = make_annotation_rule("[", "]", "pinyin_inline")


def pinyin_inline_plugin(md) -> None:
    """注册同行平级拼音行内规则（CJK 终止符由共享 bounded_text_rule 提供）。"""
    md.inline.ruler.at("text", bounded_text_rule)
    md.inline.ruler.before("emphasis", "pinyin_inline", _pinyin_inline_rule)


# ============================ docx 同行拼音 =================================

def add_pinyin_inline(paragraph, hanzi: str, raw_pinyin: str,
                      bold=False, italic=False, strike=False) -> None:
    """向段落追加「汉字 + 右侧小字灰色带调拼音」两个 run。"""
    # 汉字 run：沿用正文默认字体/字号，继承当前粗体/斜体/删除线
    base_run = paragraph.add_run(hanzi)
    if bold:
        base_run.bold = True
    if italic:
        base_run.italic = True
    if strike:
        base_run.font.strike = True

    # 间隙 run（0.25em ≈ 3pt 空格，随拼音字号缩小，视觉对齐 CSS margin）
    gap = paragraph.add_run(" ")
    gap.font.size = _PINYIN_SIZE
    gap.font.color.rgb = _PINYIN_COLOR

    # 拼音 run：小字、灰色、西文字体
    py_run = paragraph.add_run(convert_pinyin(raw_pinyin))
    py_run.font.name = _PINYIN_FONT
    rPr = py_run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), _PINYIN_FONT)
    rFonts.set(qn("w:hAnsi"), _PINYIN_FONT)
    py_run.font.size = _PINYIN_SIZE
    py_run.font.color.rgb = _PINYIN_COLOR
    if bold:
        py_run.bold = True
    if italic:
        py_run.italic = True
    if strike:
        py_run.font.strike = True


# ============================ markdocx 装配 =================================

_installed = False


def _handle_pinyin_inline(builder, paragraph, token, *,
                          bold=False, italic=False, strike=False, link_href=None):
    """渲染 pinyin_inline 原子 token：汉字 + 小号灰字拼音。"""
    add_pinyin_inline(
        paragraph,
        token.attrGet("hanzi") or "",
        token.attrGet("pinyin") or "",
        bold=bold, italic=italic, strike=strike,
    )


def install() -> None:
    """把同行平级拼音能力装配进 markdocx 管线（幂等）。

    - 解析侧：``register_plugin`` 挂载 pinyin_inline_plugin；
    - 渲染侧：``DocxBuilder.register_inline`` 注册 pinyin_inline 原子 handler，
      直接产出汉字 + 小号灰字拼音 run（携带当前 bold/italic/strike 状态）。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(pinyin_inline_plugin)
    DocxBuilder.register_inline("pinyin_inline", _handle_pinyin_inline)
    _installed = True
