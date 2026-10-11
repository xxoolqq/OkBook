# -*- coding: utf-8 -*-
"""规约E：汉字右上角带圈序号 —— markdown-it-py 插件 + docx 上标圆圈渲染

语法（紧贴汉字）::

    <汉字>^{<数字>}

示例::

    人之履^{1} 忧患，大较^{2}有三：

与 TS 版（ColaMD src/extensions/circled-sup）行为对齐：

- 恰好一个汉字（基本 CJK 区 U+4E00-U+9FA5）+ ``^{`` + 纯数字 + ``}``；
- 非汉字紧贴不解析；数字串可多位（圆圈随位数加宽为胶囊形）；
- 代码块 / 行内代码内不解析（反引号规则先整段消费）；
- ``\\^`` 转义：inline 规则检查的是原始源码，汉字与 ``^`` 之间隔着
  ``\\`` 时不命中（escape 规则随后把 ``\\^`` 消费为字面 ``^``）。

docx 渲染：汉字为普通 run（继承粗体/斜体/删除线）；数字为右上角带圈
上标——DrawingML 内联椭圆（``wps:wsp`` + ``prstGeom ellipse``，无填充、
0.75pt 描边）内居中小号数字，run 加 ``w:vertAlign superscript`` 提升至
右上角，视觉对齐 TS style.css（0.55em、1px currentColor 圆圈）。
"""

from __future__ import annotations

import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from ._mdit_text import bounded_text_rule

_CJK_RE = re.compile("[" + chr(0x4E00) + "-" + chr(0x9FA5) + "]")
_OPEN = "^{"
_CLOSE = "}"

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

# ── 视觉尺寸（正文 12pt 基准，对齐 style.css）────────────────────────────
# 数字 0.55em ≈ 6.5pt；圆圈 1.3em（em 相对数字自身字号）≈ 8.6pt
_EMU_PER_PT = 12700
_CIRCLE_D = 109000                 # 圆圈直径 ≈ 8.58pt
_NUM_SIZE_HALF_PT = "13"           # 数字 6.5pt
_BORDER_EMU = 9525                 # 0.75pt（≈ CSS 1px/96dpi）
_shape_id = 0


# ============================ markdown-it 行内规则 ==========================

def _circled_sup_rule(state, silent: bool) -> bool:
    """``汉字^{数字}`` → 原子 token ``circled_sup``（attrs: char/num）。"""
    start = state.pos
    src = state.src
    pos_max = state.posMax
    if start >= pos_max or not _CJK_RE.fullmatch(src[start]):
        return False
    if not src.startswith(_OPEN, start + 1):
        return False

    k = start + 1 + len(_OPEN)
    n_start = k
    while k < pos_max and src[k].isdigit():
        k += 1
    if k == n_start or k >= pos_max or src[k] != _CLOSE:
        return False

    num = src[n_start:k]
    if silent:
        return True

    token = state.push("circled_sup", "", 0)
    token.attrSet("char", src[start])
    token.attrSet("num", num)
    token.content = f"{src[start]}{_OPEN}{num}{_CLOSE}"
    state.pos = k + 1
    return True


def circled_sup_plugin(md) -> None:
    """注册带圈序号行内规则（CJK 终止符由共享 bounded_text_rule 提供）。"""
    md.inline.ruler.at("text", bounded_text_rule)
    md.inline.ruler.before("emphasis", "circled_sup", _circled_sup_rule)


# ============================ docx 带圈上标 ================================

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _new_el(ns: str, tag: str, parent=None, **attrs):
    el = etree.Element(f"{{{ns}}}{tag}")
    for k, v in attrs.items():
        el.set(k, v)
    if parent is not None:
        parent.append(el)
    return el


def _build_circle_run(num: str):
    """构造含椭圆带圈上标数字的 w:r（superscript + DrawingML ellipse）。"""
    global _shape_id
    _shape_id += 1
    shape_id = _shape_id

    n = len(num)
    width = _CIRCLE_D if n == 1 else int(_CIRCLE_D * (0.62 * n + 0.38))

    r_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    rPr.append(vert)
    r_el.append(rPr)

    drawing = OxmlElement("w:drawing")
    # 根上显式声明绘图命名空间，避免 lxml 生成 ns0 前缀
    ns_map = {"wp": _WP, "a": _A, "wps": _WPS, "w": _W}
    inline = etree.Element(
        f"{{{_WP}}}inline", nsmap=ns_map,
        attrib={f"{{{_WP}}}distT": "0", f"{{{_WP}}}distB": "0",
                f"{{{_WP}}}distL": "0", f"{{{_WP}}}distR": "0"})
    drawing.append(inline)
    _new_el(_WP, "extent", inline, cx=str(width), cy=str(_CIRCLE_D))
    _new_el(_WP, "effectExtent", inline, l="0", t="0", r="0", b="0")
    _new_el(_WP, "docPr", inline, id=str(shape_id),
            name=f"circledSup{shape_id}")
    c_nv = _new_el(_WP, "cNvGraphicFramePr", inline)
    _new_el(_A, "graphicFrameLocks", c_nv, noChangeAspect="1")

    graphic = _new_el(_A, "graphic", inline)
    graphic_data = _new_el(_A, "graphicData", graphic,
                           uri=_WPS)
    wsp = _new_el(_WPS, "wsp", graphic_data)
    _new_el(_WPS, "cNvSpPr", wsp)

    sp_pr = _new_el(_WPS, "spPr", wsp)
    xfrm = _new_el(_A, "xfrm", sp_pr)
    _new_el(_A, "off", xfrm, x="0", y="0")
    _new_el(_A, "ext", xfrm, cx=str(width), cy=str(_CIRCLE_D))
    geom = _new_el(_A, "prstGeom", sp_pr, prst="ellipse")
    _new_el(_A, "avLst", geom)
    _new_el(_A, "noFill", sp_pr)
    ln = _new_el(_A, "ln", sp_pr, w=str(_BORDER_EMU))
    solid = _new_el(_A, "solidFill", ln)
    _new_el(_A, "srgbClr", solid, val="000000")

    txbx = _new_el(_WPS, "txbx", wsp)
    content = _new_el(_W, "txbxContent", txbx)
    p_el = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    pPr.append(spacing)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)
    p_el.append(pPr)
    num_r = OxmlElement("w:r")
    num_rpr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    num_rpr.append(rFonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), _NUM_SIZE_HALF_PT)
    num_rpr.append(sz)
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), _NUM_SIZE_HALF_PT)
    num_rpr.append(sz_cs)
    num_r.append(num_rpr)
    t_el = OxmlElement("w:t")
    t_el.text = num
    num_r.append(t_el)
    p_el.append(num_r)
    content.append(p_el)

    body_pr = _new_el(_WPS, "bodyPr",
                      rot="0", spcFirstLastPara="0",
                      vertOverflow="overflow", horzOverflow="overflow",
                      vert="horz", wrap="square",
                      lIns="0", tIns="0", rIns="0", bIns="0",
                      anchor="ctr", anchorCtr="0")
    wsp.append(body_pr)

    r_el.append(drawing)
    return r_el


def add_circled_sup(paragraph, char: str, num: str,
                    bold=False, italic=False, strike=False) -> None:
    """向段落追加「汉字 + 右上角带圈数字上标」。"""
    base_run = paragraph.add_run(char)
    if bold:
        base_run.bold = True
    if italic:
        base_run.italic = True
    if strike:
        base_run.font.strike = True
    paragraph._element.append(_build_circle_run(num))


# ============================ markdocx 装配 ================================

_installed = False


def _handle_circled_sup(builder, paragraph, token, *,
                        bold=False, italic=False, strike=False, link_href=None):
    """渲染 circled_sup 原子 token：汉字 + 圆圈上标。"""
    add_circled_sup(
        paragraph,
        token.attrGet("char") or "",
        token.attrGet("num") or "",
        bold=bold, italic=italic, strike=strike,
    )


def install() -> None:
    """装配 circled_sup（幂等）。

    - 解析侧：``register_plugin`` 挂载 circled_sup_plugin；
    - 渲染侧：``DocxBuilder.register_inline`` 注册原子 handler，直接产出
      汉字 + DrawingML 圆圈上标（携带当前 bold/italic/strike 状态）。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(circled_sup_plugin)
    DocxBuilder.register_inline("circled_sup", _handle_circled_sup)
    _installed = True
