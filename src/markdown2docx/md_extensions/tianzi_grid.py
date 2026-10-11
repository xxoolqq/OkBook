# -*- coding: utf-8 -*-
"""规约G：汉字田字格 —— markdown-it-py 插件 + docx DrawingML 田字格渲染

语法（``++`` 之间的内容记为 inner，三种形态互斥）::

    ++你好++          纯汉字       → 每字一格（有字）
    ++(3)++           括号纯数字   → N 个空白格（N>0）
    ++()++            空括号       → 1 个空白格
    ++(tian1qi4)++    括号拼音     → 按音节拆格，格上方带调拼音

不满足任一形态（``++abc++``、``++你(3)++``、``++3++``、``++(0)++``）
一律非法，原样保留为普通文本；代码块 / 行内代码内不解析；``\\+`` 转义。

与 TS 版（ColaMD src/extensions/tianzi-grid）逐字符对齐：
``RE_TIANZI = /\\+\\+([^+\\n]*?)\\+\\+/g``，inner 不允许 ``+`` 与换行；
拼音形态用独立严格校验（仅小写字母+1-4，不含空格——本规约不沿用
规约B/B2 的空格放宽），转换复用 pinyin_ruby 引擎。

docx 渲染：一个 ``++...++`` token = 一个内联 DrawingML 组合形状
（``wpg:wgp``），每格含：

- 上方拼音行：7.5pt Segoe UI #555 居中（无拼音也占位，格底对齐）；
- 正方形格框 26.4pt（2.2em）：0.75pt #444 实线矩形；
- 中央十字：#D38B8B 虚线连接线（横+竖）；
- 汉字：16pt 楷体 #111 居中于框内。
相邻格框线重叠 1px（pitch = 边长 − 线宽），对齐 style.css margin-left:-1px。
"""

from __future__ import annotations

import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from .pinyin_ruby import convert_pinyin

# ── 词法（对齐 lib.ts）──────────────────────────────────────────────────────
_HAN_RE = re.compile("[" + chr(0x4E00) + "-" + chr(0x9FA5) + "]+")
_PAREN_RE = re.compile(r"^\((.*)\)$", re.S)
_DIGITS_RE = re.compile(r"\d+")
_PINYIN_RE = re.compile(r"(?:[a-z]+[1-4]?)+")

_OPEN = "++"
_CLOSE = "++"

# ── 视觉尺寸（正文 12pt 基准，对齐 style.css 的 em 规格）────────────────────
_EMU_PER_PT = 12700
_CELL = int(round(2.2 * 12 * _EMU_PER_PT))  # 格框 2.2em = 26.4pt = 335280
_PY_H = int(round(1 * 12 * _EMU_PER_PT))    # 拼音行高 1em = 152400
_PY_GAP = int(round(0.3 * 12 * _EMU_PER_PT))  # 间距 0.3em = 45720
_BOX_Y = _PY_H + _PY_GAP
_TOTAL_H = _BOX_Y + _CELL
_BORDER = 9525                           # 0.75pt（≈ CSS 1px/96dpi）
_PITCH = _CELL - _BORDER                 # 相邻格框线折叠 1px

_COLOR_BORDER = "444444"
_COLOR_CROSS = "D38B8B"
_COLOR_CHAR = "111111"
_COLOR_PY = "555555"

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

_shape_id = 0


# ============================ 词法（lib.ts parseCells） =====================

def parse_cells(inner: str):
    """inner 分类并展开为格子列表；非法返回 None。

    返回 ``(kind, cells)``，cells 为 ``{'char'?,'pinyin'?}`` 列表。
    """
    if _HAN_RE.fullmatch(inner):
        return "chars", [{"char": ch} for ch in inner]

    m = _PAREN_RE.match(inner)
    if m:
        p = m.group(1)
        if p == "":
            return "blank", [{}]
        if _DIGITS_RE.fullmatch(p):
            n = int(p)
            if n <= 0:
                return None
            return "blank", [{} for _ in range(n)]
        if _PINYIN_RE.fullmatch(p):
            syllables = convert_pinyin(p).split()
            if not syllables:
                return None
            return "pinyin", [{"pinyin": s} for s in syllables]
        return None
    return None


# ============================ markdown-it 行内规则 ==========================

def _tianzi_rule(state, silent: bool) -> bool:
    """``++inner++``（inner 合法）→ 原子 token ``tianzi_grid``（attr raw）。"""
    start = state.pos
    src = state.src
    pos_max = state.posMax
    if not src.startswith(_OPEN, start):
        return False
    # '\+' 转义：escape 规则先消费 '\x'，正常不会走到这里；双保险
    if start > 0 and src[start - 1] == "\\":
        return False

    k = start + len(_OPEN)
    while k < pos_max and src[k] != "+" and src[k] != "\n":
        k += 1
    if k + 1 >= pos_max or src[k:k + 2] != _CLOSE:
        return False

    inner = src[start + len(_OPEN):k]
    if parse_cells(inner) is None:
        return False  # 非法 token 留作普通文本，继续尝试后续位置

    if silent:
        return True

    token = state.push("tianzi_grid", "", 0)
    token.attrSet("raw", inner)
    token.content = f"{_OPEN}{inner}{_CLOSE}"
    state.pos = k + len(_CLOSE)
    return True


def tianzi_grid_plugin(md) -> None:
    """注册田字格行内规则（'+' 本就是内置 text 终止符）。"""
    md.inline.ruler.before("emphasis", "tianzi_grid", _tianzi_rule)


# ============================ DrawingML 构造 ================================

# inline 根上统一声明绘图命名空间，子元素即可复用规范前缀
# （文档模板根只声明了 wps/wpg，a/wp 需在此显式给出，避免 lxml 生成 ns0）
_NSMAP = {"wp": _WP, "a": _A, "wps": _WPS, "wpg": _WPG, "w": _W}


def _el(ns: str, tag: str, parent=None, **attrs):
    el = etree.Element(f"{{{ns}}}{tag}")
    for k, v in attrs.items():
        el.set(k, v)
    if parent is not None:
        parent.append(el)
    return el


def _next_id() -> int:
    global _shape_id
    _shape_id += 1
    return _shape_id


def _solid_line(parent, color: str, dashed: bool, width: int = _BORDER):
    ln = _el(_A, "ln", parent, w=str(width))
    solid = _el(_A, "solidFill", ln)
    _el(_A, "srgbClr", solid, val=color)
    if dashed:
        _el(_A, "prstDash", ln, val="dash")
    return ln


def _text_run(p_el, text: str, *, font: str, half_pt: str, color: str,
              eastasia: bool) -> None:
    r_el = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    if eastasia:
        rfonts.set(qn("w:ascii"), font)
        rfonts.set(qn("w:hAnsi"), font)
        rfonts.set(qn("w:eastAsia"), font)
    else:
        rfonts.set(qn("w:ascii"), font)
        rfonts.set(qn("w:hAnsi"), font)
    rpr.append(rfonts)
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color)
    rpr.append(c)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), half_pt)
    rpr.append(sz)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), half_pt)
    rpr.append(szcs)
    r_el.append(rpr)
    t = OxmlElement("w:t")
    t.text = text
    r_el.append(t)
    p_el.append(r_el)


def _text_paragraph(text: str, *, font: str, half_pt: str, color: str,
                    eastasia: bool):
    p_el = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "240")
    spacing.set(qn("w:lineRule"), "auto")
    ppr.append(spacing)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    ppr.append(jc)
    p_el.append(ppr)
    if text:
        _text_run(p_el, text, font=font, half_pt=half_pt, color=color,
                  eastasia=eastasia)
    return p_el


def _text_box_shape(parent, x: int, y: int, cx: int, cy: int, text: str,
                    *, font: str, half_pt: str, color: str,
                    eastasia: bool, anchor: str, boxed: bool) -> None:
    """无边框文本形状（拼音行 / 有字格合一的矩形框）。"""
    wsp = _el(_WPS, "wsp", parent)
    _el(_WPS, "cNvSpPr", wsp, txBox="1")
    sp_pr = _el(_WPS, "spPr", wsp)
    xfrm = _el(_A, "xfrm", sp_pr)
    _el(_A, "off", xfrm, x=str(x), y=str(y))
    _el(_A, "ext", xfrm, cx=str(cx), cy=str(cy))
    geom = _el(_A, "prstGeom", sp_pr, prst="rect")
    _el(_A, "avLst", geom)
    _el(_A, "noFill", sp_pr)
    ln = _el(_A, "ln", sp_pr)
    if boxed:
        solid = _el(_A, "solidFill", ln)
        _el(_A, "srgbClr", solid, val=_COLOR_BORDER)
        ln.set("w", str(_BORDER))
    else:
        _el(_A, "noFill", ln)

    txbx = _el(_WPS, "txbx", wsp)
    content = _el(_W, "txbxContent", txbx)
    content.append(_text_paragraph(
        text, font=font, half_pt=half_pt, color=color, eastasia=eastasia))
    _el(_WPS, "bodyPr", wsp,
        rot="0", spcFirstLastPara="0", vertOverflow="overflow",
        horzOverflow="overflow", vert="horz",
        wrap="none" if not eastasia else "square",
        lIns="0", tIns="0", rIns="0", bIns="0",
        anchor=anchor, anchorCtr="0")


def _cross_lines(parent, x: int, y: int) -> None:
    """格框中央横/竖红色虚线（wps:wsp 直线形状；比 cxnSp 兼容性好）。"""
    mid = _CELL // 2
    for off_x, off_y, ext_cx, ext_cy in (
        (0, mid, _CELL, 1),       # 横虚线（cy 给 1EMU 防零尺寸退化）
        (mid, 0, 1, _CELL),       # 竖虚线（cx 给 1EMU）
    ):
        wsp = _el(_WPS, "wsp", parent)
        _el(_WPS, "cNvSpPr", wsp)
        sp_pr = _el(_WPS, "spPr", wsp)
        xfrm = _el(_A, "xfrm", sp_pr)
        _el(_A, "off", xfrm, x=str(x + off_x), y=str(y + off_y))
        _el(_A, "ext", xfrm, cx=str(ext_cx), cy=str(ext_cy))
        geom = _el(_A, "prstGeom", sp_pr, prst="line")
        _el(_A, "avLst", geom)
        _solid_line(sp_pr, _COLOR_CROSS, dashed=True)


def build_grid_drawing(cells: list):
    """构造含整组田字格的 w:drawing 元素。"""
    n = len(cells)
    total_w = _CELL + (n - 1) * _PITCH

    drawing = OxmlElement("w:drawing")
    inline = etree.Element(f"{{{_WP}}}inline", nsmap=_NSMAP,
                           attrib={f"{{{_WP}}}distT": "0",
                                   f"{{{_WP}}}distB": "0",
                                   f"{{{_WP}}}distL": "0",
                                   f"{{{_WP}}}distR": "0"})
    drawing.append(inline)
    _el(_WP, "extent", inline, cx=str(total_w), cy=str(_TOTAL_H))
    _el(_WP, "effectExtent", inline, l="0", t="0", r="0", b="0")
    _el(_WP, "docPr", inline, id=str(_next_id()), name="tianziGrid")
    c_nv = _el(_WP, "cNvGraphicFramePr", inline)
    _el(_A, "graphicFrameLocks", c_nv, noChangeAspect="1")

    graphic = _el(_A, "graphic", inline)
    graphic_data = _el(_A, "graphicData", graphic, uri=_WPG)
    group = _el(_WPG, "wgp", graphic_data)
    _el(_WPG, "cNvGrpSpPr", group)
    grp_pr = _el(_WPG, "grpSpPr", group)
    xfrm = _el(_A, "xfrm", grp_pr)
    _el(_A, "off", xfrm, x="0", y="0")
    _el(_A, "ext", xfrm, cx=str(total_w), cy=str(_TOTAL_H))
    _el(_A, "chOff", xfrm, x="0", y="0")
    _el(_A, "chExt", xfrm, cx=str(total_w), cy=str(_TOTAL_H))

    for i, cell in enumerate(cells):
        x = i * _PITCH
        # 上方拼音行（无拼音也占位，保证所有格底部对齐）
        _text_box_shape(
            group, x, 0, _CELL, _PY_H, cell.get("pinyin", ""),
            font="Segoe UI", half_pt="15", color=_COLOR_PY,
            eastasia=False, anchor="b", boxed=False)
        # 虚线十字（先于矩形，框线压在端点上）
        _cross_lines(group, x, _BOX_Y)
        # 格框 + 居中汉字（空白格为空文本）
        _text_box_shape(
            group, x, _BOX_Y, _CELL, _CELL, cell.get("char", ""),
            font="KaiTi", half_pt="32", color=_COLOR_CHAR,
            eastasia=True, anchor="ctr", boxed=True)

    return drawing


# ============================ markdocx 装配 ================================

_installed = False


def _handle_tianzi_grid(builder, paragraph, token, *,
                        bold=False, italic=False, strike=False, link_href=None):
    """渲染 tianzi_grid 原子 token：内联田字格 DrawingML 图形。"""
    raw = token.attrGet("raw") or ""
    model = parse_cells(raw)
    if model is None:
        return  # 理论不会发生
    _kind, cells = model
    run = paragraph.add_run()
    run._element.append(build_grid_drawing(cells))


def install() -> None:
    """装配田字格能力到 markdocx 管线（幂等）。

    - 解析侧：``register_plugin`` 挂载 tianzi_grid_plugin；
    - 渲染侧：``DocxBuilder.register_inline`` 注册原子 handler，直接追加
      一个内联组合图形 run。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(tianzi_grid_plugin)
    DocxBuilder.register_inline("tianzi_grid", _handle_tianzi_grid)
    _installed = True
