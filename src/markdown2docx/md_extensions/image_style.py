# -*- coding: utf-8 -*-
"""规约D：图片样式（cherry markdown 第一阶段）—— docx 渲染扩展

语法（在标准图片 alt 后追加 ``#`` 分隔参数）::

    ![<描述>#<宽度>#<高度>#<对齐>#<样式>...](<url>)

- 尺寸（前两个位置）：``auto`` / ``100px`` / ``50%``（允许小数）；
- 对齐（顺序任意）：``left`` / ``center`` / ``right``；
  ``float-left`` / ``float-right`` 第二阶段才做浮动，本阶段按普通左右对齐渲染；
- 样式：``border``(``B``) 边框、``shadow``(``S``) 阴影、``radius``(``R``) 圆角；
- 不满足尺寸/对齐/样式关键字的 token 静默忽略；无 ``#`` 时退化为标准图片，
  走 markdocx 原渲染路径，零行为变化。

与 TS 版（ColaMD src/extensions/image-style/lib.ts parseImageAlt）逐字符
对齐：``#`` 取首个、参数顺序固定宽→高→对齐→B/S/R、未知 token 忽略。

docx 渲染：
- px 按 96 DPI 换算 EMU；% 相对当前节正文区宽（高）度；``auto``/缺省用
  图片自然尺寸，超出正文区时等比缩小；既无宽也无高时沿用 markdocx 的
  ``image_max_width``（5.5 英寸）；
- left/center/right → 段落对齐；
- B 边框 / S 阴影 / R 圆角 → DrawingML（``pic:spPr`` 下 ``a:ln``、
  ``a:effectLst/a:outerShdw``、``a:prstGeom prst="roundRect"``），
  视觉对齐 TS style.css（1px #ddd、0 2px 8px 15% 黑、8px 圆角）。
"""

from __future__ import annotations

import os
import re

from docx.shared import Emu, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

_RE_SIZE = re.compile(r"^(?:auto|\d+(?:\.\d+)?px|\d+(?:\.\d+)?%)$")
_EMU_PER_PX = 9525  # 914400 EMU/英寸 ÷ 96 px/英寸

_ALIGN_MAP = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    # 第二阶段浮动：本阶段按普通对齐渲染（对齐 lib.ts 注释）
    "float-left": WD_ALIGN_PARAGRAPH.LEFT,
    "float-right": WD_ALIGN_PARAGRAPH.RIGHT,
}

_DEFAULT_PARAMS = {"width": "", "height": "", "align": "",
                   "border": False, "shadow": False, "radius": False}


# ============================ alt 参数解析（对齐 lib.ts） ==================

def parse_image_alt(alt: str) -> tuple[str, dict]:
    """把 ``描述#宽#高#对齐#样式`` 拆成纯描述与参数对象。

    无 ``#`` 时返回原 alt 与默认参数；未知 token 静默忽略。
    """
    hash_idx = alt.find("#")
    if hash_idx < 0:
        return alt, dict(_DEFAULT_PARAMS)

    pure_alt = alt[:hash_idx]
    tokens = [t for t in alt[hash_idx + 1:].split("#") if t]

    params = dict(_DEFAULT_PARAMS)
    size_count = 0
    for token in tokens:
        if _RE_SIZE.match(token):
            if size_count == 0:
                params["width"] = token
            elif size_count == 1:
                params["height"] = token
            size_count += 1
        elif token in _ALIGN_MAP:
            params["align"] = token
        elif token in ("border", "B"):
            params["border"] = True
        elif token in ("shadow", "S"):
            params["shadow"] = True
        elif token in ("radius", "R"):
            params["radius"] = True
        # 未知 token 忽略
    return pure_alt, params


def stringify_image_alt(alt: str, params: dict) -> str:
    """参数拼回 cherry 语法 alt（宽→高→对齐→B/S/R）；无参数返回纯 alt。"""
    parts = [alt]
    if params.get("width"):
        parts.append(params["width"])
    if params.get("height"):
        parts.append(params["height"])
    if params.get("align"):
        parts.append(params["align"])
    if params.get("border"):
        parts.append("B")
    if params.get("shadow"):
        parts.append("S")
    if params.get("radius"):
        parts.append("R")
    return alt if len(parts) == 1 else "#".join(parts)


# ============================ 尺寸换算 =====================================

def _size_to_emu(raw: str, base_emu: int) -> int | None:
    """``100px`` / ``50%`` → EMU；``auto`` / 空 → None。"""
    if not raw or raw == "auto":
        return None
    if raw.endswith("px"):
        return int(round(float(raw[:-2]) * _EMU_PER_PX))
    if raw.endswith("%"):
        return int(round(base_emu * float(raw[:-1]) / 100.0))
    return None


def _content_size(builder) -> tuple[int, int]:
    """当前节正文区宽/高（EMU）。"""
    section = builder.doc.sections[-1]
    width = int(section.page_width) - int(section.left_margin) - int(section.right_margin)
    height = int(section.page_height) - int(section.top_margin) - int(section.bottom_margin)
    return width, height


# ============================ DrawingML 样式 ===============================

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def _aqn(tag: str):
    return f"{{{_A_NS}}}{tag}"


def _find_sp_pr(run_el):
    """取 run 内最后一张内联图片的 pic:spPr（本次 add_picture 刚加入）。"""
    drawings = run_el.findall(qn("w:drawing"))
    if not drawings:
        return None, None
    drawing = drawings[-1]
    sp_pr = drawing.find(f".//{{{_PIC_NS}}}spPr")
    return sp_pr, drawing


def _set_picture_size(drawing, cx: int, cy: int) -> None:
    """同步 wp:extent 与 a:ext（add_picture 后二次缩放用）。"""
    extent = drawing.find(f"{{{_WP_NS}}}inline/{{{_WP_NS}}}extent")
    if extent is not None:
        extent.set("cx", str(cx))
        extent.set("cy", str(cy))
    a_ext = drawing.find(f".//{{{_A_NS}}}xfrm/{{{_A_NS}}}ext")
    if a_ext is not None:
        a_ext.set("cx", str(cx))
        a_ext.set("cy", str(cy))


def _apply_border(sp_pr) -> None:
    """1px #ddd 细边框（a:ln，CT_ShapeProperties 中位于 prstGeom 之后）。"""
    ln = OxmlElement("a:ln")
    ln.set("w", "12700")  # 1pt
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    solid = OxmlElement("a:solidFill")
    clr = OxmlElement("a:srgbClr")
    clr.set("val", "DDDDDD")
    solid.append(clr)
    ln.append(solid)
    prst = OxmlElement("a:prstDash")
    prst.set("val", "solid")
    ln.append(prst)
    sp_pr.append(ln)


def _apply_shadow(sp_pr) -> None:
    """外阴影：近似 CSS 0 2px 8px rgba(0,0,0,.15)。"""
    effects = OxmlElement("a:effectLst")
    shdw = OxmlElement("a:outerShdw")
    shdw.set("blurRad", "101600")   # 8pt
    shdw.set("dist", "25400")       # 2pt
    shdw.set("dir", "5400000")      # 90°（正下方）
    shdw.set("algn", "tl")
    shdw.set("rotWithShape", "0")
    clr = OxmlElement("a:srgbClr")
    clr.set("val", "000000")
    alpha = OxmlElement("a:alpha")
    alpha.set("val", "15000")       # 15%
    clr.append(alpha)
    shdw.append(clr)
    effects.append(shdw)
    sp_pr.append(effects)


def _apply_radius(sp_pr) -> None:
    """圆角：prstGeom rect → roundRect（8px 圆角近似，adj 按短边比例）。"""
    geom = sp_pr.find(f"{{{_A_NS}}}prstGeom")
    if geom is None:
        geom = OxmlElement("a:prstGeom")
        sp_pr.append(geom)
    geom.set("prst", "roundRect")
    av_lst = geom.find(f"{{{_A_NS}}}avLst")
    if av_lst is None:
        av_lst = OxmlElement("a:avLst")
        geom.append(av_lst)
    for gd in list(av_lst):
        av_lst.remove(gd)
    gd = OxmlElement("a:gd")
    gd.set("name", "adj")
    # adj = 圆角半径 / (短边 / 2) × 100000；8px ≈ 短边 200px 时约 8000
    gd.set("fmla", "val 8000")
    av_lst.append(gd)


def _style_picture(run_el, params: dict) -> None:
    sp_pr, drawing = _find_sp_pr(run_el)
    if sp_pr is None:
        return
    # 元素顺序：prstGeom → ln → effectLst，故先改圆角再加 ln/阴影
    if params["radius"]:
        _apply_radius(sp_pr)
    if params["border"]:
        _apply_border(sp_pr)
    if params["shadow"]:
        _apply_shadow(sp_pr)


# ============================ markdocx 装配 ================================

_installed = False


def _handle_styled_image(builder, paragraph, token, *,
                         bold=False, italic=False, strike=False, link_href=None):
    """渲染 image token：含 ``#`` 扩展参数时自定义渲染，否则回退原实现。"""
    src = token.attrGet("src") if hasattr(token, "attrGet") else None
    if not src and token.attrs:
        src = token.attrs.get("src", "")

    # 原始 alt（markdocx 口径：拼 image 子节点 text）
    alt_raw = ""
    if token.children:
        alt_raw = "".join(c.content for c in token.children if c.type == "text")
    elif hasattr(token, "attrGet"):
        alt_raw = token.attrGet("alt") or ""

    if "#" not in alt_raw:
        return builder._handle_image(paragraph, token)

    alt, params = parse_image_alt(alt_raw)

    if not src:
        run = paragraph.add_run(f"[Image: {alt}]")
        run.italic = True
        return

    image_path = src if os.path.isabs(src) else os.path.join(builder.base_dir, src)
    if not os.path.exists(image_path):
        run = paragraph.add_run(f"[Image not found: {src}]")
        run.italic = True
        run.font.color.rgb = RGBColor(0xCC, 0x00, 0x00)
        return

    content_w, content_h = _content_size(builder)
    width = _size_to_emu(params["width"], content_w)
    height = _size_to_emu(params["height"], content_h)
    # 宽高都未设置 → 沿用 markdocx 默认最大宽（保持旧行为）
    if width is None and height is None and not params["width"] \
            and not params["height"]:
        width = int(builder.image_max_width)

    run = paragraph.add_run()
    kwargs = {}
    if width is not None:
        kwargs["width"] = Emu(width)
    if height is not None:
        kwargs["height"] = Emu(height)
    run.add_picture(image_path, **kwargs)

    # auto/仅高：自然宽度可能超出正文区，等比缩回
    sp_pr, drawing = _find_sp_pr(run._element)
    if drawing is not None:
        extent = drawing.find(
            f"{{{_WP_NS}}}inline/{{{_WP_NS}}}extent")
        if extent is not None:
            cx, cy = int(extent.get("cx")), int(extent.get("cy"))
            if cx > content_w:
                ratio = content_w / cx
                _set_picture_size(drawing, content_w, int(cy * ratio))

    _style_picture(run._element, params)

    if params["align"]:
        paragraph.alignment = _ALIGN_MAP[params["align"]]

    if alt:
        cap_para = builder.doc.add_paragraph()
        cap_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_run = cap_para.add_run(alt)
        cap_run.font.size = Pt(9)
        cap_run.italic = True
        cap_run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def install() -> None:
    """装配 cherry 图片样式扩展（幂等）。

    - 解析侧：无独立 parser plugin（alt 扩展在 image token 的 children 里）；
    - 渲染侧：``DocxBuilder.register_inline`` 注册 ``image`` token handler，
      含 ``#`` 时解析参数并自行渲染尺寸/对齐/边框/阴影/圆角，否则回退
      markdocx 原实现。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.docx_builder import DocxBuilder

    DocxBuilder.register_inline("image", _handle_styled_image)
    _installed = True
