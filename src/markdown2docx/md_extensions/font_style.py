# -*- coding: utf-8 -*-
"""规约H：字体大小 —— 块级容器 + 行内标记（TS 参考：ColaMD font-style）

两套语法共用一套 ``family/size/align`` 属性（空格分隔，字体名含空格用
引号，字号必须带 ``pt``）：

块级容器（对应 Word 段落/字符样式）::

    :::font{family=SimSun size=14pt align=justify}
    一个或多个完整段落、列表、引用、嵌套容器……
    :::

- 开始行整行匹配 ``:{3,}font\\s*{...}``（不允许前导缩进）；
- 结束行是**同冒号数**的纯 ``:::`` 行（0~3 空格前导也接受，对齐 TS
  stripTrailingEndMarker 的书写习惯）；支持嵌套（栈配对）；
- 代码围栏内的 ::: 不识别；未配对的开始标记回退为普通文本；
- 内容用 block.tokenize 递归解析，故列表/引用/代码块及全部行内扩展
  （着重号/拼音/带圈序号/田字格）照常生效。

行内标记（局部文字，优先级高于块级）::

    {= family=KaiTi size=12pt : 目标文本}

- ``{=`` 起始、``:`` 分隔属性与文本、``}`` 结束；属性非法整段不解析；
- ``\\{=`` 经 markdown-it escape 规则消费为字面量，本规则天然不命中；
- 文本区递归 inline.tokenize，可含 ``**加粗**`` 等行内节点与软换行；
- ``align`` 仅标记透传（对齐是段落属性，行内不产生效果，与 TS 一致）。

docx 渲染：

- 块级 → 容器内每个新段落按缺省补 ``w:jc``，每个文字 run 缺省补
  ``w:rFonts``（ascii/hAnsi/eastAsia/cs）与 ``w:sz``（半磅）；
- 行内 → 仅给区段内新 run 补字体/字号，不动段落对齐；
- 已显式设置的属性不覆盖（行内 fontSpan 与内层块因此优先）；
- 绘图 run、``w:txbxContent``（田字格/带圈文本框）、``m:oMath``
  公式内的 run 一律跳过。
"""

from __future__ import annotations

import re

from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from mdit_py_plugins.utils import is_code_block

from ..markdocx.styles import FONT_BODY, FONT_SIZE_BODY

from .columns import FenceTracker

# ============================ 属性解析（移植 lib.ts） ======================

# group1=key  group2=双引号值  group3=单引号值  group4=裸值
_RE_ATTRS = re.compile(r'(\w+)=(?:"([^"]*)"|\'([^\']*)\'|(\S+))')
_RE_SIZE = re.compile(r"^\d+(?:\.\d+)?pt$")
_ALIGNS = ("left", "center", "right", "justify")


def parse_font_attrs(text: str) -> dict | None:
    """解析 ``family=.. size=..pt align=..``；任一已知属性非法返回 None；
    无任何已知属性也返回 None（对齐 TS parseFontAttrs）。"""
    attrs: dict = {}
    hit = False
    for m in _RE_ATTRS.finditer(text):
        key = m.group(1)
        value = m.group(2) if m.group(2) is not None else (
            m.group(3) if m.group(3) is not None else (m.group(4) or ""))
        if key == "family":
            if not value or value.startswith("."):
                return None
            attrs["family"] = value
        elif key == "size":
            if not _RE_SIZE.match(value):
                return None
            attrs["size"] = value
        elif key == "align":
            if value not in _ALIGNS:
                return None
            attrs["align"] = value
        else:
            continue  # 未知属性：扩展预留，忽略
        hit = True
    return attrs if hit else None


def _merge_attrs(base: dict | None, overlay: dict | None) -> dict:
    """叠加两层属性，overlay 逐属性覆盖 base（子元素只覆盖设置的那一项）。"""
    merged = dict(base or {})
    merged.update(overlay or {})
    return merged


def _token_attrs(token) -> dict:
    """从 open token 取非空字体属性（缺省项不进栈，避免空串覆盖继承值）。"""
    return {key: val for key in ("family", "size", "align")
            if (val := token.attrGet(key))}


def _size_half_pt(size: str | None) -> int | None:
    if not size:
        return None
    return int(round(float(size[:-2]) * 2))


# ============================ 块级容器 ======================================

_RE_BLOCK_START = re.compile(r"^(:{3,})font[ \t]*\{([^}]*)\}[ \t]*$")
_RE_BLOCK_END = re.compile(r"^[ ]{0,3}(:{3,})[ \t]*$")

_BLOCK_OPEN = "font_block_open"
_BLOCK_CLOSE = "font_block_close"


def _line_text(state, line: int) -> str:
    return state.getLines(line, line + 1, 0, False)


def _find_block_end(state, start_line: int, end_line: int,
                    colons: int) -> int | None:
    """栈式配对：内层合法开始入栈，结束行须与栈顶冒号数精确相等。

    围栏（CommonMark 口径）内的行不识别。返回结束行行号，未找到 None。
    """
    fence = FenceTracker()
    stack = [colons]
    for line in range(start_line + 1, end_line):
        text = _line_text(state, line)
        if fence.skip_line(text):
            continue
        m_start = _RE_BLOCK_START.match(text)
        if m_start and parse_font_attrs(m_start.group(2)):
            stack.append(len(m_start.group(1)))
            continue
        m_end = _RE_BLOCK_END.match(text)
        if m_end and len(m_end.group(1)) == stack[-1]:
            stack.pop()
            if not stack:
                return line
    return None


def _font_block_rule(state, start_line: int, end_line: int,
                     silent: bool) -> bool:
    if is_code_block(state, start_line):
        return False
    text = _line_text(state, start_line)
    m = _RE_BLOCK_START.match(text)
    if not m:
        return False
    attrs = parse_font_attrs(m.group(2))
    if attrs is None:
        return False
    if silent:
        return True  # 声明可从此处开始（段落中断探测）

    colons = len(m.group(1))
    end_line_found = _find_block_end(state, start_line, end_line, colons)
    if end_line_found is None:
        return False  # 未闭合：回退普通文本（对齐 TS）

    old_parent = state.parentType
    old_line_max = state.lineMax
    state.parentType = "container"
    state.lineMax = end_line_found  # 阻止懒延续越过结束行

    token = state.push(_BLOCK_OPEN, "div", 1)
    token.block = True
    token.markup = m.group(1)
    token.map = [start_line, end_line_found]
    token.attrSet("family", attrs.get("family", ""))
    token.attrSet("size", attrs.get("size", ""))
    token.attrSet("align", attrs.get("align", ""))

    state.md.block.tokenize(state, start_line + 1, end_line_found)

    token = state.push(_BLOCK_CLOSE, "div", -1)
    token.block = True
    token.markup = ":" * colons

    state.parentType = old_parent
    state.lineMax = old_line_max
    state.line = end_line_found + 1
    return True


def font_block_plugin(md) -> None:
    md.block.ruler.before(
        "fence", "font_block", _font_block_rule,
        {"alt": ["paragraph", "reference", "blockquote", "list"]})


# ============================ 行内标记 ======================================

_RE_SPAN = re.compile(r"\{=\s*([^:]+?)\s*:\s*([^}]+)\}")
_SPAN_OPEN = "font_span_open"
_SPAN_CLOSE = "font_span_close"


def _font_span_rule(state, silent: bool) -> bool:
    start = state.pos
    src = state.src
    if not src.startswith("{=", start):
        return False
    m = _RE_SPAN.match(src, start, state.posMax)
    if not m:
        return False
    attrs = parse_font_attrs(m.group(1))
    if attrs is None:
        return False
    if silent:
        return True

    content_end = m.end() - 1  # 收尾 } 的位置
    token = state.push(_SPAN_OPEN, "span", 1)
    token.markup = "{="
    token.attrSet("family", attrs.get("family", ""))
    token.attrSet("size", attrs.get("size", ""))
    token.attrSet("align", attrs.get("align", ""))

    old_max = state.posMax
    state.pos = m.start(2)
    state.posMax = content_end
    state.md.inline.tokenize(state)
    state.posMax = old_max

    state.pos = m.end()
    close = state.push(_SPAN_CLOSE, "span", -1)
    close.markup = "}"
    return True


def font_span_plugin(md) -> None:
    # { 是内置 text 终止符，无需替换 text 规则；escape 规则先消费 \{
    md.inline.ruler.before("emphasis", "font_span", _font_span_rule)


# ============================ docx 属性施加 =================================

def _run_excluded(r_el, scope_el) -> bool:
    """田字格/带圈文本框（w:txbxContent）与 OMML 公式内的 run 不受外部字体影响。"""
    anc = r_el.getparent()
    while anc is not None and anc is not scope_el:
        if anc.tag == qn("w:txbxContent") or anc.tag == qn("m:oMath"):
            return True
        anc = anc.getparent()
    return False


# markdocx 的正文默认直接格式（列表前缀等会带这套）：视为“未显式排版”，
# 块/行内样式可以替换；特殊字体（代码 Consolas、拼音 Segoe UI）保留。
_BODY_SIZE_EMU = int(FONT_SIZE_BODY)
_SPECIAL_FONTS = {"Consolas", "Segoe UI"}


def _apply_run_font(r_el, attrs: dict, skip_size: bool = False) -> None:
    """给文字 run 施加点字体/字号。

    - 绘图 run、特殊字体 run（行内代码/拼音）跳过；
    - 无字体或正文默认字体（Times New Roman）→ 替换；其他显式字体保留；
    - 无字号或正文默认 12pt → 替换；``skip_size``（标题段落，字号来自
      Heading 样式，对齐 CSS UA heading 不继承 font-size）时不改字号。
    """
    if r_el.find(qn("w:drawing")) is not None:
        return
    r_pr = r_el.find(qn("w:rPr"))
    r_fonts = r_pr.find(qn("w:rFonts")) if r_pr is not None else None
    existing_name = r_fonts.get(qn("w:ascii")) if r_fonts is not None else None
    if existing_name in _SPECIAL_FONTS:
        return

    family = attrs.get("family")
    half_pt = _size_half_pt(attrs.get("size"))
    if not family and (half_pt is None or skip_size):
        return
    run = Run(r_el, None)
    if family and (existing_name is None or existing_name == FONT_BODY):
        run.font.name = family
        r_pr = r_el.find(qn("w:rPr"))
        r_fonts = r_pr.find(qn("w:rFonts")) if r_pr is not None else None
        if r_fonts is not None:
            r_fonts.set(qn("w:eastAsia"), family)
            r_fonts.set(qn("w:cs"), family)
    if half_pt is not None and not skip_size:
        existing_size = run.font.size
        if existing_size is None or int(existing_size) == _BODY_SIZE_EMU:
            run.font.size = Pt(half_pt / 2)


def _is_heading(p_el) -> bool:
    p_pr = p_el.find(qn("w:pPr"))
    if p_pr is None:
        return False
    p_style = p_pr.find(qn("w:pStyle"))
    if p_style is None:
        return False
    return (p_style.get(qn("w:val")) or "").lower().startswith("heading")


def _apply_block_element(el, attrs: dict) -> None:
    """对一个新产生的块元素（w:p / w:tbl 及其全部子块）施加块级字体属性。"""
    if el.tag == qn("w:p"):
        paragraphs = [el]
    elif el.tag == qn("w:tbl"):
        paragraphs = el.findall(f".//{qn('w:p')}")
    else:
        paragraphs = []
    align = attrs.get("align")
    for p_el in paragraphs:
        if align:
            p = Paragraph(p_el, None)
            if p.alignment is None:
                p.alignment = _wd_align(align)
        heading = _is_heading(p_el)
        for r_el in p_el.iter(qn("w:r")):
            if not _run_excluded(r_el, el):
                _apply_run_font(r_el, attrs, skip_size=heading)


def _wd_align(align: str):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    return {"left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}[align]


# ============================ markdocx 装配 =================================

_installed = False


def _font_span_on_open(builder, paragraph, open_token):
    """font_span_open：返回本层属性作为 pair_data。"""
    return _token_attrs(open_token)


def _font_span_on_close(builder, paragraph, new_elements, attrs):
    """font_span_close：对区段内新增 run 补字体/字号（不覆盖已显式设置项）。"""
    if not attrs:
        return
    for el in new_elements:
        if el.tag == qn("w:r"):
            _apply_run_font(el, attrs)
        elif el.tag == qn("w:hyperlink"):
            for r_el in el.findall(qn("w:r")):
                _apply_run_font(r_el, attrs)


def _font_block_on_open(builder, open_token):
    """font_block_open：返回本层属性作为 pair_data。"""
    return _token_attrs(open_token)


def _font_block_on_close(builder, new_body_elements, attrs):
    """font_block_close：对区段内新增块元素补字体/字号/对齐（不覆盖已显式设置项）。"""
    if not attrs:
        return
    for el in new_body_elements:
        if el.tag in (qn("w:p"), qn("w:tbl")):
            _apply_block_element(el, attrs)


def install() -> None:
    """装配字体样式能力（幂等）。

    - 解析侧：``register_plugin`` 挂载 font_block_plugin + font_span_plugin；
    - 渲染侧（行内）：``register_inline_pair`` 注册 font_span 开闭对，
      on_close 对区段内新增 run 补字体/字号；
    - 渲染侧（块级）：``register_block_pair`` 注册 font_block 开闭对，
      on_close 对区段内新增块元素补字体/字号/对齐。嵌套时靠
      ``_apply_run_font`` 的「不覆盖已显式设置项」语义自然叠加，等价
      于旧的合并栈口径。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(font_block_plugin)
    register_plugin(font_span_plugin)
    DocxBuilder.register_inline_pair(
        "font_span_open", "font_span_close",
        _font_span_on_open, _font_span_on_close,
    )
    DocxBuilder.register_block_pair(
        "font_block_open", "font_block_close",
        _font_block_on_open, _font_block_on_close,
    )
    _installed = True
