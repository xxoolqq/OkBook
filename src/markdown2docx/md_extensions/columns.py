# -*- coding: utf-8 -*-
"""规约F：子块与分栏 —— 原始文本行级扫描 + docx 表格渲染

语法（块级容器，标记跨行，TS 参考：ColaMD src/extensions/columns）::

    @box[#对齐]          子块开始（行首，0~3 空格缩进；box/对齐均可省）
        子块内容（文字 / 图片 / 任意 Markdown）
    内容 @               子块结束（@ 在行尾，不要求独占一行）

    @@cols 2             分栏开始（等宽 N 列）或 @@cols 1:2（比例两列）
      @box ... @         分栏内只允许配对子块与空白行
    @@                   分栏结束（独占一行）

与 TS 版 lexer.ts 逐口径对齐：

- 四条行级正则、CommonMark 代码围栏状态机（围栏内 @ 不识别）；
- ``\\@`` 转义；必须配对；禁止分栏嵌套分栏；分栏内子块间只允许空白行；
- 子块内部做「非空行最小公共前导空白」去除（tab=4 列）后再交 Markdown
  解析，故内部可整段缩进而不被当成代码块；
- 未配对 / 非法嵌套一律不识别，按普通 Markdown 文本处理。

docx 渲染（Word 无 CSS Grid，用表格等价实现）：

- 独立子块 → 1×1 表格（撑满正文区）；带框显示 #D8D8D8 边框+内边距，
  无框无边框；
- 分栏 → 1 行 N 列表格：等宽均分或按 A:B 比例，``w:tblCellSpacing``
  复刻 1em 列间距，单元格顶端对齐，行高自然由最高列决定；
- 子块内容由 markdocx 正常解析渲染（含全部行内扩展），再把生成的块
  元素移动进对应单元格；#left/#center/#right 作用到格内每个段落。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

# ============================ 词法（移植 lexer.ts） ========================

_RE_SUB_START = re.compile(r"^[ ]{0,3}@(box)?(#(left|center|right))?[ ]*$")
_RE_COLS_START = re.compile(r"^[ ]{0,3}@@cols[ ]+(\d+|\d+:\d+)[ ]*$")
_RE_COLS_END = re.compile(r"^[ ]{0,3}@@[ ]*$")
_RE_FENCE = re.compile(r"^[ ]{0,3}(`{3,}|~{3,})")
_RE_SUB_END = re.compile(r"[ ]{0,3}@[ ]*$")
_RE_SEP = re.compile(r"\r\n|\n|\r")


@dataclass
class _Line:
    text: str
    start: int
    end: int
    sep_len: int


def _split_lines(raw: str) -> list[_Line]:
    lines: list[_Line] = []
    last = 0
    for m in _RE_SEP.finditer(raw):
        lines.append(_Line(raw[last:m.start()], last, m.start(),
                           len(m.group(0))))
        last = m.end()
    if last < len(raw):
        lines.append(_Line(raw[last:], last, len(raw), 0))
    return lines


class FenceTracker:
    """CommonMark 口径代码围栏状态机（对齐 lexer.ts FenceTracker）。"""

    def __init__(self):
        self.char: str | None = None
        self.len = 0

    def skip_line(self, text: str) -> bool:
        m = _RE_FENCE.match(text)
        if not m:
            return self.char is not None
        marker = m.group(1)
        if self.char is None:
            info = text[m.end():]
            if marker[0] == "`" and "`" in info:
                return False
            self.char = marker[0]
            self.len = len(marker)
            return True
        rest = text[m.end():].strip()
        if rest == "" and marker[0] == self.char and len(marker) >= self.len:
            self.char = None
            self.len = 0
        return True


def _is_escaped(text: str, at_index: int) -> bool:
    return at_index > 0 and text[at_index - 1] == "\\"


def _match_sub_start(text: str):
    m = _RE_SUB_START.match(text)
    if not m:
        return None
    at = text.index("@")
    if _is_escaped(text, at):
        return None
    return {"boxed": m.group(1) == "box",
            "align": m.group(3) or "left"}


def _match_sub_end(text: str):
    m = _RE_SUB_END.search(text)
    if not m:
        return None
    at = m.start() + m.group(0).index("@")
    if _is_escaped(text, at):
        return None
    return at


def _match_cols_start(text: str):
    m = _RE_COLS_START.match(text)
    if not m:
        return None
    at = text.index("@")
    if _is_escaped(text, at):
        return None
    return m.group(1)


def _match_cols_end(text: str) -> bool:
    if not _RE_COLS_END.match(text):
        return False
    return not _is_escaped(text, text.index("@"))


def _dedent(inner: str) -> str:
    """去除非空行最小公共前导空白（空格=1 列，tab=4 列），换行统一 \\n。"""
    segs: list[tuple[str, str]] = []
    last = 0
    for m in _RE_SEP.finditer(inner):
        segs.append((inner[last:m.start()], m.group(0)))
        last = m.end()
    segs.append((inner[last:], ""))

    min_indent = None
    for text, _sep in segs:
        if text.strip() == "":
            continue
        n = 0
        for ch in text:
            if ch == " ":
                n += 1
            elif ch == "\t":
                n += 4
            else:
                break
        min_indent = n if min_indent is None else min(min_indent, n)

    if not min_indent:
        return inner

    out: list[str] = []
    for text, sep in segs:
        if text.strip() != "":
            remain = min_indent
            i = 0
            while remain > 0 and i < len(text):
                w = 4 if text[i] == "\t" else 1
                if remain < w:
                    break
                remain -= w
                i += 1
            out.append(text[i:])
        if sep:
            out.append("\n")
    return "".join(out)


@dataclass
class Sub:
    boxed: bool
    align: str
    inner: str


@dataclass
class Region:
    kind: str               # 'sub' | 'cols'
    start: int
    end: int
    sub: Sub | None = None
    spec: str = ""
    subs: list[Sub] = field(default_factory=list)


def _scan_sub(raw, lines, start_idx, head) -> tuple[Region, int] | None:
    fence = FenceTracker()
    for j in range(start_idx + 1, len(lines)):
        line = lines[j]
        if fence.skip_line(line.text):
            continue
        at = _match_sub_end(line.text)
        if at is None:
            continue
        start_line = lines[start_idx]
        inner_start = start_line.end + start_line.sep_len
        before_at = line.text[:at]
        tail = re.search(r"[ ]{0,3}$", before_at).group(0)
        inner_end = line.start + at - len(tail)
        inner = _dedent(raw[inner_start:inner_end])
        region = Region(
            kind="sub",
            start=start_line.start,
            end=line.end + line.sep_len,
            sub=Sub(head["boxed"], head["align"], inner),
        )
        return region, j + 1
    return None


def _scan_cols(raw, lines, start_idx, spec) -> tuple[Region, int] | None:
    subs: list[Sub] = []
    fence = FenceTracker()
    j = start_idx + 1
    while j < len(lines):
        line = lines[j]
        if fence.skip_line(line.text):
            j += 1
            continue
        if _match_cols_start(line.text):
            return None  # 嵌套分栏，整个作废
        if _match_cols_end(line.text):
            return Region(kind="cols", start=lines[start_idx].start,
                          end=line.end + line.sep_len, spec=spec,
                          subs=subs), j + 1
        head = _match_sub_start(line.text)
        if head:
            found = _scan_sub(raw, lines, j, head)
            if not found:
                return None
            subs.append(found[0].sub)
            j = found[1]
            continue
        if line.text.strip() != "":
            return None  # 子块之间只允许空白行
        j += 1
    return None


def scan_regions(raw: str) -> list[Region]:
    """扫描整篇原文，返回全部合法、互不重叠的区域（顺序出现）。"""
    lines = _split_lines(raw)
    regions: list[Region] = []
    fence = FenceTracker()
    i = 0
    while i < len(lines):
        line = lines[i]
        if fence.skip_line(line.text):
            i += 1
            continue
        spec = _match_cols_start(line.text)
        if spec:
            found = _scan_cols(raw, lines, i, spec)
            if found:
                regions.append(found[0])
                i = found[1]
            else:
                i += 1
            continue
        head = _match_sub_start(line.text)
        if head:
            found = _scan_sub(raw, lines, i, head)
            if found:
                regions.append(found[0])
                i = found[1]
            else:
                i += 1
            continue
        i += 1
    return regions


# ============================ token 流重组 ==================================

from markdown_it.token import Token  # noqa: E402

_SUB_OPEN = "sub_block_open"
_SUB_CLOSE = "sub_block_close"
_COLS_OPEN = "cols_open"
_COLS_CLOSE = "cols_close"


def _container_token(ttype: str, *, boxed=None, align=None, spec=None) -> Token:
    tok = Token(ttype, "div", 1 if ttype.endswith("_open") else -1)
    tok.block = True
    if boxed is not None:
        tok.attrSet("boxed", "1" if boxed else "0")
    if align is not None:
        tok.attrSet("align", align)
    if spec is not None:
        tok.attrSet("spec", spec)
    return tok


def parse_with_regions(text: str, md):
    """把整篇 Markdown 解析为 token 流，容器位置插入 sub_block/cols 标记。

    区域内部（dedent 后）用同一个 parser 独立解析，因此行内扩展
    （着重号/拼音/带圈序号/田字格）与图片等在子块内照常生效。
    """
    regions = scan_regions(text)
    if not regions:
        return md.parse(text)

    out: list[Token] = []

    def push_slice(src: str) -> None:
        if src.strip():
            out.extend(md.parse(src))

    pos = 0
    for region in regions:
        push_slice(text[pos:region.start])
        if region.kind == "sub":
            s = region.sub
            out.append(_container_token(_SUB_OPEN, boxed=s.boxed, align=s.align))
            push_slice(s.inner)
            out.append(_container_token(_SUB_CLOSE))
        else:
            out.append(_container_token(_COLS_OPEN, spec=region.spec))
            for s in region.subs:
                out.append(_container_token(_SUB_OPEN, boxed=s.boxed,
                                            align=s.align))
                push_slice(s.inner)
                out.append(_container_token(_SUB_CLOSE))
            out.append(_container_token(_COLS_CLOSE))
        pos = region.end
    push_slice(text[pos:])
    return out


# ============================ docx 表格渲染 =================================

from docx.shared import Emu  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402

_TWIPS_PER_EMU = 1 / 635
_ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT,
          "center": WD_ALIGN_PARAGRAPH.CENTER,
          "right": WD_ALIGN_PARAGRAPH.RIGHT}
_BORDER_COLOR = "D8D8D8"
_BORDER_SZ = "6"            # 0.75pt（CSS 1px/96dpi）
_CELL_SPACING_DXA = 120     # 6pt；相邻格合计 12pt = 1em 列间距
# 有框内边距：0.5em 上下 / 0.9em 左右（12pt 基准，twips）
_PAD_V = 120
_PAD_H = 216


def _content_width_dxa(builder) -> int:
    section = builder.doc.sections[-1]
    width = int(section.page_width) - int(section.left_margin) \
        - int(section.right_margin)
    return int(width * _TWIPS_PER_EMU)


def _set_tbl_pr(table, width_dxa, centered: bool, cell_spacing: bool) -> None:
    tbl_pr = table._tbl.tblPr
    # 总宽
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(width_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    # 对齐（分栏水平居中，对齐 CSS margin:auto）
    jc = OxmlElement("w:tblJc")
    jc.set(qn("w:val"), "center" if centered else "left")
    tbl_pr.append(jc)
    # 单元格间距（分栏列间距 1em）
    if cell_spacing:
        sp = OxmlElement("w:tblCellSpacing")
        sp.set(qn("w:w"), str(_CELL_SPACING_DXA))
        sp.set(qn("w:type"), "dxa")
        tbl_pr.append(sp)
    # 固定布局，列宽不被内容改写
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)


def _set_cell_borders(cell, boxed: bool) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    edge = "single" if boxed else "nil"
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), edge)
        if boxed:
            el.set(qn("w:sz"), _BORDER_SZ)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), _BORDER_COLOR)
        borders.append(el)
    tc_pr.append(borders)


def _set_cell_margins(cell, boxed: bool) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    v = str(_PAD_V) if boxed else "0"
    h = str(_PAD_H) if boxed else "0"
    for side, val in (("top", v), ("start", h), ("bottom", v),
                      ("end", h), ("left", h), ("right", h)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), val)
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tc_pr.append(mar)


def _set_cell_width(cell, width_dxa: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = OxmlElement("w:tcW")
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")
    tc_pr.append(tc_w)


def _set_grid_widths(table, widths_dxa: list[int]) -> None:
    grid = table._tbl.find(qn("w:tblGrid"))
    if grid is not None:
        table._tbl.remove(grid)
    grid = OxmlElement("w:tblGrid")
    for w in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(w))
        grid.append(col)
    # tblGrid 必须在 tblPr 之后、tr 之前
    table._tbl.insert(1, grid)


def _column_widths(spec: str, n: int, total_dxa: int) -> list[int]:
    """等宽均分或 A:B 比例；cellSpacing 占用 (n+1)*spacing 先扣除。"""
    usable = total_dxa - (n + 1) * _CELL_SPACING_DXA
    if ":" in spec and n == 2:
        a, b = (int(x) for x in spec.split(":"))
        w_a = int(usable * a / (a + b))
        return [w_a, usable - w_a]
    base = usable // n
    widths = [base] * n
    widths[-1] = usable - base * (n - 1)  # 余数归最后一列
    return widths


def _render_cell(builder, cell, sub: Sub | None, col_width_dxa: int,
                 inner_tokens: list[Token]) -> None:
    """把一段已解析的块 token 渲染进指定单元格，并设置边框/对齐。"""
    boxed = bool(sub and sub.boxed)
    align = (sub.align if sub else "left") or "left"

    _set_cell_borders(cell, boxed)
    _set_cell_margins(cell, boxed)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP

    tc = cell._tc
    initial_paras = tc.findall(qn("w:p"))

    # 让格内图片默认不超过单元格可用宽
    # 注意：lxml 每次导航产生临时代理，id() 不稳定，必须用元素引用列表
    # 做 == 身份比较（lxml 的 == 对应同一底层 C 节点），否则会把 body 里
    # 既有段落甚至表格自身误判为新增，造成表格自嵌套、全局内容错位。
    body = builder.doc.element.body
    before = list(body)
    saved_max = builder.image_max_width
    pad = (_PAD_H if boxed else 0) + _CELL_SPACING_DXA
    builder.image_max_width = Emu(max(1, int((col_width_dxa - pad * 2)
                                             / _TWIPS_PER_EMU)))
    try:
        builder._process_tokens(inner_tokens)
    finally:
        builder.image_max_width = saved_max

    new_els = [el for el in body if el not in before
               and el.tag in (qn("w:p"), qn("w:tbl"))]
    jc_val = _ALIGN.get(align, WD_ALIGN_PARAGRAPH.LEFT)
    for el in new_els:
        if el.tag == qn("w:p"):
            p_pr = el.find(qn("w:pPr"))
            if p_pr is None:
                p_pr = OxmlElement("w:pPr")
                el.insert(0, p_pr)
            jc = p_pr.find(qn("w:jc"))
            if jc is None:
                jc = OxmlElement("w:jc")
                p_pr.append(jc)
            jc.set(qn("w:val"),
                   {WD_ALIGN_PARAGRAPH.LEFT: "left",
                    WD_ALIGN_PARAGRAPH.CENTER: "center",
                    WD_ALIGN_PARAGRAPH.RIGHT: "right"}[jc_val])
        tc.append(el)  # lxml append：元素从 body 剪切到单元格

    if new_els:
        for p in initial_paras:  # 删掉单元格自带的空段落
            tc.remove(p)
    else:
        # 空子块：保留一个空段落并应用对齐
        for p in initial_paras:
            p_pr = p.find(qn("w:pPr"))
            if p_pr is None:
                p_pr = OxmlElement("w:pPr")
                p.insert(0, p_pr)
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), align)
            p_pr.append(jc)


def _handle_sub_block(builder, tokens, i) -> int:
    """独立子块：1×1 表格撑满正文区。返回 close 之后的下标。"""
    open_tok = tokens[i]
    boxed = open_tok.attrGet("boxed") == "1"
    align = open_tok.attrGet("align") or "left"
    j = i + 1
    depth = 1
    inner: list[Token] = []
    while j < len(tokens):
        if tokens[j].type == _SUB_OPEN:
            depth += 1
        elif tokens[j].type == _SUB_CLOSE:
            depth -= 1
            if depth == 0:
                break
        inner.append(tokens[j])
        j += 1
    close_idx = j if j < len(tokens) else len(tokens) - 1

    width = _content_width_dxa(builder)
    table = builder.doc.add_table(rows=1, cols=1)
    table.autofit = False
    _set_grid_widths(table, [width])
    _set_tbl_pr(table, width, centered=False, cell_spacing=False)
    _set_cell_width(table.cell(0, 0), width)
    _render_cell(builder, table.cell(0, 0), Sub(boxed, align, ""),
                 width, inner)
    return close_idx + 1


def _handle_cols(builder, tokens, i) -> int:
    """分栏：1 行 N 列表格，等宽或 A:B 比例。"""
    spec = tokens[i].attrGet("spec") or "2"
    j = i + 1
    cells_data: list[tuple[Sub, list[Token]]] = []
    cur_sub: Sub | None = None
    cur_tokens: list[Token] = []
    depth = 0
    close_idx = len(tokens) - 1
    while j < len(tokens):
        tt = tokens[j].type
        if tt == _COLS_CLOSE:
            close_idx = j
            break
        if tt == _SUB_OPEN:
            depth += 1
            cur_sub = Sub(tokens[j].attrGet("boxed") == "1",
                          tokens[j].attrGet("align") or "left", "")
            cur_tokens = []
        elif tt == _SUB_CLOSE:
            depth -= 1
            if depth == 0:
                cells_data.append((cur_sub, cur_tokens))
                cur_sub, cur_tokens = None, []
        elif depth > 0:
            cur_tokens.append(tokens[j])
        j += 1

    n_spec = 2 if ":" in spec else max(1, int(spec))
    n = len(cells_data) or n_spec
    total = min(54 * 12 * 20, _content_width_dxa(builder))  # 54em，不超正文区
    widths = _column_widths(spec, n, total)

    table = builder.doc.add_table(rows=1, cols=n)
    table.autofit = False
    _set_grid_widths(table, widths)
    _set_tbl_pr(table, total, centered=True, cell_spacing=True)
    for k in range(n):
        cell = table.cell(0, k)
        _set_cell_width(cell, widths[k])
        if k < len(cells_data):
            sub, inner = cells_data[k]
            _render_cell(builder, cell, sub, widths[k], inner)
        else:  # 声明列数多于实际子块：留空单元格
            _render_cell(builder, cell, None, widths[k], [])
    return close_idx + 1


# ============================ 装配 ==========================================

_installed = False


def _columns_preprocessor(text: str):
    """原始文本行级扫描：含 ``@`` 时重组为带容器标记的 token 流。

    返回 None 表示不接管（无 ``@`` 或由后续 preprocessor / 默认 md.parse 处理）。
    """
    if "@" not in text:
        return None
    from ..markdocx.md_parser import create_parser
    md = create_parser()  # 已含全部行内扩展（register_plugin 注册）
    return parse_with_regions(text, md)


def install() -> None:
    """装配子块/分栏能力（幂等）。

    - 解析侧：``register_preprocessor`` 挂载行级扫描器，含 ``@`` 时重组
      token 流插入 sub_block/cols 容器标记；
    - 渲染侧：``DocxBuilder.register_block`` 注册 sub_block_open / cols_open
      block handler，由统一 ``_process_tokens`` 分派。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_preprocessor
    from ..markdocx.docx_builder import DocxBuilder

    register_preprocessor(_columns_preprocessor)
    DocxBuilder.register_block("sub_block_open", _handle_sub_block)
    DocxBuilder.register_block("cols_open", _handle_cols)
    _installed = True

