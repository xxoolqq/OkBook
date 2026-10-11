# -*- coding: utf-8 -*-
"""规约A：字下着重号（点）—— markdown-it-py 插件 + docx 着重号渲染

语法::

    @.<内容>.@

成对 ``@.`` 开始、``.@`` 结束；内容渲染为汉字下方小圆点（高考着重号）。

与 TS 版（ColaMD src/extensions/emph-dot）行为对齐：

- 仅内联，支持段落内换行（内容可含 ``\\n``）；
- 行内代码 / 代码块内不解析：markdown-it 的反引号规则先把代码段整段
  消费为 ``code_inline`` token，扫描位置不会落入其中，天然满足；
- 转义 ``\\.`` ……准确说 ``\\@.`` 输出字面 ``@.``：markdown-it 的 escape
  规则把 ``\\@`` 消费为字面 ``@``，扫描位置跳过 ``@``，本规则不会命中；
- 内容不含 ``@``（等价 TS 正则 ``/@\\.([^@]+)\\.@/``），不嵌套；
- 内容中可夹 ``**加粗**`` 等行内节点（对应 TS 版第二遍跨节点配对）：
  本规则命中后对内容递归调用 ``md.inline.tokenize``，天然支持。

docx 渲染：Word 原生着重号 ``<w:em w:val="dot"/>``（run 属性，汉字下方小圆点）。
通过 ``DocxBuilder.register_inline_pair`` 注册 emph_dot_open/close 开闭对：
统一 ``_process_inline`` 循环在 open 处记录段落元素起点，区段内 inner token
正常渲染，close 时对起点之后新增的 run 统一补 ``w:em``。
"""

from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ._mdit_text import bounded_text_rule

_OPEN = "@."
_CLOSE = ".@"


# ============================ markdown-it 插件 ==============================

def _find_closer(src: str, start: int, end: int) -> int:
    """在 [start, end) 内找闭合 ``.@``，要求内容非空且不含 ``@``。

    与 TS 版 ``[^@]+`` 语义一致：遇到 ``@`` 即判定该 opener 不匹配。
    返回闭合点 ``.`` 的下标；找不到返回 -1。
    """
    pos = start
    while pos < end - 1:
        if src[pos] == "." and src[pos + 1] == "@":
            return pos if pos > start else -1
        if src[pos] == "@":
            return -1
        pos += 1
    return -1


def _emph_dot_rule(state, silent: bool) -> bool:
    """markdown-it 行内规则：``@.<内容>.@`` → emph_dot_open/close token 对。"""
    start = state.pos
    src = state.src
    if not src.startswith(_OPEN, start):
        return False
    closer = _find_closer(src, start + len(_OPEN), state.posMax)
    if closer < 0:
        return False
    if silent:
        return True

    state.pos = start + len(_OPEN)
    token = state.push("emph_dot_open", "span", 1)
    token.markup = _OPEN

    # 递归解析内部内容（支持 **加粗** 等行内节点、段落内换行 → softbreak）
    old_max = state.posMax
    state.posMax = closer
    state.md.inline.tokenize(state)
    state.posMax = old_max

    state.pos = closer + len(_CLOSE)
    token = state.push("emph_dot_close", "span", -1)
    token.markup = _CLOSE
    return True


def emph_dot_plugin(md) -> None:
    """注册字下着重号行内规则。escape 规则靠前，``\\@`` 会先被消费。"""
    md.inline.ruler.at("text", bounded_text_rule)
    md.inline.ruler.before("emphasis", "emph_dot", _emph_dot_rule)


# ============================ docx 着重号 ===================================

def _emphasize_r(r_el) -> None:
    """给 w:r 元素加 Word 原生着重号（点）；OMML 公式 run、绘图 run 跳过。"""
    if r_el.find(qn("m:oMath")) is not None:
        return
    if r_el.find(qn("w:drawing")) is not None:
        return  # 规约E 带圈序号椭圆等图形无文字，不加着重号
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r_el.insert(0, rPr)
    if rPr.find(qn("w:em")) is None:
        em = OxmlElement("w:em")
        em.set(qn("w:val"), "dot")
        rPr.append(em)


def _emphasize_element(el) -> None:
    """对段落新增子元素施加着重号。

    - w:r 直接加；w:hyperlink 递归其内部 w:r；
    - w:ruby（规约B 注音）只给 rubyBase 的汉字 run 加，上方拼音 rt 不加。
    """
    if el.tag == qn("w:r"):
        _emphasize_r(el)
    elif el.tag == qn("w:hyperlink"):
        for r_el in el.findall(qn("w:r")):
            _emphasize_r(r_el)
    elif el.tag == qn("w:ruby"):
        base = el.find(qn("w:rubyBase"))
        if base is not None:
            for r_el in base.findall(qn("w:r")):
                _emphasize_r(r_el)


# ============================ markdocx 装配 =================================

_installed = False


def _emph_dot_on_close(builder, paragraph, new_elements, data):
    """emph_dot 闭合回调：对区段内新增的 run 补 Word 着重号（点）。"""
    for el in new_elements:
        _emphasize_element(el)


def install() -> None:
    """把着重号能力装配进 markdocx 管线（幂等）。

    - 解析侧：``register_plugin`` 挂载 ``emph_dot_plugin``；
    - 渲染侧：``DocxBuilder.register_inline_pair`` 注册 emph_dot_open/close
      开闭对，on_close 对区段内新增的 run 统一补 ``w:em``。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(emph_dot_plugin)
    DocxBuilder.register_inline_pair(
        "emph_dot_open", "emph_dot_close", None, _emph_dot_on_close,
    )
    _installed = True
