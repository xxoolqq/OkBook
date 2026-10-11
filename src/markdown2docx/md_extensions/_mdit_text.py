# -*- coding: utf-8 -*-
"""markdown-it-py 行内 text 规则的共享替换版。

两个原因需要替换内置 text 规则（规约A emph-dot / 规约B pinyin-ruby 共用）：

1. **posMax 有界**：markdown-it-py 4.0 的 text 规则用正则在整串上找终止符，
   越过 ``state.posMax``（JS 原版逐字符检查、不越界）。规约A 靠收窄
   posMax 递归解析 ``@.`` 内容时，``.@`` 的 ``.`` 会被越界吞进文本。
2. **汉字终止符**：内置终止符不含 CJK，text 规则会整段跳过汉字，
   规约B 的 ``汉字(拼音)`` 行内规则永远没有触发机会。把基本 CJK 区
   U+4E00-U+9FA5 加入终止符集即可（每个汉字处都会尝试规则链，性能可接受）。
"""

from __future__ import annotations

import re

from markdown_it.rules_inline.text import _terminator_char_regex

_CJK_RANGE = chr(0x4E00) + "-" + chr(0x9FA5)
_TERMINATOR_RE: re.Pattern | None = None


def _terminator_regex() -> re.Pattern:
    """在内置终止符集上追加 CJK 基本区（带缓存）。"""
    global _TERMINATOR_RE
    if _TERMINATOR_RE is None:
        base = _terminator_char_regex().pattern
        _TERMINATOR_RE = re.compile(base + "|[" + _CJK_RANGE + "]")
    return _TERMINATOR_RE


def bounded_text_rule(state, silent: bool) -> bool:
    """同内置 text 规则，但：终止符搜索限定 posMax；CJK 为终止符。"""
    pos = state.pos
    pos_max = state.posMax
    m = _terminator_regex().search(state.src, pos, pos_max)
    end = m.start() if m else pos_max
    if end == pos:
        return False
    if not silent:
        state.pending += state.src[pos:end]
    state.pos = end
    return True
