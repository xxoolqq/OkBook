# -*- coding: utf-8 -*-
"""规约B：ruby 上方汉字拼音 —— markdown-it-py 插件 + docx 注音渲染

语法::

    <汉字>(<数字声调拼音>)

紧贴汉字，拼音显示在汉字上方。示例::

    姑娘(xiuhua4)
    天气(tian1qi4)很好

与 TS 版（ColaMD src/extensions/pinyin-ruby）基本对齐；空格分隔为
按规约文档示例在 Python 端放宽（TS 正则字符集不含空格）：

- 括号内仅小写字母 + 数字声调（1/2/3/4），轻声不带数字；多音节可连写
  （``tian1qi4``）或以空格分隔（``tian1 qi4``）；
- 数字声调拼音 → 带 Unicode 调号拼音（等价 pinyin-pro 的 convert），
  多音节以空格分隔：``tian1qi4`` → ``tiān qì``；
- 含汉字或非法字符 → 不解析，原样保留；
- 代码块 / 行内代码内不解析（反引号规则先整段消费）；
- ``\\(`` ``\\[`` 转义：escape 规则先于本规则消费反斜杠转义，
  汉字与括号之间隔着 ``\\`` 时本规则不命中；
- 多音节拼音（n≥2）时，汉字基串只取紧贴括号的末尾 n 个字与音节
  1:1 对齐；单音节不裁剪（``姑娘(xiuhua4)`` 允许多字共占一个音节）。

docx 渲染：Word 原生拼音指南 ``<w:ruby><w:rt>拼音</w:rt><w:rubyBase>汉字
</w:rubyBase></w:ruby>``。

渲染层通过 ``DocxBuilder.register_inline`` 注册原子 handler，由统一
``_process_inline`` 循环按 token 顺序分发；emph_dot（规约A）以
``register_inline_pair`` 注册开闭对，其 on_close 回调对区段内新元素补着重号
（w:ruby 只补 rubyBase）。两者不再有包装链顺序约束。
"""

from __future__ import annotations

import re

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from ._mdit_text import bounded_text_rule

# CJK 用 chr() 构造：raw string 里的 一-龥 不会被 Python 解释，
# re 引擎本身也不支持该转义
_CJK_RE = re.compile("[" + chr(0x4E00) + "-" + chr(0x9FA5) + "]")
_PINYIN_OK_RE = re.compile(r"(?:[a-z]+[1-4]?)+")
# 定界内允许的字符：小写字母、数字声调、音节间空格（规约B2 示例
# 「三晋大地[san1 jin4 da4 di4]」）
_PINYIN_CHARS = set("abcdefghijklmnopqrstuvwxyz1234 ")


def _valid_pinyin(raw: str) -> bool:
    """定界内容校验：按空格分段，每段为一个或多个连写音节；拒绝空段。

    'tian1qi4' 合法；'san1 jin4 da4 di4' 合法（3 个分隔段）；
    'san1  jin4'（连续空格）、' san1'（前导空格）非法。
    """
    if not raw:
        return False
    return all(part and _PINYIN_OK_RE.fullmatch(part) is not None
               for part in raw.split(" "))


# ============================ 拼音引擎（纯 Python） ==========================
#
# 对齐 TS 版 pinyin.ts（pinyin-pro convert）：数字声调作为音节终止符
# 切分原始串，再逐音节把数字调号转成 Unicode 调号。

_TONE_MARKS = {
    "a": "āáǎà",
    "e": "ēéěè",
    "i": "īíǐì",
    "o": "ōóǒò",
    "u": "ūúǔù",
    "ü": "ǖǘǚǜ",
}


def split_syllables(raw: str) -> list[str]:
    """数字声调（1-4）或空格作为音节终止符切分；末尾无数字的字母串为轻声。

    'tian1qi4' → ['tian1', 'qi4']；'tian1qi' → ['tian1', 'qi']；
    'xiuhua4' → ['xiuhua4']；'san1 jin4 da4 di4' →
    ['san1', 'jin4', 'da4', 'di4']（空格分隔，多空格/首尾空格容错）。
    """
    syllables: list[str] = []
    current = ""
    for ch in raw:
        if ch == " ":
            if current:
                syllables.append(current)
                current = ""
            continue
        current += ch
        if ch in "1234":
            syllables.append(current)
            current = ""
    if current:
        syllables.append(current)
    return syllables


def _syllable_to_tone(syl: str) -> str:
    """单音节数字拼音 → 带调号：'tian1' → 'tiān'，'ma' → 'ma'（轻声）。

    标调位置遵循汉语拼音方案：a 优先；其次 o、e；iu 标 u、ui 标 i；
    i/u 同现标后者；v 作为 ü。
    """
    tone = 0
    if syl and syl[-1] in "1234":
        tone = int(syl[-1])
        syl = syl[:-1]
    s = syl.replace("v", "ü")
    if tone == 0:
        return s
    if "a" in s:
        target = "a"
    elif "o" in s:
        target = "o"
    elif "e" in s:
        target = "e"
    elif "iu" in s:
        target = "u"
    elif "ui" in s:
        target = "i"
    elif "i" in s and "u" in s:
        target = "u" if s.rfind("u") > s.rfind("i") else "i"
    elif "i" in s:
        target = "i"
    elif "u" in s:
        target = "u"
    elif "ü" in s:
        target = "ü"
    else:
        return s
    return s.replace(target, _TONE_MARKS[target][tone - 1], 1)


def convert_pinyin(raw: str) -> str:
    """'tian1qi4' → 'tiān qì'；空串返回空串。"""
    if not raw:
        return ""
    return " ".join(_syllable_to_tone(s) for s in split_syllables(raw))


def count_syllables(pinyin: str) -> int:
    """音节数，与 :func:`split_syllables` 的切分结果一致（含空格分隔）。"""
    return len(split_syllables(pinyin))


def trim_hanzi_to_syllables(hanzi: str, pinyin: str) -> str:
    """多音节时基串取末尾 n 个汉字；单音节不裁剪。"""
    n = count_syllables(pinyin)
    if n >= 2 and len(hanzi) > n:
        return hanzi[len(hanzi) - n:]
    return hanzi


# ============================ markdown-it 行内规则 ==========================

def make_annotation_rule(open_delim: str, close_delim: str, token_type: str):
    """构造注音行内规则：``汉字<open>拼音<close>`` → 原子 token。

    规约B（ruby 上方）用 ``(`` ``)``；规约B2（同行平级）用 ``[`` ``]``。
    两者识别口径完全一致（同一正则、同一基串裁剪），仅定界符与渲染不同。
    转义：汉字与定界符之间隔着 ``\\``（``\\(`` / ``\\[`` 已被 escape 规则
    消费）时定界符检查失败，不命中。
    """

    def _rule(state, silent: bool) -> bool:
        start = state.pos
        src = state.src
        pos_max = state.posMax
        if start >= pos_max or not _CJK_RE.fullmatch(src[start]):
            return False

        # 贪婪吃掉连续汉字（CJK 已是 text 规则终止符，start 必为汉字串首字）
        j = start + 1
        while j < pos_max and _CJK_RE.fullmatch(src[j]):
            j += 1

        # 必须紧跟开始定界符；若隔着 '\'（转义）或其他字符则不命中
        if j >= pos_max or src[j] != open_delim:
            return False

        # 扫描定界内容：仅允许小写字母与 1-4，直到结束定界符
        k = j + 1
        while k < pos_max and src[k] in _PINYIN_CHARS:
            k += 1
        if k >= pos_max or src[k] != close_delim or k == j + 1:
            return False

        raw = src[j + 1:k]
        if not _valid_pinyin(raw):
            return False

        if silent:
            return True

        hanzi_run = src[start:j]
        hanzi = trim_hanzi_to_syllables(hanzi_run, raw)

        # 被音节数裁掉的前导汉字保留为普通文本
        trimmed = len(hanzi_run) - len(hanzi)
        if trimmed > 0:
            state.pending += src[start:start + trimmed]
            state.pushPending()

        token = state.push(token_type, "", 0)
        token.attrSet("hanzi", hanzi)
        token.attrSet("pinyin", raw)
        token.content = f"{hanzi}{open_delim}{raw}{close_delim}"
        state.pos = k + 1
        return True

    return _rule


_pinyin_ruby_rule = make_annotation_rule("(", ")", "pinyin_ruby")


def pinyin_ruby_plugin(md) -> None:
    """注册 ruby 拼音行内规则（CJK 终止符由共享 bounded_text_rule 提供）。"""
    md.inline.ruler.at("text", bounded_text_rule)
    md.inline.ruler.before("emphasis", "pinyin_ruby", _pinyin_ruby_rule)


# ============================ docx 拼音指南（w:ruby） ========================

def _ruby_run(text: str, sz_half_pt: int, base: bool,
              bold=False, italic=False, strike=False):
    """构造 w:ruby 内的 w:r（rt 拼音或 rubyBase 汉字）。"""
    r_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:hint"), "eastAsia")
    rPr.append(rFonts)
    if bold:
        rPr.append(OxmlElement("w:b"))
    if italic:
        rPr.append(OxmlElement("w:i"))
    if strike:
        s_el = OxmlElement("w:strike")
        rPr.append(s_el)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(sz_half_pt))
    rPr.append(sz)
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), str(sz_half_pt))
    rPr.append(sz_cs)
    r_el.append(rPr)
    t_el = OxmlElement("w:t")
    t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    r_el.append(t_el)
    return r_el


def add_pinyin_ruby(paragraph, hanzi: str, raw_pinyin: str,
                    bold=False, italic=False, strike=False) -> None:
    """向段落追加一个 Word 拼音指南（w:ruby）元素。"""
    ruby_text = convert_pinyin(raw_pinyin)

    ruby = OxmlElement("w:ruby")

    ruby_pr = OxmlElement("w:rubyPr")
    for tag, val in (
        ("w:rubyAlign", "distributeSpace"),
        ("w:hps", "12"),          # 上方拼音 6pt
        ("w:hpsRaise", "24"),     # 抬升 12pt
        ("w:hpsBaseText", "24"),  # 基字 12pt（与正文一致）
        ("w:lid", "zh-CN"),
    ):
        el = OxmlElement(tag)
        el.set(qn("w:val"), val)
        ruby_pr.append(el)
    ruby.append(ruby_pr)

    rt_el = OxmlElement("w:rt")
    rt_el.append(_ruby_run(ruby_text, 12, base=False))
    ruby.append(rt_el)

    base_el = OxmlElement("w:rubyBase")
    base_el.append(_ruby_run(hanzi, 24, base=True, bold=bold,
                             italic=italic, strike=strike))
    ruby.append(base_el)

    paragraph._element.append(ruby)


# ============================ markdocx 装配 =================================

_installed = False


def _handle_pinyin_ruby(builder, paragraph, token, *,
                        bold=False, italic=False, strike=False, link_href=None):
    """渲染 pinyin_ruby 原子 token：直接产出 w:ruby 元素。"""
    add_pinyin_ruby(
        paragraph,
        token.attrGet("hanzi") or "",
        token.attrGet("pinyin") or "",
        bold=bold, italic=italic, strike=strike,
    )


def install() -> None:
    """把 ruby 拼音能力装配进 markdocx 管线（幂等）。

    - 解析侧：``register_plugin`` 挂载 pinyin_ruby_plugin；
    - 渲染侧：``DocxBuilder.register_inline`` 注册 pinyin_ruby 原子 handler，
      直接产出 w:ruby（携带当前 bold/italic/strike 状态）。统一 _process_inline
      循环按 token 顺序分发，不再需要包装链与装配顺序约束。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(pinyin_ruby_plugin)
    DocxBuilder.register_inline("pinyin_ruby", _handle_pinyin_ruby)
    _installed = True
