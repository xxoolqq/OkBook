# -*- coding: utf-8 -*-
"""规约C：通用上下标（化学式）—— markdown-it-py 插件 + docx 上下标渲染

语法::

    下标  _{内容}    渲染为 Word 下标（w:vertAlign subscript，如 H₂O 的 2）
    上标  ^{内容}    渲染为 Word 上标（w:vertAlign superscript，如 SO₄²⁻ 的 2-）

内容均为：非空、不含空白、不含花括号、不跨行的连续字符。

与 TS 版（ColaMD src/extensions/sub-sup）行为对齐：

- 下标必须做在 tokenizer 层：``_`` 是 CommonMark 强调定界符，
  ``Ba_{3}(PO_{4})_{2}`` 一句多个下标时 emphasis 会把可配对的 ``_`` 吞成
  em。解法同 TS micromark——注册一个同样以 ``_`` 为触发字符的行内规则
  （``before("emphasis")``），``_`` 后紧跟 ``{`` 时整体消费 ``_{...}``，
  emphasis 不再参与；不满足时回退，``_`` 仍按原生强调/字面处理，完全
  向后兼容。
- 上标 ``^`` 不是任何 markdown 定界符，且在内置 text 终止符集内
  （markdown_it.rules_inline.text._TerminatorChars 含 ``^``），行内规则
  在每个 ``^`` 处都有触发机会，无需抢跑。
- 非法形态不识别（回退普通文本，下标回退原生强调）：``_{}``、``_{a b}``、
  ``_{a``（未闭合/跨行）、``^{}``、``^{a b}``。
- 上标紧贴约束：``^`` 前一字符不能是空白或 ``{``（``}`` 与普通字符允许，
  覆盖 f(x)^{2}、SO_{4}^{2-}）；段首/行首不识别（前面没有可紧贴的内容）。
- 与带圈序号（规约E）的优先级：``字^{12}``（汉字+纯数字）由 circled_sup
  在 ``字`` 处原子消费，本规则只会在 ``^`` 处触发、只见剩余形态
  （``字^{2-}``、``x^{2}``），与 TS 的 remark 插件顺序约束等价且无需
  安装顺序保证。
- 行内代码 / 代码块内不解析（反引号规则先整段消费）；
- ``\\_`` / ``\\^`` 转义：escape 规则在本规则之前注册，先消费为字面字符。

docx 渲染：原子 token，run 设 ``run.font.subscript / superscript``
（``w:vertAlign``），继承当前粗体/斜体/删除线状态。
"""

from __future__ import annotations

import re

# 上标：^{内容}，内容非空、非空白、非花括号（JS \s ≈ Python str \s）
_SUP_RE = re.compile(r"\^\{([^{}\s]+)\}")

# 下标内容禁字符（TS micromark 口径：EOF/LF/CR/空格/Tab 终止、`{` 非法）
_SUB_BAD = (" ", "\t", "\n", "\r", "{")


# ============================ markdown-it 行内规则 ==========================

def _subscript_rule(state, silent: bool) -> bool:
    """``_{内容}`` → 原子 token ``subscript``（attrs: content）。

    只在 ``_`` 后紧跟 ``{`` 且内容合法时消费；否则返回 False 交给
    emphasis 按原生规则处理（回退口径与 TS micromark nok 路径一致）。
    """
    start = state.pos
    src = state.src
    pos_max = state.posMax
    if start >= pos_max or src[start] != "_":
        return False
    if start + 1 >= pos_max or src[start + 1] != "{":
        return False

    k = start + 2
    while k < pos_max:
        c = src[k]
        if c == "}":
            if k == start + 2:      # 空内容 _{}
                return False
            break
        if c in _SUB_BAD:           # 空白 / `{` / 跨行 → 整体回退
            return False
        k += 1
    else:
        return False                # 未闭合 _{a

    content = src[start + 2:k]
    if silent:
        return True

    token = state.push("subscript", "", 0)
    token.attrSet("content", content)
    token.content = src[start:k + 1]
    state.pos = k + 1
    return True


def _superscript_rule(state, silent: bool) -> bool:
    """``^{内容}`` → 原子 token ``superscript``（attrs: content）。

    紧贴约束：``^`` 前一字符不能是空白/``{``；段首（pos==0）不识别。
    行首由「前一字符为换行（空白）」覆盖。
    """
    start = state.pos
    src = state.src
    pos_max = state.posMax
    if start >= pos_max or src[start] != "^":
        return False
    if start == 0:
        return False                # 段首无可紧贴内容
    prev = src[start - 1]
    if prev.isspace() or prev == "{":
        return False

    m = _SUP_RE.match(src, start, pos_max)
    if m is None:
        return False

    content = m.group(1)
    if silent:
        return True

    token = state.push("superscript", "", 0)
    token.attrSet("content", content)
    token.content = m.group(0)
    state.pos = m.end()
    return True


def sub_sup_plugin(md) -> None:
    """注册通用上下标行内规则（escape 之后、emphasis 之前）。"""
    md.inline.ruler.before("emphasis", "subscript", _subscript_rule)
    md.inline.ruler.before("emphasis", "superscript", _superscript_rule)


# ============================ docx 上下标 ===================================

def add_subscript(paragraph, content: str,
                  bold=False, italic=False, strike=False) -> None:
    """向段落追加下标小字 run。"""
    run = paragraph.add_run(content)
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    if strike:
        run.font.strike = True
    run.font.subscript = True


def add_superscript(paragraph, content: str,
                    bold=False, italic=False, strike=False) -> None:
    """向段落追加右上角上标小字 run。"""
    run = paragraph.add_run(content)
    if bold:
        run.bold = True
    if italic:
        run.italic = True
    if strike:
        run.font.strike = True
    run.font.superscript = True


# ============================ 逆向输出（docx→md）============================

def to_subscript_text(content: str) -> str:
    """docx→md 逆向：把下标内容包成规约C 语法 ``_{内容}``。

    与正向解析规则（_subscript_rule）共用同一语法定义；内容是否满足
    约束（非空、无空白/花括号）由调用方负责，不满足时正向解析回退为
    字面文本。
    """
    return "_{" + content + "}"


def to_superscript_text(content: str) -> str:
    """docx→md 逆向：把上标内容包成规约C 语法 ``^{内容}``。"""
    return "^{" + content + "}"


# ============================ markdocx 装配 ================================

_installed = False


def _handle_subscript(builder, paragraph, token, *,
                      bold=False, italic=False, strike=False, link_href=None):
    """渲染 subscript 原子 token。"""
    add_subscript(
        paragraph,
        token.attrGet("content") or "",
        bold=bold, italic=italic, strike=strike,
    )


def _handle_superscript(builder, paragraph, token, *,
                        bold=False, italic=False, strike=False, link_href=None):
    """渲染 superscript 原子 token。"""
    add_superscript(
        paragraph,
        token.attrGet("content") or "",
        bold=bold, italic=italic, strike=strike,
    )


def install() -> None:
    """装配通用上下标（幂等）。

    - 解析侧：``register_plugin`` 挂载 sub_sup_plugin；
    - 渲染侧：``DocxBuilder.register_inline`` 注册 subscript / superscript
      原子 handler（携带当前 bold/italic/strike 状态）。
    """
    global _installed
    if _installed:
        return

    from ..markdocx.md_parser import register_plugin
    from ..markdocx.docx_builder import DocxBuilder

    register_plugin(sub_sup_plugin)
    DocxBuilder.register_inline("subscript", _handle_subscript)
    DocxBuilder.register_inline("superscript", _handle_superscript)
    _installed = True
