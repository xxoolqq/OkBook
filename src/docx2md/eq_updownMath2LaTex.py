# -*- coding: utf-8 -*-
"""eq_updownMath2LaTex.py — Word EQ 域 + 上标/下标格式公式转 LaTeX 并写回

合并了两类"非 OMML、非图片、非 OLE"的公式识别：

1. **EQ 域公式**：Word EQ 字段（``w:fldChar`` begin/separate/end 界定，
   指令存于一个或多个 ``w:instrText``），形如 ``EQ \\f(1,2)``、
   ``EQ \\r(3)``、``EQ \\b\\lc\\(\\rc\\)(\\a\\vs4\\al\\co1(\\f(2,3)))``。
   支持的开关：
   - ``\\f(分子,分母)``       分数 → ``\\frac{分子}{分母}``
   - ``\\r(被开方数)`` / ``\\r(根次,被开方数)``  根号 → ``\\sqrt`` / ``\\sqrt[n]``
   - ``\\b\\lc\\(\\rc\\)(x)`` 自适应括号 → ``\\left( x \\right)``
   - ``\\a\\al\\co1(行1,行2)`` 数组（多行单列）→ ``array``；单元素直接输出
   - ``\\o\\al(上,下)``       叠印（上下标叠加）→ ``^{上}_{下}``
   - ``\\s\\upN(x)`` / ``\\s\\doN(x)``  上移/下移 → ``^{x}`` / ``_{x}``
   - ``\\i(下,上,被积)``      积分（\\su 求和、\\pr 乘积）

2. **上标/下标格式公式**：普通文本 Run 通过 ``w:vertAlign``
   （superscript / subscript）排版的公式，例如 ``a``+下标``n``、
   ``q``+上标``7``、连续上标 ``n`` ``－`` ``1`` 组成 ``q^{n-1}``。

处理顺序：**先 EQ 域，后上/下标**。因为 EQ 域结果 Run 也带上下标格式，
先整段替换字段，可避免被上下标识别误切；已转为 ``$...$`` 的 Run 作为
上下标区间边界不重复包裹。最后把背靠背的纯公式 Run 合并
（``$A$$B$`` → ``$AB$``），使指数等正确附着。

指令/文本中的 Symbol 字体私有区字符（``\\uf028`` 等）与全角字符会还原为
半角/标准数学符号。

依赖库
=====
- ``python-docx``：加载/保存 docx
- ``lxml``：底层 XML 元素操作

::

    pip install python-docx lxml

:author: OkBook
:date: 2026-09-08
"""

from __future__ import annotations

import copy
import re
import sys
from pathlib import Path
from typing import Any, Union

from lxml import etree
from docx import Document

# ============================ XML 命名空间 ============================
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _q(tag: str) -> str:
    """构造 w: 命名空间限定标签。"""
    return f"{{{W}}}{tag}"


# ============================ 字符映射 ============================
# CJK 汉字
_CJK_IDEOGRAPH = re.compile(r"[\u4e00-\u9fff]")
# 中文标点（出现即视为中文文本，作为上下标公式区间边界）
_CHINESE_PUNCT = set("，。、；：？！…—【】《》“”‘’「」（）")

# Symbol 字体私有区（U+F020–U+F0FF）→ 标准字符/LaTeX
_SYMBOL_MAP: dict[int, str] = {
    0xF028: "(", 0xF029: ")", 0xF02B: "+", 0xF02D: "-", 0xF02F: "/",
    0xF03C: "<", 0xF03D: "=", 0xF03E: ">",
    0xF05B: "[", 0xF05D: "]", 0xF07B: r"\{", 0xF07D: r"\}",
    0xF0B4: r"\perp ", 0xF0B1: r"\pm ", 0xF0B7: r"\cdot ",
    0xF0B6: r"\partial ", 0xF0D2: r"\ge ", 0xF0A3: r"\le ",
    0xF020: " ", 0xF02C: ",", 0xF03A: ":", 0xF03B: ";", 0xF021: "!",
    0xF025: "%", 0xF026: "&", 0xF02A: "*", 0xF02E: ".",
    # 小写希腊字母（Symbol 编码：a=α b=β c=χ d=δ …）
    0xF061: r"\alpha ", 0xF062: r"\beta ", 0xF063: r"\chi ",
    0xF064: r"\delta ", 0xF065: r"\epsilon ", 0xF066: r"\phi ",
    0xF067: r"\gamma ", 0xF068: r"\eta ", 0xF069: r"\iota ",
    0xF06A: r"\kappa ", 0xF06B: r"\vartheta ", 0xF06C: r"\lambda ",
    0xF06D: r"\mu ", 0xF06E: r"\nu ", 0xF06F: r"\omega ",
    0xF070: r"\pi ", 0xF071: r"\varpi ", 0xF072: r"\rho ",
    0xF073: r"\sigma ", 0xF074: r"\tau ", 0xF075: r"\upsilon ",
    0xF078: r"\xi ", 0xF079: r"\psi ", 0xF07A: r"\zeta ",
    # 大写希腊字母（A=Α B=Β G=Γ D=Δ …）
    0xF041: r"\Alpha ", 0xF042: r"\Beta ", 0xF043: r"\Chi ",
    0xF044: r"\Delta ", 0xF045: r"\Epsilon ", 0xF046: r"\Phi ",
    0xF047: r"\Gamma ", 0xF048: r"\Eta ", 0xF04C: r"\Lambda ",
    0xF04D: r"\Mu ", 0xF04E: r"\Nu ", 0xF04F: r"\Omega ",
    0xF050: r"\Pi ", 0xF052: r"\Rho ", 0xF053: r"\Sigma ",
    0xF054: r"\Tau ", 0xF058: r"\Xi ", 0xF059: r"\Psi ", 0xF05A: r"\Zeta ",
}
# 数字 0-9 在 Symbol 字体中位置与 ASCII 一致
for _i in range(10):
    _SYMBOL_MAP[0xF030 + _i] = str(_i)

# Unicode 数学符号 → LaTeX（全角 ASCII 由 _map_char 按码位统一还原）
_MATH_SYMBOL_MAP = {
    "×": r"\times ", "·": r"\cdot ", "÷": r"\div ",
    "≤": r"\le ", "≥": r"\ge ", "≠": r"\ne ", "≈": r"\approx ",
    "±": r"\pm ", "∞": r"\infty ", "∈": r"\in ",
    "√": r"\surd ",
    "π": r"\pi ", "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ",
    "δ": r"\delta ", "θ": r"\theta ",
    "Δ": r"\Delta ", "∑": r"\sum ",
}


def _map_char(ch: str) -> str:
    """单个字符映射：Symbol 私有区 / 全角字符 / Unicode 数学符号。"""
    code = ord(ch)
    if code in _SYMBOL_MAP:
        return _SYMBOL_MAP[code]
    if ch in _MATH_SYMBOL_MAP:
        return _MATH_SYMBOL_MAP[ch]
    if ch == "\u3000":  # 全角空格
        return " "
    if "\uff01" <= ch <= "\uff5e":  # 全角 ASCII → 半角（｛ → { 等）
        ch = chr(code - 0xFEE0)
    # 文档文本中的字面花括号在数学模式里是不可见的分组符，
    # 需转义为可见的 \{ \}（代码生成的分组花括号不经过本函数，不受影响）
    if ch == "{":
        return r"\{"
    if ch == "}":
        return r"\}"
    return ch


def _map_math_text(text: str) -> str:
    """把一段数学文本逐字符映射为 LaTeX 写法。"""
    return "".join(_map_char(ch) for ch in text)


# ============================ EQ 指令解析器 ============================
class _EQParser:
    """EQ 域指令递归下降解析器。

    输入为 ``(字符, 上下标类型)`` 列表；上下标类型为
    ``superscript`` / ``subscript`` / ``None``。
    """

    def __init__(self, chars: list[tuple[str, Union[str, None]]]):
        self.chars = chars
        self.pos = 0

    # ---------- 基础工具 ----------
    def _peek(self, offset: int = 0) -> tuple[Union[str, None], Union[str, None]]:
        i = self.pos + offset
        if i < len(self.chars):
            return self.chars[i]
        return None, None

    def _skip_spaces(self) -> None:
        while self.pos < len(self.chars) and self.chars[self.pos][0] in " \u00a0":
            self.pos += 1

    def parse(self) -> str:
        """解析整条指令（跳过开头的 ``EQ``）。"""
        self._skip_spaces()
        word = self._read_word()
        if word.lower() != "eq":
            # 容错：不以 EQ 开头时退回，当作普通内容
            if word:
                self.pos = 0
        return self._parse_elements()

    def _read_word(self) -> str:
        """读取连续字母/数字序列（开关名），返回原字符串。"""
        start = self.pos
        while self.pos < len(self.chars):
            c = self.chars[self.pos][0]
            if c is not None and (c.isalpha() or c.isdigit()):
                self.pos += 1
            else:
                break
        return "".join(c for c, _ in self.chars[start:self.pos])

    # ---------- 元素序列 ----------
    def _parse_elements(self) -> str:
        """解析元素序列，遇参数组边界 ``)`` 或参数分隔 ``,`` 停止（不消费）。

        普通字符累积为文本（含上下标转换），``\\开关`` 递归解析；
        文本括号（Symbol 字体括号映射而来）按配对深度跟踪，输出
        ``\\left( ... \\right)``，不会误判为参数组结束。
        """
        out: list[str] = []
        normal = ""
        normal_va: Union[str, None] = None
        paren_depth = 0  # 文本括号配对深度（开关参数组括号不经过本函数）

        def flush() -> None:
            nonlocal normal, normal_va
            if normal:
                out.append(self._wrap_script(normal, normal_va))
                normal = ""
                normal_va = None

        while True:
            self._skip_spaces()
            c, va = self._peek()
            if c is None:
                break
            if c == ")" and paren_depth == 0:
                break  # 参数组结束（由 _parse_paren_group 消费）
            if c == "," and paren_depth == 0:
                break  # 参数分隔（由 _parse_paren_group 消费）
            if c == "(":
                # 文本括号（Symbol 字体括号映射而来）
                flush()
                self.pos += 1
                paren_depth += 1
                out.append(r"\left(")
                continue
            if c == ")" and paren_depth > 0:
                flush()
                self.pos += 1
                paren_depth -= 1
                out.append(r"\right)")
                continue
            if c == "\\":
                flush()
                self.pos += 1  # 消费 '\'
                out.append(self._parse_switch())
                continue
            # 普通字符：映射后累积，按上下标属性分组
            mapped = _map_char(c)
            if va == normal_va or (va is None and normal_va is None):
                normal += mapped
            else:
                flush()
                normal = mapped
                normal_va = va
            self.pos += 1
        flush()
        return "".join(out)

    @staticmethod
    def _wrap_script(text: str, va: Union[str, None]) -> str:
        """把带上下标属性的文本包成 ``^{...}`` / ``_{...}``。"""
        if va == "superscript":
            return "^{" + text + "}"
        if va == "subscript":
            return "_{" + text + "}"
        return text

    # ---------- 开关 ----------
    def _parse_switch(self) -> str:
        """已消费 ``\\``，读取开关名、修饰链及参数组并生成 LaTeX。"""
        name = self._read_word().lower()

        # 消费修饰链：\lc\(  \rc\)  \bc\|  \al  \ac  \vs4  \co1  \up3 …
        mods: dict[str, Any] = {}
        while True:
            self._skip_spaces()
            c, _ = self._peek()
            if c != "\\":
                break
            c2, _ = self._peek(1)
            if c2 is None or not (c2.isalpha() or c2.isdigit()):
                break  # 形如 '\(' 的分隔符定义在下面处理
            self.pos += 1  # 消费 '\' 与修饰名
            sub = self._read_word().lower()
            # 修饰可能紧跟 '\X' 单字符定义（\lc\(  \rc\)  \bc\|  \fc\c）
            literal = None
            self._skip_spaces()
            c3, _ = self._peek()
            if c3 == "\\" and self._peek(1)[0] is not None \
                    and not self._peek(1)[0].isalpha():
                self.pos += 1  # 消费 '\'
                ch, _ = self.chars[self.pos]
                self.pos += 1
                literal = _map_char(ch)
            mods[sub.rstrip("0123456789")] = literal if literal is not None else True
            mods[sub] = literal if literal is not None else True

        # 参数组
        self._skip_spaces()
        args: list[str] = []
        c, _ = self._peek()
        if c == "(":
            args = self._parse_paren_group()

        return self._emit_switch(name, mods, args)

    def _parse_paren_group(self) -> list[str]:
        """消费 ``( ... )`` 并按逗号切分为参数列表（参数已是 LaTeX）。

        ``_parse_elements`` 遇参数分隔 ``,`` 或组结束 ``)`` 停止（不消费），
        由本函数消费分隔符；空参数（如 ``\\r(,x)`` 的根次）得到空串。
        """
        self.pos += 1  # 消费 '('
        args: list[str] = []
        while True:
            args.append(self._parse_elements())
            c, _ = self._peek()
            if c == ",":
                self.pos += 1  # 消费分隔符，继续下一参数
                continue
            if c == ")":
                self.pos += 1  # 消费组结束
                break
            break  # 异常情况（未闭合等），终止避免死循环
        return args

    def _emit_switch(
        self, name: str, mods: dict[str, Any], args: list[str]
    ) -> str:
        """根据开关名与参数生成 LaTeX。"""
        if name == "f":
            if len(args) >= 2:
                return r"\frac{" + args[0] + "}{" + args[1] + "}"
            return "".join(args)

        if name == "r":
            if len(args) >= 2 and args[0].strip():
                return r"\sqrt[" + args[0] + "]{" + args[1] + "}"
            if args:
                return r"\sqrt{" + args[-1] + "}"
            return ""

        if name == "b":
            content = args[0] if args else ""
            lc = mods.get("lc") or mods.get("bc") or "("
            rc = mods.get("rc") or mods.get("bc") or ")"
            return self._delim(lc, left=True) + content + self._delim(rc, left=False)

        if name == "a":
            # 数组：单元素直接输出，多元素单列 array
            if len(args) <= 1:
                return args[0] if args else ""
            return (r"\begin{array}{c} " + r" \\ ".join(args)
                    + r" \end{array}")

        if name == "o":
            # 叠印：参数中的上下标已在元素解析时转为 ^{}/_{}
            return "".join(args)

        if name == "s":
            content = args[0] if args else ""
            if mods.get("do"):
                return "_{" + content + "}"
            return "^{" + content + "}"  # \up 或缺省按上标

        if name == "i":
            # 积分：\i(下限,上限,被积) ；\su 求和、\pr 乘积
            op = r"\sum " if mods.get("su") else (
                r"\prod " if mods.get("pr") else r"\int ")
            lo = args[0] if len(args) >= 1 else ""
            hi = args[1] if len(args) >= 2 else ""
            body = args[2] if len(args) >= 3 else ""
            s = op
            if lo.strip():
                s += "_{" + lo + "}"
            if hi.strip():
                s += "^{" + hi + "}"
            return s + body

        if name == "x":
            # 边框开关：忽略框线，输出内容
            return "".join(args)

        # 未知开关：降级为参数拼接
        return "".join(args)

    @staticmethod
    def _delim(ch: str, left: bool) -> str:
        """括号字符 → ``\\left`` / ``\\right`` 分隔符。"""
        mapping = {
            "(": r"\left(" if left else r"\right)",
            ")": r"\left(" if left else r"\right)",
            "[": r"\left[" if left else r"\right]",
            "]": r"\left[" if left else r"\right]",
            "|": r"\left|" if left else r"\right|",
            "{": r"\left\{" if left else r"\right\}",
            "}": r"\left\{" if left else r"\right\}",
        }
        if ch in mapping:
            return mapping[ch]
        return r"\left(" if left else r"\right)"


def eq_instruction_to_latex(instruction: str) -> str:
    """把完整 EQ 域指令字符串（无上下标信息）转为 LaTeX。

    :param instruction: 如 ``r"EQ \\f(1,2)"``
    :return: LaTeX 公式文本（不含 ``$``）
    """
    chars = [(ch, None) for ch in instruction]
    return _EQParser(chars).parse()


def eq_fragments_to_latex(
    fragments: list[tuple[str, Union[str, None]]]
) -> str:
    """把带上下标属性的 EQ 指令片段转为 LaTeX。

    :param fragments: ``(片段文本, vertAlign)`` 列表
    :return: LaTeX 公式文本（不含 ``$``）
    """
    chars: list[tuple[str, Union[str, None]]] = []
    for text, va in fragments:
        for ch in text:
            chars.append((ch, va))
    return _EQParser(chars).parse()


# ============================ 文档遍历工具 ============================
def _iter_paragraphs(doc: Any):
    """遍历文档正文与表格单元格内的所有段落元素。"""
    for para in doc.paragraphs:
        yield para._element
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    yield para._element


def _make_text_run(new_text: str, template_run: Any = None,
                   copy_rpr: bool = False) -> Any:
    """构造一条 ``w:r`` 文本 Run。

    :param new_text: 文本内容
    :param template_run: 参考 Run（copy_rpr 为 True 时复制其 rPr）
    :param copy_rpr: 是否复制参考 Run 的字符格式
    """
    new_r = etree.Element(_q("r"))
    if copy_rpr and template_run is not None:
        rpr = template_run.find(_q("rPr"))
        if rpr is not None:
            new_r.append(copy.deepcopy(rpr))
    new_t = etree.SubElement(new_r, _q("t"))
    new_t.set(XML_SPACE, "preserve")
    new_t.text = new_text
    return new_r


# ============================ EQ 域转换器 ============================
class EqFormulaConverter:
    """Word EQ 域公式转 LaTeX 转换器。"""

    @staticmethod
    def _fld_char_type(run_elem: Any) -> Union[str, None]:
        """获取 Run 中 ``w:fldChar`` 的类型（begin/separate/end）。"""
        fc = run_elem.find(_q("fldChar"))
        if fc is None:
            return None
        return fc.get(_q("fldCharType"))

    @staticmethod
    def _run_vert_align(run_elem: Any) -> Union[str, None]:
        """获取 Run 的上下标格式。"""
        rpr = run_elem.find(_q("rPr"))
        if rpr is None:
            return None
        va = rpr.find(_q("vertAlign"))
        return va.get(_q("val")) if va is not None else None

    def process_document(self, doc: Any) -> int:
        """在已打开的 ``Document`` 上就地转换所有 EQ 域。

        :param doc: ``docx.Document`` 实例（会被就地修改）
        :return: 成功转换的 EQ 域数量
        """
        total = 0
        for para_elem in _iter_paragraphs(doc):
            total += self._process_paragraph(para_elem)
        return total

    def _process_paragraph(self, para_elem: Any) -> int:
        """扫描段落中的 EQ 域（begin→end）并替换为 ``$...$`` 文本。

        :param para_elem: ``w:p`` 的 lxml 元素
        :return: 转换的域数量
        """
        count = 0
        children = list(para_elem)
        i = 0
        n = len(children)
        while i < n:
            child = children[i]
            if child.tag != _q("r") or self._fld_char_type(child) != "begin":
                i += 1
                continue

            # 收集域范围 [i, j]（字段 begin/end 配对，支持嵌套计数）
            depth = 1
            j = i + 1
            separate_at = None
            while j < n and depth > 0:
                cj = children[j]
                if cj.tag == _q("r"):
                    ftype = self._fld_char_type(cj)
                    if ftype == "begin":
                        depth += 1
                    elif ftype == "separate" and depth == 1:
                        separate_at = j
                    elif ftype == "end":
                        depth -= 1
                        if depth == 0:
                            break
                j += 1
            if depth != 0:
                break  # 域未闭合，放弃

            # 指令片段：begin 之后到 separate（无 separate 则到 end）之前
            instr_end = separate_at if separate_at is not None else j
            fragments: list[tuple[str, Union[str, None]]] = []
            for k in range(i + 1, instr_end):
                ck = children[k]
                if ck.tag != _q("r"):
                    continue
                for it in ck.iter(_q("instrText")):
                    if it.text:
                        fragments.append((it.text, self._run_vert_align(ck)))

            latex = ""
            if fragments:
                try:
                    latex = eq_fragments_to_latex(fragments).strip()
                except Exception as e:
                    print(f"  ! EQ 域解析失败: {type(e).__name__}: {e}")
                    latex = ""

            if latex:
                field_runs = children[i:j + 1]
                first_run = field_runs[0]
                insert_idx = list(para_elem).index(first_run)
                # 不复制 rPr——域指令 Run 常含 vertAlign，复制会污染公式
                para_elem.insert(insert_idx,
                                 _make_text_run(f"${latex}$"))
                for r in field_runs:
                    para_elem.remove(r)
                count += 1

            i = j + 1
        return count


# ============================ 上标/下标格式转换器 ============================
class UpDownFormulaConverter:
    """Word 上标/下标格式公式转 LaTeX 转换器。"""

    @staticmethod
    def _run_text(run_elem: Any) -> str:
        """提取 ``w:r`` 中所有 ``w:t`` 的文本。"""
        return "".join((t.text or "") for t in run_elem.iter(_q("t")))

    @staticmethod
    def _vert_align(run_elem: Any) -> Union[str, None]:
        """获取 Run 的上下标格式：``superscript`` / ``subscript`` / ``None``。"""
        rpr = run_elem.find(_q("rPr"))
        if rpr is None:
            return None
        va = rpr.find(_q("vertAlign"))
        if va is None:
            return None
        return va.get(_q("val"))

    @staticmethod
    def _is_boundary_run(run_elem: Any) -> bool:
        """检测 Run 是否为图片/OLE 对象（由其他转换器处理，作为区间边界）。"""
        for ch in run_elem:
            if ch.tag in (_q("drawing"), _q("pict"), _q("object")):
                return True
        return False

    @staticmethod
    def _is_chinese_text(text: str) -> bool:
        """判断文本是否含 CJK 汉字或中文标点（作为公式区间边界）。"""
        if _CJK_IDEOGRAPH.search(text):
            return True
        return any(ch in _CHINESE_PUNCT for ch in text)

    def process_document(self, doc: Any) -> int:
        """在已打开的 ``Document`` 上就地转换所有上下标公式。

        :param doc: ``docx.Document`` 实例（会被就地修改）
        :return: 成功转换的公式数量
        """
        total = 0
        for para_elem in _iter_paragraphs(doc):
            total += self._process_paragraph(para_elem)
        return total

    def _process_paragraph(self, para_elem: Any) -> int:
        """处理单个段落，把上标/下标格式公式区间替换为 ``$...$`` 文本。

        :param para_elem: ``w:p`` 的 lxml 元素
        :return: 本段转换的公式数量
        """
        # 收集段落直接子级 Run 并分类
        items: list[tuple[Any, str, str]] = []  # (elem, text, kind)
        for r in para_elem:
            if r.tag != _q("r"):
                continue
            if self._is_boundary_run(r):
                items.append((r, "", "boundary"))
                continue
            va = self._vert_align(r)
            text = self._run_text(r)
            if text == "":
                items.append((r, text, "empty"))
            elif va in ("superscript", "subscript"):
                items.append((r, text, va))
            elif "$" in text:
                # 已被 EQ 等转换器转为 $...$，作为区间边界
                items.append((r, text, "text"))
            elif self._is_chinese_text(text):
                items.append((r, text, "text"))
            else:
                items.append((r, text, "math"))

        # 切分公式区间：连续的 math/script（empty 可跨越）且至少含一个 script
        spans: list[list[int]] = []
        n = len(items)
        i = 0
        while i < n:
            if items[i][2] in ("text", "boundary", "empty"):
                i += 1
                continue
            j = i
            members: list[int] = []
            has_script = False
            while j < n and items[j][2] in (
                "math", "superscript", "subscript", "empty"
            ):
                if items[j][2] in ("superscript", "subscript"):
                    has_script = True
                if items[j][2] != "empty":
                    members.append(j)
                j += 1
            if has_script and members:
                spans.append(members)
            i = j

        for members in spans:
            latex = self._build_latex(items, members)
            if not latex.strip():
                continue
            self._replace_span(para_elem, items, members, f"${latex}$")
        return len(spans)

    @staticmethod
    def _build_latex(
        items: list[tuple[Any, str, str]], members: list[int]
    ) -> str:
        """把区间内的 Run 序列转换为 LaTeX 字符串。

        - 普通 Run 文本拼接后统一做符号映射；
        - 连续同类上标/下标 Run 合并为一个 ``^{...}`` / ``_{...}`` 组。

        :param items: 段落 Run 分类列表
        :param members: 区间内非空 Run 的下标
        :return: LaTeX 公式文本（不含 ``$``）
        """
        parts: list[str] = []
        normal_buf = ""
        script_kind: Union[str, None] = None
        script_buf = ""

        def flush_script() -> None:
            nonlocal script_kind, script_buf
            if script_kind is not None:
                symbol = "^" if script_kind == "superscript" else "_"
                parts.append(symbol + "{" + _map_math_text(script_buf) + "}")
                script_kind = None
                script_buf = ""

        def flush_normal() -> None:
            nonlocal normal_buf
            if normal_buf:
                parts.append(_map_math_text(normal_buf))
                normal_buf = ""

        for idx in members:
            _, text, kind = items[idx]
            if kind in ("superscript", "subscript"):
                if script_kind == kind:
                    script_buf += text          # 连续同类，并入当前组
                else:
                    flush_script()              # 异类（上↔下）切换
                    flush_normal()
                    script_kind = kind
                    script_buf = text
            else:  # math
                flush_script()
                normal_buf += text

        flush_script()
        flush_normal()
        return "".join(parts)

    def _replace_span(
        self,
        para_elem: Any,
        items: list[tuple[Any, str, str]],
        members: list[int],
        new_text: str,
    ) -> None:
        """用一条 ``$...$`` 文本 Run 替换区间内的所有 Run。

        新 Run 插入到区间首个 Run 的位置，并复制首个 Run 的 ``rPr``
        以保留字体；区间内其余 Run 删除（空 Run 不在 members 中，保留）。
        """
        first_run = items[members[0]][0]
        insert_idx = list(para_elem).index(first_run)
        new_r = _make_text_run(new_text, template_run=first_run, copy_rpr=True)
        para_elem.insert(insert_idx, new_r)
        para_elem.remove(first_run)
        for idx in members[1:]:
            para_elem.remove(items[idx][0])


# ============================ 相邻公式合并 ============================
_PURE_FORMULA_RE = re.compile(r"^(?:\$[^$]*\$)+$")


def _run_text(run_elem: Any) -> str:
    """提取 ``w:r`` 中所有 ``w:t`` 的文本。"""
    return "".join((t.text or "") for t in run_elem.iter(_q("t")))


def merge_adjacent_formulas(doc: Any) -> None:
    """把段落中背靠背的纯公式 Run 合并为单个 ``$...$`` Run。

    各转换器生成的公式 Run 文本为纯 ``$...$``（不含中文等普通文字）。
    当两个这样的 Run 相邻（如 ``\\left(\\frac32\\right)`` 与其指数
    ``^{n-1}`` 分别成 Run），会形成 ``$A$$B$``，视觉上指数不附着。
    此处合并为 ``$AB$``；含普通文字的 Run 不参与合并。
    """
    for para_elem in _iter_paragraphs(doc):
        runs = [c for c in para_elem if c.tag == _q("r")]
        i = 0
        while i < len(runs):
            txt = _run_text(runs[i]).strip()
            if not _PURE_FORMULA_RE.match(txt):
                i += 1
                continue
            group = [runs[i]]
            inners = re.findall(r"\$([^$]*)\$", txt)
            j = i + 1
            while j < len(runs):
                t2 = _run_text(runs[j]).strip()
                if not t2:
                    j += 1  # 空 Run 视为可跨越
                    continue
                if not _PURE_FORMULA_RE.match(t2):
                    break
                inners += re.findall(r"\$([^$]*)\$", t2)
                group.append(runs[j])
                j += 1
            if len(group) > 1:
                merged_text = "$" + "".join(inners) + "$"
                insert_idx = list(para_elem).index(group[0])
                para_elem.insert(insert_idx, _make_text_run(merged_text))
                for r in group:
                    para_elem.remove(r)
                runs = [c for c in para_elem if c.tag == _q("r")]
                i += 1  # 合并 Run 后继续向后
            else:
                i = j


# ============================ 统一转换器 ============================
class EqUpDownFormulaConverter:
    """Word EQ 域 + 上标/下标格式公式统一转 LaTeX 转换器。

    处理顺序：EQ 域 → 上/下标 → 相邻公式合并。

    使用方式::

        converter = EqUpDownFormulaConverter("input.docx")
        count = converter.convert("output.docx")
        print(f"转换了 {count} 处公式")

    :param docx_path: 输入 docx 文件路径
    :raises FileNotFoundError: 文件不存在
    """

    def __init__(self, docx_path: Union[str, Path]):
        self.docx_path = Path(docx_path)
        if not self.docx_path.exists():
            raise FileNotFoundError(f"文件不存在: {self.docx_path}")
        self._eq = EqFormulaConverter()
        self._updown = UpDownFormulaConverter()

    def convert(self, output_path: Union[str, Path]) -> int:
        """转换文档中所有 EQ 域与上/下标公式为 LaTeX 文本并保存。

        :param output_path: 输出 docx 路径
        :return: 成功转换的公式数量
        """
        doc = Document(str(self.docx_path))
        count = self.process_document(doc)
        doc.save(str(output_path))
        return count

    def process_document(self, doc: Any) -> int:
        """在已打开的 ``Document`` 上就地转换（供多源管线复用）。

        :param doc: ``docx.Document`` 实例（会被就地修改）
        :return: 成功转换的公式数量
        """
        total = 0
        # 阶段 1：EQ 域（必须先于上下标——域结果 Run 也带上下标格式）
        total += self._eq.process_document(doc)
        # 阶段 2：上标/下标格式公式（$...$ 结果作为边界，不重复包裹）
        total += self._updown.process_document(doc)
        # 阶段 3：合并背靠背的纯公式 Run（$A$$B$ → $AB$）
        merge_adjacent_formulas(doc)
        return total


# ============================ 测试 ============================
if __name__ == "__main__":
    src_dir = Path(__file__).resolve().parent
    docx_path = src_dir / "test.docx"
    out_path = src_dir / "test_eq_updown.docx"

    print("=" * 60)
    print("【测试】EQ 域 + 上标/下标公式 — test.docx")
    print("=" * 60)
    if not docx_path.exists():
        print(f"  ✗ 文件不存在: {docx_path}")
        sys.exit(1)

    # EQ 解析器单元用例
    print("--- EQ 解析器单元用例 ---")
    unit_cases = [
        (r"EQ \f(1,2)", r"\frac{1}{2}"),
        (r"EQ \r(3)", r"\sqrt{3}"),
        (r"eq \b\lc\(\rc\)(\a\vs4\al\co1(\f(2,3)))",
         r"\left(\frac{2}{3}\right)"),
    ]
    for instr, expect in unit_cases:
        got = eq_instruction_to_latex(instr)
        ok = "✓" if got == expect else "✗"
        print(f"  {ok} {instr!r} -> {got!r}")
        if got != expect:
            print(f"      期望 {expect!r}")

    print("\n--- 文档转换 ---")
    try:
        converter = EqUpDownFormulaConverter(str(docx_path))
        count = converter.convert(str(out_path))
        print(f"  转换公式数: {count}")
        print(f"  输出文件: {out_path.name}")
        out_doc = Document(str(out_path))
        d = chr(36)
        print("  --- 含 $ 公式的段落 ---")
        for p in out_doc.paragraphs:
            if d in p.text and p.text.strip():
                print("  " + repr(p.text.strip()[:150]))
    except Exception as exc:
        print(f"  ✗ 异常: {type(exc).__name__}: {exc}")
        sys.exit(1)
