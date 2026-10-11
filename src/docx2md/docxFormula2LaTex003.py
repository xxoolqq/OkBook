# -*- coding: utf-8 -*-
"""docxFormula2LaTex.py — Word 文档公式批量转 LaTeX 并写回（五源统一管线）

五类公式识别：
1. **EQ 域公式**：Word EQ 字段（``\\f`` 分数、``\\r`` 根号等），由本文件
   内联的 EQ 指令解析器转换（最先处理）。
2. **MathType 公式**：MathType 软件插入的 OLE 公式对象（``o:OLEObject``，
   ProgID 为 Equation.*），经 ``oleObject2latex.py``（mtefpy）解析内嵌
   oleObject.bin 为 LaTeX。解析失败的保留不动。
3. **公式图片**：文档内嵌的公式截图，经 ``png2latex.py``（pix2text）识别。
4. **键盘公式**：纯键盘输入的字母数字行内数学表达式（如 ``a+b=c``、
   ``sinx+cosy``），经 ``keyboardMathtoLatext.py`` 转 LaTeX。
5. **上标/下标格式公式**：用字体上下标（``w:vertAlign``）排版的公式，由
   本文件内联逻辑转换（最后处理，``$...$`` 结果不重复包裹）。

EQ 域与上/下标转换逻辑已内联（源自 eq_updownMath2LaTex.py），无需额外
导入；键盘、图片、MathType 仍调用 formula2LaTex 目录下的对应模块。

依赖库
=====
- ``python-docx``：高层文档/段落/Run 抽象，负责加载与保存 docx
- ``lxml``：底层 XML 元素操作，处理 w:r / w:t 节点替换
- ``sympy``：经 ``keyboardMathtoLatext.py`` 间接依赖
- ``pix2text``：经 ``png2latex.py`` 间接依赖（图片识别）
- ``mtefpy``：经 ``oleObject2latex.py`` 间接依赖（MathType OLE 解析，本地包）

pip 安装命令
::

    pip install python-docx lxml sympy pix2text

:author: OkBook
:date: 2026-09-08
"""

from __future__ import annotations

import contextlib
import copy
import io
import os
import re
import sys
from pathlib import Path
from typing import Any, Union

from lxml import etree
from docx import Document

# 项目内模块
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from formula2LaTex.keyboardMathtoLatext import (  # noqa: E402
    expr_to_latex,
    _remove_math_markup,
)

# ============================ XML 命名空间 ============================
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
O = "urn:schemas-microsoft-com:office:office"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# 键盘数学表达式正则
# 注意：边界断言使用 ASCII 字符类而非 \w——Python 3 的 \w 默认匹配 Unicode
# （含中文），中文与公式相邻时（如“题目sinx”）会导致边界断言失败而漏检。
# 操作数额外支持“数字系数+变量”形式（如 10x、2.5y，隐式乘法）。
_KEYBOARD_MATH_RE = re.compile(
    r"""(?<![A-Za-z0-9_.])
    [+-]?
    (?:
        \d+\.?\d*\s*[a-zA-Z_][a-zA-Z0-9_]*
        | \d+\.?\d*
        | \.\d+
        | [a-zA-Z_][a-zA-Z0-9_]*
        | \( (?: [^()] | \( [^()]* \) )* \)
    )
    (?:
        \s*
        [+\-*/%=]
        \s*
        [+-]?
        (?:
            \d+\.?\d*\s*[a-zA-Z_][a-zA-Z0-9_]*
            | \d+\.?\d*
            | \.\d+
            | [a-zA-Z_][a-zA-Z0-9_]*
            | \( (?: [^()] | \( [^()]* \) )* \)
        )
    )+
    (?![A-Za-z0-9_.])""",
    re.VERBOSE,
)


def _q(tag: str) -> str:
    """构造 w: 命名空间限定标签。"""
    return f"{{{W}}}{tag}"


def _aq(tag: str) -> str:
    """构造 a: 命名空间限定标签（DrawingML）。"""
    return f"{{{A}}}{tag}"


def _rq(tag: str) -> str:
    """构造 r: 命名空间限定标签（关系）。"""
    return f"{{{R}}}{tag}"


def _oq(tag: str) -> str:
    """构造 o: 命名空间限定标签（Office OLE 对象）。"""
    return f"{{{O}}}{tag}"


# ============================ EQ 域 / 上下标 字符映射 ============================
# CJK 汉字
_CJK_IDEOGRAPH = re.compile(r"[一-鿿]")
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
for _i in range(10):  # 数字 0-9 在 Symbol 字体中位置与 ASCII 一致
    _SYMBOL_MAP[0xF030 + _i] = str(_i)

# Unicode 数学符号 → LaTeX（全角 ASCII 由 _map_math_char 按码位还原）
_MATH_SYMBOL_MAP = {
    "×": r"\times ", "·": r"\cdot ", "÷": r"\div ",
    "≤": r"\le ", "≥": r"\ge ", "≠": r"\ne ", "≈": r"\approx ",
    "±": r"\pm ", "∞": r"\infty ", "∈": r"\in ",
    "√": r"\surd ",
    "π": r"\pi ", "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ",
    "δ": r"\delta ", "θ": r"\theta ",
    "Δ": r"\Delta ", "∑": r"\sum ",
}


def _map_math_char(ch: str) -> str:
    """单个字符映射：Symbol 私有区 / 全角字符 / Unicode 数学符号 / 字面花括号。

    文档文本中的字面花括号在数学模式里是不可见的分组符，需转义为
    ``\\{`` ``\\}``；转换器代码自身生成的分组花括号不经过本函数。
    """
    code = ord(ch)
    if code in _SYMBOL_MAP:
        return _SYMBOL_MAP[code]
    if ch in _MATH_SYMBOL_MAP:
        return _MATH_SYMBOL_MAP[ch]
    if ch == "　":  # 全角空格
        return " "
    if "！" <= ch <= "～":  # 全角 ASCII → 半角（｛ → { 等）
        ch = chr(code - 0xFEE0)
    if ch == "{":
        return r"\{"
    if ch == "}":
        return r"\}"
    return ch


def _map_math_text(text: str) -> str:
    """把一段数学文本逐字符映射为 LaTeX 写法。"""
    return "".join(_map_math_char(ch) for ch in text)


# ============================ EQ 域指令解析器 ============================
class _EQParser:
    """EQ 域指令递归下降解析器。

    输入为 ``(字符, 上下标类型)`` 列表；上下标类型为
    ``superscript`` / ``subscript`` / ``None``。
    """

    def __init__(self, chars: list[tuple[str, Union[str, None]]]):
        self.chars = chars
        self.pos = 0

    def _peek(self, offset: int = 0) -> tuple[Union[str, None], Union[str, None]]:
        i = self.pos + offset
        if i < len(self.chars):
            return self.chars[i]
        return None, None

    def _skip_spaces(self) -> None:
        while self.pos < len(self.chars) and self.chars[self.pos][0] in "  ":
            self.pos += 1

    def parse(self) -> str:
        """解析整条指令（跳过开头的 ``EQ``）。"""
        self._skip_spaces()
        word = self._read_word()
        if word.lower() != "eq" and word:
            self.pos = 0  # 容错：不以 EQ 开头时退回，当作普通内容
        return self._parse_elements()

    def _read_word(self) -> str:
        """读取连续字母/数字序列（开关名）。"""
        start = self.pos
        while self.pos < len(self.chars):
            c = self.chars[self.pos][0]
            if c is not None and (c.isalpha() or c.isdigit()):
                self.pos += 1
            else:
                break
        return "".join(c for c, _ in self.chars[start:self.pos])

    def _parse_elements(self) -> str:
        """解析元素序列，遇参数组边界 ``)`` 或参数分隔 ``,`` 停止（不消费）。"""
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
                break
            if c == "," and paren_depth == 0:
                break
            if c == "(":  # 文本括号（Symbol 字体括号映射而来）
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
                self.pos += 1
                out.append(self._parse_switch())
                continue
            mapped = _map_math_char(c)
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
                break
            self.pos += 1
            sub = self._read_word().lower()
            literal = None
            self._skip_spaces()
            c3, _ = self._peek()
            if c3 == "\\" and self._peek(1)[0] is not None \
                    and not self._peek(1)[0].isalpha():
                self.pos += 1
                ch, _ = self.chars[self.pos]
                self.pos += 1
                literal = _map_math_char(ch)
            mods[sub.rstrip("0123456789")] = literal if literal is not None else True
            mods[sub] = literal if literal is not None else True

        self._skip_spaces()
        args: list[str] = []
        c, _ = self._peek()
        if c == "(":
            args = self._parse_paren_group()
        return self._emit_switch(name, mods, args)

    def _parse_paren_group(self) -> list[str]:
        """消费 ``( ... )`` 并按逗号切分为参数列表（参数已是 LaTeX）。"""
        self.pos += 1  # 消费 '('
        args: list[str] = []
        while True:
            args.append(self._parse_elements())
            c, _ = self._peek()
            if c == ",":
                self.pos += 1
                continue
            if c == ")":
                self.pos += 1
                break
            break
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
            if len(args) <= 1:
                return args[0] if args else ""
            return (r"\begin{array}{c} " + r" \\ ".join(args)
                    + r" \end{array}")
        if name == "o":  # 叠印：参数中的上下标已在元素解析时转为 ^{}/_{}
            return "".join(args)
        if name == "s":
            content = args[0] if args else ""
            if mods.get("do"):
                return "_{" + content + "}"
            return "^{" + content + "}"
        if name == "i":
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
            return "".join(args)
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
        return mapping.get(ch, r"\left(" if left else r"\right)")


def eq_fragments_to_latex(
    fragments: list[tuple[str, Union[str, None]]]
) -> str:
    """把带上下标属性的 EQ 指令片段转为 LaTeX（不含 ``$``）。"""
    chars: list[tuple[str, Union[str, None]]] = []
    for text, va in fragments:
        for ch in text:
            chars.append((ch, va))
    return _EQParser(chars).parse()


def _make_formula_run(new_text: str, template_run: Any = None,
                      copy_rpr: bool = False) -> Any:
    """构造一条 ``w:r`` 文本 Run（可选复制参考 Run 的 ``rPr`` 字体）。"""
    new_r = etree.Element(_q("r"))
    if copy_rpr and template_run is not None:
        rpr = template_run.find(_q("rPr"))
        if rpr is not None:
            new_r.append(copy.deepcopy(rpr))
    new_t = etree.SubElement(new_r, _q("t"))
    new_t.set(XML_SPACE, "preserve")
    new_t.text = new_text
    return new_r


class KeyboardFormulaConverter:
    """Word 文档公式批量转 LaTeX 转换器（五源统一管线）。

    1. **EQ 域公式**：Word EQ 字段（``\\f`` 分数、``\\r`` 根号等），由本
       文件内联解析器转换（最先处理）；
    2. **MathType 公式**：MathType 插入的 OLE 公式对象，经
       ``oleObject2latex.py``（mtefpy）解析内嵌 oleObject.bin；
    3. **公式图片**：文档内嵌的公式截图，经 ``png2latex.py``（pix2text）
       识别；
    4. **键盘公式**：纯键盘输入的字母数字行内数学表达式，经
       ``keyboardMathtoLatext.py``；
    5. **上标/下标格式公式**：用字体上下标排版的公式，由本文件内联逻辑
       转换（最后处理，``$...$`` 结果不重复包裹）。

    各源识别/解析失败的对象保留原样，不中断整体流程。

    使用方式::

        converter = KeyboardFormulaConverter("input.docx")
        count = converter.convert("output.docx")
        print(f"转换了 {count} 处公式")

    :param docx_path: 输入 docx 文件路径
    :param enable_keyboard: 是否处理键盘公式（默认 True）
    :param enable_image: 是否处理公式图片（默认 True）
    :param enable_mathtype: 是否处理 MathType OLE 公式（默认 True）
    :param enable_eq: 是否处理 EQ 域公式（默认 True）
    :param enable_updown: 是否处理上标/下标格式公式（默认 True）
    :raises FileNotFoundError: 文件不存在
    """

    def __init__(
        self,
        docx_path: Union[str, Path],
        enable_keyboard: bool = True,
        enable_image: bool = True,
        enable_mathtype: bool = True,
        enable_eq: bool = True,
        enable_updown: bool = True,
        enable_omml: bool = True,
    ):
        self.docx_path = Path(docx_path)
        if not self.docx_path.exists():
            raise FileNotFoundError(f"文件不存在: {self.docx_path}")
        self.enable_keyboard = enable_keyboard
        self.enable_image = enable_image
        self.enable_mathtype = enable_mathtype
        self.enable_eq = enable_eq
        self.enable_updown = enable_updown
        self.enable_omml = enable_omml
        self._doc = None
        self._image_fn = None      # 延迟加载的 png2latex._recognize_blob
        self._mathtype_fn = None   # 延迟加载的 oleObject2latex.parse_mtef_ole_bin
        self._omml_fn = None       # 延迟加载的 omml2latexNeedstranspect 转换函数

    # ======================== 公开接口 ========================
    def convert(self, output_path: Union[str, Path]) -> int:
        """转换文档中所有公式为 LaTeX 文本并保存。

        处理顺序（先特殊对象后普通格式，避免误判）：
        1. **EQ 域公式**（本文件内联）：整条域 begin→end 先替换，因为域
           结果 Run 也带上下标格式；
        2. **MathType OLE / 公式图片 / 键盘文本**（本类逐 Run 处理）；
        3. **OMML 原生公式**（m:oMath / m:oMathPara，经
           omml2latexNeedstranspect 转 LaTeX）；
        4. **上标/下标格式公式**（本文件内联）：处理剩余的纯格式 Run；
           已转为 ``$...$`` 的 Run 作为区间边界，不重复包裹。

        :param output_path: 输出 docx 路径
        :return: 成功转换的公式数量
        """
        self._doc = Document(str(self.docx_path))

        total = 0

        # 阶段 1：EQ 域（必须先于上下标处理——域结果 Run 也带上下标格式）
        if self.enable_eq:
            total += self._run_phase(self._process_all_eq, "EQ 域")

        # 阶段 2：MathType OLE / 公式图片 / 键盘文本（逐 Run）
        for para in self._doc.paragraphs:
            total += self._process_paragraph(para._element)
        for tbl in self._doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        total += self._process_paragraph(para._element)

        # 阶段 3：OMML 原生公式（m:oMath 为 w:p 子级，不在逐 Run 处理范围内）
        if self.enable_omml:
            total += self._run_phase(self._process_all_omml, "OMML 公式")

        # 阶段 4：上标/下标格式公式（$...$ 结果作为边界，不重复包裹）
        if self.enable_updown:
            total += self._run_phase(self._process_all_updown, "上下标")

        # 后处理：合并背靠背的纯公式 Run（$A$$B$ → $AB$，使上标等正确附着）
        self._merge_adjacent_formulas()

        self._doc.save(str(output_path))
        return total

    # ======================== 相邻公式合并 ========================
    _PURE_FORMULA_RE = re.compile(r"^(?:\$[^$]*\$)+$")

    def _merge_adjacent_formulas(self) -> None:
        """把段落中背靠背的纯公式 Run 合并为单个 ``$...$`` Run。

        各转换器生成的公式 Run 文本为纯 ``$...$``（不含中文等普通文字）。
        当两个这样的 Run 相邻（如 ``\\left(\\frac32\\right)`` 与其指数
        ``^{n-1}`` 分别成 Run），会形成 ``$A$$B$``，视觉上指数不附着。
        此处合并为 ``$AB$``；含普通文字的 Run 不参与合并。
        """
        def _run_text(r):
            return "".join((t.text or "") for t in r.iter(_q("t")))

        for para in self._doc.paragraphs:
            self._merge_in_para(para._element, _run_text)
        for tbl in self._doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        self._merge_in_para(para._element, _run_text)

    def _merge_in_para(self, para_elem, _run_text) -> None:
        """在单个段落内合并相邻纯公式 Run。"""
        runs = [c for c in para_elem if c.tag == _q("r")]
        i = 0
        while i < len(runs):
            txt = _run_text(runs[i]).strip()
            if not self._PURE_FORMULA_RE.match(txt):
                i += 1
                continue
            # 收集连续的纯公式 Run
            group = [runs[i]]
            inners = re.findall(r"\$([^$]*)\$", txt)
            j = i + 1
            while j < len(runs):
                t2 = _run_text(runs[j]).strip()
                if not t2:
                    j += 1  # 空 Run 视为可跨越
                    continue
                if not self._PURE_FORMULA_RE.match(t2):
                    break
                inners += re.findall(r"\$([^$]*)\$", t2)
                group.append(runs[j])
                j += 1
            if len(group) > 1:
                merged_text = "$" + "".join(inners) + "$"
                # 在首个 Run 位置插入合并 Run，并删除组内全部旧 Run
                insert_idx = list(para_elem).index(group[0])
                new_r = etree.Element(_q("r"))
                new_t = etree.SubElement(new_r, _q("t"))
                new_t.set(XML_SPACE, "preserve")
                new_t.text = merged_text
                para_elem.insert(insert_idx, new_r)
                for r in group:
                    para_elem.remove(r)
                # 重新收集（结构已变）
                runs = [c for c in para_elem if c.tag == _q("r")]
                i = runs.index(new_r) + 1
            else:
                i = j

    def _run_phase(self, fn, label: str) -> int:
        """执行一个转换阶段（隔离异常，失败不中断主流程）。"""
        try:
            return fn()
        except Exception as e:
            print(f"  ! {label}转换阶段异常（跳过）: {type(e).__name__}: {e}")
            return 0

    @staticmethod
    def _iter_para_elements(doc: Any):
        """遍历文档正文与表格单元格内的所有段落元素。"""
        for para in doc.paragraphs:
            yield para._element
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        yield para._element

    # ======================== EQ 域公式（内联） ========================
    def _process_all_eq(self) -> int:
        """阶段 1：转换文档中所有 EQ 域公式。"""
        total = 0
        for para_elem in self._iter_para_elements(self._doc):
            total += self._process_eq_paragraph(para_elem)
        return total

    @staticmethod
    def _fld_char_type(run_elem: Any) -> Union[str, None]:
        """获取 Run 中 ``w:fldChar`` 的类型（begin/separate/end）。"""
        fc = run_elem.find(_q("fldChar"))
        if fc is None:
            return None
        return fc.get(_q("fldCharType"))

    @staticmethod
    def _run_vert_align(run_elem: Any) -> Union[str, None]:
        """获取 Run 的上下标格式：``superscript`` / ``subscript`` / ``None``。"""
        rpr = run_elem.find(_q("rPr"))
        if rpr is None:
            return None
        va = rpr.find(_q("vertAlign"))
        return va.get(_q("val")) if va is not None else None

    def _process_eq_paragraph(self, para_elem: Any) -> int:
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
                insert_idx = list(para_elem).index(field_runs[0])
                # 不复制 rPr——域指令 Run 常含 vertAlign，复制会污染公式
                para_elem.insert(insert_idx, _make_formula_run(f"${latex}$"))
                for r in field_runs:
                    para_elem.remove(r)
                count += 1

            i = j + 1
        return count

    # ======================== 上标/下标格式公式（内联） ========================
    def _process_all_updown(self) -> int:
        """阶段 3：转换文档中所有上标/下标格式公式。"""
        total = 0
        for para_elem in self._iter_para_elements(self._doc):
            total += self._process_updown_paragraph(para_elem)
        return total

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

    def _process_updown_paragraph(self, para_elem: Any) -> int:
        """把段落中上标/下标格式公式区间替换为 ``$...$`` 文本。

        :param para_elem: ``w:p`` 的 lxml 元素
        :return: 本段转换的公式数量
        """
        # 收集段落直接子级 Run 并分类：(elem, text, kind)
        items: list[tuple[Any, str, str]] = []
        for r in para_elem:
            if r.tag != _q("r"):
                continue
            if self._is_boundary_run(r):
                items.append((r, "", "boundary"))
                continue
            va = self._run_vert_align(r)
            text = self._run_text(r)
            if text == "":
                items.append((r, text, "empty"))
            elif va in ("superscript", "subscript"):
                items.append((r, text, va))
            elif "$" in text:
                # 已被 EQ/MathType/图片/键盘转为 $...$，作为区间边界
                items.append((r, text, "text"))
            elif self._is_chinese_text(text):
                items.append((r, text, "text"))
            else:
                items.append((r, text, "math"))

        # 切分公式区间：连续 math/script（empty 可跨越）且至少含一个 script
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
            latex = self._build_updown_latex(items, members)
            if not latex.strip():
                continue
            first_run = items[members[0]][0]
            insert_idx = list(para_elem).index(first_run)
            # 复制首个 Run 的 rPr 以保留字体
            para_elem.insert(
                insert_idx,
                _make_formula_run(f"${latex}$", first_run, copy_rpr=True),
            )
            para_elem.remove(first_run)
            for idx in members[1:]:
                para_elem.remove(items[idx][0])
        return len(spans)

    @staticmethod
    def _build_updown_latex(
        items: list[tuple[Any, str, str]], members: list[int]
    ) -> str:
        """把区间内的 Run 序列转换为 LaTeX：连续同类上/下标合并为一个组。"""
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

    # ======================== 段落处理 ========================
    def _process_paragraph(self, para_elem: Any) -> int:
        """处理单个段落：检测并转换其中的 MathType / 图片 / 键盘公式。

        :param para_elem: ``w:p`` 的 lxml 元素
        :return: 本段转换的公式数量
        """
        count = 0
        for child in list(para_elem):
            if child.tag != _q("r"):
                continue
            # MathType OLE 公式最优先（w:object 内含 OLE 预览图，需先拦截）
            if self.enable_mathtype and self._has_mathtype_ole(child):
                n = self._process_mathtype_run(para_elem, child)
                # OLE 解析失败（如旧版 Equation.3）时回退识别其矢量预览图
                if n == 0 and self.enable_image and self._has_image(child):
                    n += self._process_image_run(para_elem, child)
                count += n
            elif self.enable_image and self._has_image(child):
                # 公式图片 Run
                count += self._process_image_run(para_elem, child)
            elif self.enable_keyboard:
                # 键盘公式文本 Run
                count += self._process_run(para_elem, child)
        return count

    def _process_run(self, para_elem: Any, run_elem: Any) -> int:
        """处理单个 ``w:r`` 元素，提取键盘数学表达式并替换。

        :param para_elem: ``w:p`` 父元素
        :param run_elem: ``w:r`` 元素
        :return: 转换的公式数量
        """
        text = self._run_text(run_elem)
        if not text:
            return 0

        new_text, count = self._replace_keyboard_math(text)
        if count == 0 or new_text == text:
            return 0

        self._replace_run_text(para_elem, run_elem, new_text)
        return count

    def _run_text(self, run_elem: Any) -> str:
        """提取 ``w:r`` 中所有 ``w:t`` 的文本。"""
        parts = []
        for t in run_elem.iter(_q("t")):
            parts.append(t.text or "")
        return "".join(parts)

    # ======================== 键盘公式替换 ========================
    def _replace_keyboard_math(self, text: str) -> tuple[str, int]:
        """将文本中的键盘数学表达式替换为 ``$LaTeX$`` 格式。

        先调用 ``_remove_math_markup`` 移除已有 LaTeX/OMML 标记，
        避免误识别；再用正则定位表达式位置，逐个调用
        ``expr_to_latex`` 转换为 LaTeX 行内格式。

        :param text: Run 的完整文本
        :return: ``(替换后的文本, 替换的公式数)``
        """
        cleaned = _remove_math_markup(text)
        count = 0
        result: list[str] = []
        last_end = 0

        for match in _KEYBOARD_MATH_RE.finditer(cleaned):
            # 匹配前的纯文本
            if match.start() > last_end:
                result.append(cleaned[last_end:match.start()])

            # 匹配到的数学表达式
            expr = match.group().strip()
            if expr and "\\" not in expr:
                latex = expr_to_latex(expr)
                if not latex.startswith("转换失败"):
                    result.append(f"${latex}$")
                    count += 1
                else:
                    result.append(match.group())
            else:
                result.append(match.group())
            last_end = match.end()

        # 尾部纯文本
        if last_end < len(cleaned):
            result.append(cleaned[last_end:])

        return "".join(result), count

    # ======================== Run 替换 ========================
    def _replace_run_text(
        self, para_elem: Any, old_run: Any, new_text: str
    ) -> None:
        """用新文本替换段落中的旧 ``w:r`` 元素。

        :param para_elem: ``w:p`` 父元素
        :param old_run: 要移除的旧 ``w:r`` 元素
        :param new_text: 新文本内容（含 LaTeX）
        """
        insert_idx = list(para_elem).index(old_run)

        # 创建新的 w:r > w:t 元素
        new_r = etree.SubElement(para_elem, _q("r"))
        new_t = etree.SubElement(new_r, _q("t"))
        new_t.set(XML_SPACE, "preserve")
        new_t.text = new_text

        # 将新元素从末尾移到插入位置
        para_elem.remove(new_r)
        para_elem.insert(insert_idx, new_r)
        # 移除旧元素
        para_elem.remove(old_run)

    # ======================== 公式图片识别 ========================
    def _load_image_fn(self):
        """延迟加载 png2latex._recognize_blob（避免导入时就加载模型）。

        使用 ``_recognize_blob`` 而非直接 ``image_to_latex``：前者内含
        WMF/EMF 矢量图 GDI+ 高保真渲染、自适应降采样、结果清洗与退化
        检测（识别失控返回空串以保留原图）。
        """
        if self._image_fn is not None:
            return self._image_fn
        from formula2LaTex.png2latex import _recognize_blob
        self._image_fn = _recognize_blob
        return self._image_fn

    def _has_image(self, run_elem: Any) -> bool:
        """检测 ``w:r`` 元素是否包含图片。

        含三种来源：``w:drawing``（DrawingML）、``w:pict``（旧式 VML
        图片容器）、以及 ``w:object`` 内 ``v:imagedata``（MathType /
        Equation OLE 的矢量预览图）。

        :param run_elem: ``w:r`` 元素
        :return: 是否含图片
        """
        for child in run_elem:
            tag = child.tag
            if tag == _q("drawing") or tag == _q("pict"):
                return True
        # OLE 预览图：w:object > v:shape > v:imagedata
        V = "urn:schemas-microsoft-com:vml"
        for _ in run_elem.iter(f"{{{V}}}imagedata"):
            return True
        return False

    def _extract_image_rel_ids(self, run_elem: Any) -> list[str]:
        """提取 ``w:r`` 中所有图片的关系 ID（``r:embed``）。

        :param run_elem: ``w:r`` 元素
        :return: 关系 ID 列表
        """
        rel_ids = []
        # a:blip 的 r:embed 属性指向图片资源
        for blip in run_elem.iter(_aq("blip")):
            rid = blip.get(_rq("embed"))
            if rid:
                rel_ids.append(rid)
        # 旧式 VML 图片：v:imagedata 的 r:id
        V = "urn:schemas-microsoft-com:vml"
        for img in run_elem.iter(f"{{{V}}}imagedata"):
            rid = img.get(_rq("id"))
            if rid:
                rel_ids.append(rid)
        return rel_ids

    def _get_image_blob(self, rel_id: str) -> tuple[bytes, str]:
        """通过关系 ID 获取图片二进制数据及扩展名。

        :param rel_id: 关系 ID
        :return: ``(图片二进制数据, 扩展名如 .png)``；无则返回 ``(b"", ".png")``
        """
        try:
            part = self._doc.part.related_parts[rel_id]
        except (KeyError, AttributeError):
            return b"", ".png"
        ext = ".png"
        try:
            ext = part.partname.ext or ".png"
        except Exception:
            pass
        return part.blob, ext

    def _is_run_sole_in_para(self, para_elem: Any, run_elem: Any) -> bool:
        """判断指定 Run 是否为段落的唯一实质内容（用于决定行内/显示公式）。

        段落中没有其他含文本的 Run 时视为"独立公式"，用 ``$$...$$`` 包裹。

        :param para_elem: ``w:p`` 父元素
        :param run_elem: 当前 ``w:r`` 元素（图片/OLE 公式）
        :return: 是否为段落唯一实质内容
        """
        for child in para_elem:
            if child.tag != _q("r"):
                continue
            if child is run_elem:
                continue
            # 其他 Run 有非空文本则不是唯一内容
            if self._run_text(child).strip():
                return False
        return True

    def _process_image_run(self, para_elem: Any, run_elem: Any) -> int:
        """处理含图片的 ``w:r`` 元素：识别公式图片并替换为 LaTeX 文本。

        - 提取 Run 中所有图片，逐张调用 ``png2latex._recognize_blob`` 识别
          （含 WMF/EMF 矢量图 GDI+ 渲染、降采样、清洗与退化检测）；
        - 识别成功的公式替换原图片 Run 为 ``$...$``（行内）或
          ``$$...$$``（图片为段落唯一内容时）文本 Run；
        - 识别失败（空结果或异常）的图片保留不动。

        :param para_elem: ``w:p`` 父元素
        :param run_elem: 含图片的 ``w:r`` 元素
        :return: 成功替换的公式图片数
        """
        rel_ids = self._extract_image_rel_ids(run_elem)
        if not rel_ids:
            return 0

        try:
            recognize_blob = self._load_image_fn()
        except ImportError as e:
            print(f"  ! 无法加载 png2latex（跳过图片识别）: {e}")
            return 0

        latex_parts: list[str] = []
        for rid in rel_ids:
            blob, ext = self._get_image_blob(rid)
            if not blob:
                continue
            try:
                # 直接传二进制：矢量图渲染/临时文件均由 _recognize_blob 处理
                latex = recognize_blob(blob, ext)
            except Exception as e:
                print(f"  ! 图片识别失败: {type(e).__name__}: {e}")
                latex = ""
            if latex:
                latex_parts.append(latex)

        if not latex_parts:
            return 0  # 全部识别失败，保留原图

        # 决定行内 / 显示公式
        is_display = self._is_run_sole_in_para(para_elem, run_elem)
        wrapper = "$$" if is_display else "$"
        text = "".join(f"{wrapper}{lp}{wrapper}" for lp in latex_parts)

        self._replace_run_text(para_elem, run_elem, text)
        return len(latex_parts)

    # ======================== MathType OLE 公式识别 ========================
    def _load_mathtype_fn(self):
        """延迟加载 oleObject2latex.parse_mtef_ole_bin（避免导入即依赖 mtefpy）。"""
        if self._mathtype_fn is not None:
            return self._mathtype_fn
        from formula2LaTex.oleObject2latex import parse_mtef_ole_bin
        self._mathtype_fn = parse_mtef_ole_bin
        return self._mathtype_fn

    def _has_mathtype_ole(self, run_elem: Any) -> bool:
        """检测 ``w:r`` 是否包含 MathType OLE 公式对象。

        MathType 公式结构为 ``w:r > w:object > o:OLEObject``，
        其 ProgID 为 ``Equation.DSMT4``（MathType）等 Equation.* 类型。

        :param run_elem: ``w:r`` 元素
        :return: 是否含 MathType OLE 公式
        """
        for ole in run_elem.iter(_oq("OLEObject")):
            progid = ole.get("ProgID") or ""
            if progid.startswith("Equation"):
                return True
        return False

    def _extract_ole_rel_ids(self, run_elem: Any) -> list[str]:
        """提取 ``w:r`` 中所有 MathType OLE 对象的关系 ID（``r:id``）。

        :param run_elem: ``w:r`` 元素
        :return: 关系 ID 列表
        """
        rel_ids = []
        for ole in run_elem.iter(_oq("OLEObject")):
            progid = ole.get("ProgID") or ""
            if not progid.startswith("Equation"):
                continue
            rid = ole.get(_rq("id"))
            if rid:
                rel_ids.append(rid)
        return rel_ids

    @staticmethod
    def _normalize_ole_latex(latex: str) -> str:
        """规整 mtefpy 返回的 LaTeX：去掉首尾 ``$`` 与空白，返回纯公式体。

        parse_mtef_ole_bin 返回的文本形如 ``'$ n-m\\le\\sqrt{7} $'``，
        需去除外层 ``$`` 后再由调用方统一包裹。

        :param latex: mtefpy 返回的 LaTeX（可能含 ``$``）
        :return: 去掉 ``$`` 包裹的纯公式文本
        """
        return latex.strip().strip("$").strip()

    def _process_mathtype_run(self, para_elem: Any, run_elem: Any) -> int:
        """处理含 MathType OLE 对象的 ``w:r``：解析公式并替换为 LaTeX 文本。

        - 提取 Run 中所有 ``o:OLEObject`` 的关系 ID，解析内嵌 oleObject.bin；
        - 调用 ``oleObject2latex.parse_mtef_ole_bin`` 得到 LaTeX；
        - 解析成功的公式替换原 OLE Run 为 ``$...$``（行内）或
          ``$$...$$``（OLE 为段落唯一内容时）文本 Run；
        - 解析失败（err 非空或结果含“解析失败”）的对象保留不动。

        :param para_elem: ``w:p`` 父元素
        :param run_elem: 含 OLE 对象的 ``w:r`` 元素
        :return: 成功替换的 MathType 公式数
        """
        rel_ids = self._extract_ole_rel_ids(run_elem)
        if not rel_ids:
            return 0

        try:
            parse_mtef = self._load_mathtype_fn()
        except ImportError as e:
            print(f"  ! 无法加载 oleObject2latex（跳过 MathType 识别）: {e}")
            return 0

        latex_parts: list[str] = []
        for rid in rel_ids:
            try:
                part = self._doc.part.related_parts[rid]
                ole_bin = part.blob
            except (KeyError, AttributeError) as e:
                print(f"  ! 找不到 OLE 关系 {rid}: {e}")
                continue

            # mtefpy 解析时会向 stdout 打印大量 DEBUG 记录，临时抑制
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    latex, err = parse_mtef(ole_bin)
            except Exception as e:
                print(f"  ! MathType 解析异常: {type(e).__name__}: {e}")
                continue

            if err or "解析失败" in latex:
                print(f"  ! MathType 公式解析失败 ({rid}): {err or latex}")
                continue

            body = self._normalize_ole_latex(latex)
            if body:
                latex_parts.append(body)

        if not latex_parts:
            return 0  # 全部解析失败，保留原 OLE

        # 决定行内 / 显示公式
        is_display = self._is_run_sole_in_para(para_elem, run_elem)
        wrapper = "$$" if is_display else "$"
        text = "".join(f"{wrapper}{lp}{wrapper}" for lp in latex_parts)

        self._replace_run_text(para_elem, run_elem, text)
        return len(latex_parts)

    # ======================== OMML 原生公式识别 ========================
    def _load_omml_fn(self):
        """延迟加载 omml2latexNeedstranspect 的 OMML→LaTeX 转换组件。

        转换链路为 OMML→MathML（Microsoft omml2mathml.xsl）→LaTeX
        （transpect/mml2tex + SaxonC），依赖 saxonche 与同级 XSL 文件；
        缺失时本阶段抛异常被 :meth:`_run_phase` 捕获，不影响其他转换。

        :return: ``(M_MATH 标签, M_PARA 标签, 转换函数, 序列化函数)``
        """
        if self._omml_fn is not None:
            return self._omml_fn
        from formula2LaTex.omml2latexNeedstranspect import (
            M_MATH,
            M_PARA,
            _omml_doc_to_latex,
            _serializable,
        )
        self._omml_fn = (M_MATH, M_PARA, _omml_doc_to_latex, _serializable)
        return self._omml_fn

    @staticmethod
    def _make_omml_text_run(text: str):
        """构造 ``w:r > w:t`` 文本 Run（保留首尾空格）。"""
        r = etree.Element(_q("r"))
        t = etree.SubElement(r, _q("t"))
        t.set(XML_SPACE, "preserve")
        t.text = text
        return r

    def _process_all_omml(self) -> int:
        """把文档中全部 OMML 原生公式替换为 LaTeX 文本。

        - 行内公式 ``m:oMath`` 原位替换为 ``$...$`` 文本 Run；
        - 显示公式 ``m:oMathPara``：位于 ``w:p`` 内时原位替换为
          ``$$...$$`` 文本 Run（``w:p`` 不能嵌套 ``w:p``，否则 Word
          无法打开）；位于 body 等块级容器时替换为独立段落；
        - 嵌套在其他公式内的 ``m:oMath`` 不单独处理（随外层整体转换）；
        - 转换失败的公式保留原节点不动。

        :return: 成功替换的公式数量
        """
        M_MATH, M_PARA, omml_doc_to_latex, serializable = self._load_omml_fn()
        root = self._doc.element

        # 快照目标节点：oMathPara 整体替换；oMath 仅处理顶层
        # （祖先中无 oMathPara / oMath，避免重复处理或破坏嵌套子公式）
        targets: list[tuple] = [(p, True) for p in root.iter(M_PARA)]
        for om in root.iter(M_MATH):
            if any(a.tag in (M_PARA, M_MATH) for a in om.iterancestors()):
                continue
            targets.append((om, False))

        count = 0
        for node, is_display in targets:
            parent = node.getparent()
            if parent is None:
                continue  # 已随上层 oMathPara 替换脱离文档
            try:
                latex = omml_doc_to_latex(serializable(node), display=False)
            except Exception as e:
                print(f"  ! OMML 公式转换失败，保留原节点: {type(e).__name__}: {e}")
                continue
            if not latex:
                continue

            if is_display:
                if parent.tag == _q("p"):
                    # oMathPara 位于 w:p 内：原位替换为 $$...$$ 文本 Run
                    parent.replace(node, self._make_omml_text_run(f"$${latex}$$"))
                else:
                    # body 等块级容器：替换为仅含 $$...$$ 的独立段落
                    new_p = etree.Element(_q("p"))
                    new_p.append(self._make_omml_text_run(f"$${latex}$$"))
                    parent.replace(node, new_p)
            else:
                # 行内公式：原位替换为 $...$ 文本 Run
                parent.replace(node, self._make_omml_text_run(f"${latex}$"))
            count += 1
        return count


# ============================ 测试 ============================
if __name__ == "__main__":
    src_dir = Path(__file__).resolve().parent
    docx_path = src_dir / "test.docx"
    out_path = src_dir / "test_all.docx"

    print("=" * 60)
    print(f"【测试】test.docx — EQ 域 + MathType + 公式图片 + OMML 公式 + 键盘公式 + 上/下标")
    print("=" * 60)
    if not docx_path.exists():
        print(f"  ✗ 文件不存在: {docx_path}")
        sys.exit(1)

    try:
        converter = KeyboardFormulaConverter(str(docx_path))
        count = converter.convert(str(out_path))
        print(f"  转换公式数: {count}")
        print(f"  输出文件: {out_path.name}")
        from docx import Document as _Doc
        out_doc = _Doc(str(out_path))
        full_text = "\n".join(
            p.text for p in out_doc.paragraphs if p.text.strip()
        )
        print(f"  转换后文本:\n{full_text}")
    except Exception as exc:
        print(f"  ✗ 异常: {exc}")
        sys.exit(1)
