# -*- coding: utf-8 -*-
"""updownFormula2LaTex.py — Word 上标/下标格式公式转 LaTeX 并写回

处理用 Word **字体格式（上标/下标）** 排版的数学公式：这类公式不是 OMML
公式对象，也不是图片/MathType，而是普通文本 Run 通过 ``w:vertAlign``
（superscript / subscript）排版出来的，例如 ``a`` + 下标 ``n``、``q`` +
上标 ``7``、连续上标 ``n`` ``－`` ``1`` 组成的 ``q^{n-1}``。

转换规则：
- 以"含 CJK 汉字/中文标点的 Run"和"图片/OLE 对象 Run"为边界切分公式区间；
- 区间内必须至少包含一个上标或下标 Run，否则视为普通文本不动；
- 普通 Run 文本原样保留（全角字符/数学符号做 LaTeX 映射）；
- 连续的同类型上标（或下标）Run 合并为一个 ``^{...}`` / ``_{...}`` 组；
- 转换结果以 ``$...$`` 包裹写回，替换原区间内的 Run。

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

# CJK 汉字
_CJK_IDEOGRAPH = re.compile(r"[\u4e00-\u9fff]")
# 中文标点（出现即视为中文文本，作为公式区间边界）
_CHINESE_PUNCT = set("，。、；：？！…—【】《》“”‘’「」（）")

# 非全角的 Unicode 数学符号 → LaTeX 命令（命令后补空格以分隔后续字母）
# 全角 ASCII（＝－＋０-９Ａ-Ｚ 等）由 _map_math_text 按码位统一转换。
_MATH_SYMBOL_MAP = {
    "×": r"\times ",
    "·": r"\cdot ",
    "÷": r"\div ",
    "≤": r"\le ",
    "≥": r"\ge ",
    "≠": r"\ne ",
    "≈": r"\approx ",
    "±": r"\pm ",
    "∞": r"\infty ",
    "∈": r"\in ",
    "√": r"\surd ",
    "π": r"\pi ",
    "α": r"\alpha ",
    "β": r"\beta ",
    "γ": r"\gamma ",
    "θ": r"\theta ",
    "Δ": r"\Delta ",
    "∑": r"\sum ",
}


def _q(tag: str) -> str:
    """构造 w: 命名空间限定标签。"""
    return f"{{{W}}}{tag}"


def _map_math_text(text: str) -> str:
    """将数学文本中的全角字符/Unicode 数学符号映射为 LaTeX 写法。

    - 全角 ASCII（U+FF01–U+FF5E）按码位偏移还原为半角（含 ``＝``→``=``、
      ``－``→``-``、全角数字字母等）；
    - 其余常见数学符号（``×``、``·``、``≤`` 等）按映射表替换。
    """
    out: list[str] = []
    for ch in text:
        if ch in _MATH_SYMBOL_MAP:
            out.append(_MATH_SYMBOL_MAP[ch])
        elif ch == "\u3000":
            # 全角空格 → 普通空格（数学模式中忽略，仅作分隔）
            out.append(" ")
        elif "！" <= ch <= "～":
            # 全角 ASCII → 半角（｛ → { 等）
            ch = chr(ord(ch) - 0xFEE0)
            out.append(_escape_brace(ch))
        else:
            out.append(_escape_brace(ch))
    return "".join(out)


def _escape_brace(ch: str) -> str:
    """字面花括号转义为可见的 ``\\{`` / ``\\}``（数学模式中裸花括号不可见）。"""
    if ch == "{":
        return r"\{"
    if ch == "}":
        return r"\}"
    return ch


class UpDownFormulaConverter:
    """Word 上标/下标格式公式转 LaTeX 转换器。

    使用方式::

        converter = UpDownFormulaConverter("input.docx")
        count = converter.convert("output.docx")
        print(f"转换了 {count} 处公式")

    :param docx_path: 输入 docx 文件路径
    :raises FileNotFoundError: 文件不存在
    """

    def __init__(self, docx_path: Union[str, Path]):
        self.docx_path = Path(docx_path)
        if not self.docx_path.exists():
            raise FileNotFoundError(f"文件不存在: {self.docx_path}")
        self._doc = None

    # ======================== 公开接口 ========================
    def convert(self, output_path: Union[str, Path]) -> int:
        """转换文档中所有上标/下标格式公式为 LaTeX 文本并保存。

        :param output_path: 输出 docx 路径
        :return: 成功转换的公式数量
        """
        doc = Document(str(self.docx_path))
        count = self.process_document(doc)
        doc.save(str(output_path))
        return count

    def process_document(self, doc: Any) -> int:
        """在已打开的 ``Document`` 上就地转换所有上下标公式（供多源管线复用）。

        :param doc: ``docx.Document`` 实例（会被就地修改）
        :return: 成功转换的公式数量
        """
        total = 0
        for para in doc.paragraphs:
            total += self._process_paragraph(para._element)

        # 表格单元格内的段落也处理
        for tbl in doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        total += self._process_paragraph(para._element)
        return total

    # ======================== Run 信息提取 ========================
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

    # ======================== 段落处理 ========================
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
                # 已被其他转换器（EQ/MathType/图片/键盘）转为 $...$，作为区间边界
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

        # 从后往前替换，避免元素变动影响（这里按元素引用替换，顺序不敏感）
        for members in spans:
            latex = self._build_latex(items, members)
            if not latex.strip():
                continue
            self._replace_span(para_elem, items, members, f"${latex}$")
        return len(spans)

    # ======================== LaTeX 构造 ========================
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

    # ======================== Run 替换 ========================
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

        :param para_elem: ``w:p`` 父元素
        :param items: 段落 Run 分类列表
        :param members: 区间内非空 Run 的下标
        :param new_text: 替换文本（含 ``$...$``）
        """
        first_run = items[members[0]][0]
        insert_idx = list(para_elem).index(first_run)

        new_r = etree.Element(_q("r"))
        # 复制首个 Run 的字符格式，保持字体一致
        rpr = first_run.find(_q("rPr"))
        if rpr is not None:
            new_r.append(copy.deepcopy(rpr))
        new_t = etree.SubElement(new_r, _q("t"))
        new_t.set(XML_SPACE, "preserve")
        new_t.text = new_text

        para_elem.insert(insert_idx, new_r)
        para_elem.remove(first_run)
        for idx in members[1:]:
            para_elem.remove(items[idx][0])


# ============================ 测试 ============================
if __name__ == "__main__":
    src_dir = Path(__file__).resolve().parent
    docx_path = src_dir / "test.docx"
    out_path = src_dir / "test_updown_out.docx"

    print("=" * 60)
    print("【测试】上标/下标公式 — test.docx")
    print("=" * 60)
    if not docx_path.exists():
        print(f"  ✗ 文件不存在: {docx_path}")
        sys.exit(1)

    try:
        converter = UpDownFormulaConverter(str(docx_path))
        count = converter.convert(str(out_path))
        print(f"  转换公式数: {count}")
        print(f"  输出文件: {out_path.name}")
        from docx import Document as _Doc
        out_doc = _Doc(str(out_path))
        d = chr(36)
        print("  --- 含 $ 公式的段落 ---")
        for p in out_doc.paragraphs:
            if d in p.text and p.text.strip():
                print("  " + repr(p.text.strip()[:120]))
    except Exception as exc:
        print(f"  ✗ 异常: {type(exc).__name__}: {exc}")
        sys.exit(1)
