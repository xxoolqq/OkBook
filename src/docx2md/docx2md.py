# -*- coding: utf-8 -*-
r"""docx2md.py — 使用 markitdown 将 docx 转为 Markdown，并还原自定义扩展语法

markitdown（mammoth → HTML → markdownify）负责通用结构（标题、列表、
表格、引用、代码块、OMML 公式 → ``$...$`` 等）；本脚本在其前后各加
一层，还原 md_extensions 九套扩展在 docx 中的产物：

==============  ============================================  ==================
扩展            docx 识别特征                                 还原语法
==============  ============================================  ==================
A 着重号        run ``rPr/w:em``                               ``@.内容.@``
B 上方拼音      ``w:ruby``（rt + rubyBase）                    ``汉字(拼音)``
B2 同行拼音     run Segoe UI + 10pt + #666666（含前置间隙）    ``汉字[拼音]``
C 上下标        run ``rPr/w:vertAlign``                        ``_{x}`` / ``^{x}``
D 图片样式      ``w:drawing`` blip + extent / jc / B/S/R       ``![a#w#h#..](u)``
E 带圈序号      drawing ``docPr name=circledSup*``             ``字^{12}``
F 田字格        drawing ``docPr name=tianziGrid``              ``++内容++``
G 子块/分栏     无样式单 row 表格（tblCellSpacing 等）          ``@box`` / ``@@cols``
H 字体样式      run 显式非默认 rFonts/sz（行内/连续段落）       ``{= .. : x}`` / :::
==============  ============================================  ==================

原理（PUA 标记桥接）
--------------------
mammoth 不认识上述自定义 XML，直接转换会整段丢失（w:ruby、w:drawing
形状）或丢样式（w:em、vertAlign）。因此：

1. **XML 预处理**（lxml）：把自定义结构就地替换/包裹为只含 Unicode
   私用区（PUA, U+E000/U+E001）标记的普通 ``w:r`` 文本，标记类型与
   载荷索引记录在 Python 侧；columns 表格展平为 marker 段落。
2. **主链路**：重新打包的 docx 交给 markitdown 原生 DocxConverter。
   PUA 字符与 ASCII 字母数字不被 HTML/Markdown 转义，原样透传。
3. **后处理**：栈式扫描还原行内标记（允许任意嵌套），行级递归重组
   块级标记（font 容器 / 子块 / 分栏）。

图片输出遵循 settings.json 的 ``enable_typora_image_base64`` /
``image_path``（与 word2md.py 一致）。

用法
----
    python docx2md.py 输入.docx 输出.md
    python docx2md.py 文件1.docx 文件2.docx -d 输出目录
    python docx2md.py 某目录 -d 输出目录      # 递归
"""

from __future__ import annotations

import argparse
import base64
import io
import mimetypes
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

# 项目内模块（src 在 sys.path）
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
try:
    from settings import Enable_Typora_Image_Base64, Image_Path
except Exception:  # settings 缺失时的兜底
    Enable_Typora_Image_Base64 = True
    Image_Path = r"D:\Data\TyporaImages"

# ============================ 命名空间 =====================================

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


# ============================ PUA 标记 =====================================
#
# 标记文本：M0 + 类型字母 + 序号(ASCII 数字)   —— 开
#           M1 + 类型字母 + 序号              —— 闭
# 原子标记 = 开闭相邻（载荷全部存在 payloads[idx]，标记间无内容）。

M0 = "\uE000"
M1 = "\uE001"
# 序号终止符：防止 (\d+) 贪婪吞掉紧邻标记的数字内容（如 M0U0 后紧跟 "3"）
M2 = "\uE002"
# 反斜杠保护符：markdownify 会把 "\[""\^" 等反转义为字面字符，
# 预处理把 w:t 中的 "\" 替换为 M3，最终还原阶段换回
M3 = "\uE003"

# 行内类型：A=着重号 U=下标 V=上标 R=ruby B2=pinyin E=带圈 T=田字
#           I=图片 F=font 行内 G=行内代码
# 块类型：K=font 容器（行内还原阶段原样保留，行级处理）
#         L=分栏 N=子块 C=代码围栏
INLINE_KINDS = set("AUVRPETIFG")
BLOCK_KINDS = set("KLNC")

_MARK_RE = re.compile(f"[{M0}{M1}]([A-Z])(\\d+){M2}")

# markdocx 正文默认值（styles.py）；与之一致的显式属性视为"未排版"
_FONT_BODY = "Times New Roman"
_SIZE_BODY_HALF_PT = "24"
# 特殊用途字体：不参与 H 字体分组（行内代码 Consolas、B2 拼音 Segoe UI）
_SPECIAL_FONTS = {"Consolas", "Segoe UI"}
# code_renderer.py：代码围栏段落底纹色
_CODE_FENCE_FILL = "F8F8F8"

# D 扩展视觉样式
_EMU_PER_PX = 9525
_BORDER_COLOR = "DDDDDD"
_BORDER_W = "12700"  # 1pt
_SHADOW_BLUR = "101600"

# ============================ 拼音带调 → 数字声调 ==========================

_TONE_BACK: dict[str, tuple[str, str]] = {}
for _plain, _marks in {
    "a": "āáǎà", "e": "ēéěè", "i": "īíǐì",
    "o": "ōóǒò", "u": "ūúǔù", "ü": "ǖǘǚǜ",
}.items():
    for _i, _ch in enumerate(_marks):
        _TONE_BACK[_ch] = (_plain, str(_i + 1))


def untone_pinyin(text: str) -> str:
    """带调拼音（docx 实际存储）→ 数字声调源码形式。

    ``xiuhuà`` → ``xiuhua4``。多音节在 docx 中统一以空格分音节存储
    （连写 ``san1jin4`` 与空格 ``san1 jin4`` 两种源码写法正向渲染
    结果相同，此差异不可逆），故逆向忠实保留空格分隔；
    轻声（无调号）不追加数字。
    """
    out_syllables: list[str] = []
    for syl in text.split(" "):
        tone = ""
        base: list[str] = []
        for ch in syl:
            if ch in _TONE_BACK:
                plain, t = _TONE_BACK[ch]
                base.append(plain)
                tone = t
            else:
                base.append(ch)
        base_str = "".join(base).replace("ü", "v")
        if base_str:
            out_syllables.append(base_str + tone)
    return " ".join(out_syllables)


# ============================ XML 小工具 ===================================

def _el_text(el) -> str:
    """元素内所有 w:t 文本拼接。"""
    return "".join(t.text or "" for t in el.iter(_qn(_W, "t")))


def _make_run(text: str, model_rpr=None) -> etree._Element:
    """构造只含指定文本的 w:r（可复制一个 rPr 模型，如 w:em 成员身份）。"""
    r = etree.Element(_qn(_W, "r"))
    if model_rpr is not None:
        r.append(etree.fromstring(etree.tostring(model_rpr)))
    t = etree.SubElement(r, _qn(_W, "t"))
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    return r


def _rpr(r_el):
    return r_el.find(_qn(_W, "rPr"))


def _has_em(r_el) -> bool:
    pr = _rpr(r_el)
    return pr is not None and pr.find(_qn(_W, "em")) is not None


def _vert_align(r_el) -> str | None:
    pr = _rpr(r_el)
    if pr is None:
        return None
    va = pr.find(_qn(_W, "vertAlign"))
    if va is None:
        return None
    val = va.get(_qn(_W, "val"))
    return val if val in ("subscript", "superscript") else None


def _is_marker_run(r_el) -> bool:
    """本脚本注入的 PUA 标记 run（w:t 文本以 M0/M1 开头）。"""
    txt = _el_text(r_el)
    return bool(txt) and txt[0] in (M0, M1)


def _group_runs(runs, classify):
    """按 classify(run) 的结果划分连续同值组。

    classify 返回：

    - ``("v", value)``：组成员，连续相同 value 合并为一组；
    - ``"neutral"``：中立项（图形原子标记），穿透并归入相邻同值组
      （前后均无组则游离丢弃）；
    - ``"break"``：强断组（普通文本/其他标记），关闭当前组，
      两侧同值也不合并。

    :return: ``[(value, [runs]), ...]``
    """
    groups: list[list] = []
    current = None          # [value, members]
    pending: list = []      # 等待归属的中立项
    for r in runs:
        kind = classify(r)
        if kind == "neutral":
            pending.append(r)
            continue
        if kind == "break":
            # 中立项与后续被普通项隔断，游离（元素本身留在原位，不包标记）
            if current is not None:
                groups.append(current)
                current = None
            pending = []
            continue
        value = kind[1]
        if current is None:
            # 新组：前侧中立项游离（无法确认属于本组）
            current = [value, [r]]
        elif current[0] == value:
            # 同值延续：前后夹着的中立项穿透进本组
            current[1].extend(pending)
            current[1].append(r)
        else:
            groups.append(current)
            current = [value, [r]]
        pending = []
    if current is not None:
        groups.append(current)
    return [(v, members) for v, members in groups if members]


# ============================ docx 预处理重写器 =============================

class DocxRewriter:
    """把自定义扩展的 docx 结构重写为 PUA 标记 run / 标记段落。

    使用方式::

        rw = DocxRewriter(docx_path)
        buf = rw.rewrite()          # 重打包后的 docx BytesIO
        # markitdown 转换后：
        md = restore_inline(md, rw.payloads, rw.image_store)
        md = restore_blocks(md)
    """

    def __init__(self, docx_path: str | Path):
        self.docx_path = Path(docx_path)
        with zipfile.ZipFile(self.docx_path) as z:
            self.files = {n: z.read(n) for n in z.namelist()}
        self.root = etree.fromstring(self.files["word/document.xml"])
        self.body = self.root.find(_qn(_W, "body"))
        self.payloads: list[dict] = []
        # rel_id -> (target 文件名, bytes, mime)
        self.image_store: dict[str, tuple[str, bytes, str]] = {}
        self._parse_rels()
        self._collect_images()

    # ---------- payloads / markers ----------

    def _add_payload(self, payload: dict) -> int:
        self.payloads.append(payload)
        return len(self.payloads) - 1

    def _atom(self, kind: str, payload: dict, model_rpr=None) -> etree._Element:
        """原子标记 run（开闭相邻）。"""
        idx = self._add_payload(payload)
        return _make_run(
            f"{M0}{kind}{idx}{M2}{M1}{kind}{idx}{M2}", model_rpr)

    def _marks(self, kind: str, payload: dict) -> tuple[str, str, int]:
        idx = self._add_payload(payload)
        return f"{M0}{kind}{idx}{M2}", f"{M1}{kind}{idx}{M2}", idx

    # ---------- rels / 图片资源 ----------

    def _parse_rels(self) -> None:
        self.rels: dict[str, str] = {}
        try:
            rels_xml = self.files["word/_rels/document.xml.rels"]
        except KeyError:
            return
        root = etree.fromstring(rels_xml)
        for rel in root.iter(_qn(_REL, "Relationship")):
            self.rels[rel.get("Id")] = rel.get("Target", "")

    def _collect_images(self) -> None:
        """预读全部图片关系（rId → 文件名/字节/MIME），供还原期取用。"""
        for rid, target in self.rels.items():
            if target.startswith("http"):
                continue
            # Target 相对 word/（惯例 media/imageN.png）
            parts = [p for p in target.replace("\\", "/").split("/") if p not in ("", "..")]
            # 去掉可能的 word/ 前缀
            if parts and parts[0] == "word":
                parts = parts[1:]
            key = "word/" + "/".join(parts)
            data = self.files.get(key)
            if data is None:
                continue
            name = parts[-1]
            mime = mimetypes.guess_type(name)[0] or "image/png"
            self.image_store[rid] = (name, data, mime)

    # ---------- 总入口 ----------

    def _protect_backslashes(self) -> None:
        """把所有 w:t 中的字面反斜杠替换为 PUA 保护符（M3）。

        OMML 公式文本在 m:t 命名空间，不受影响；marker 文本本身不含 "\\"。
        """
        for t in self.root.iter(_qn(_W, "t")):
            if t.text and "\\" in t.text:
                t.text = t.text.replace("\\", M3)

    def rewrite(self) -> io.BytesIO:
        # 0) 保护字面反斜杠（markdownify 会反转义 \[ \^ 等 Markdown 转义）
        self._protect_backslashes()
        # 1) columns 表格展平为 marker 段落 + 原段落（先于一切）
        self._flatten_columns()
        # 1.5) 代码围栏单段落（shd + w:br 多行）展平为 C marker + 逐行段落
        self._flatten_code_fences()
        # 2) 所有段落先做原子替换（ruby/drawing/pinyin），避免 rt 小字号、
        #    txbxContent run 等干扰后续字体/区段判定
        for p in list(self.body.iter(_qn(_W, "p"))):
            if any(a.tag == _qn(_W, "txbxContent") for a in p.iterancestors()):
                continue
            self._replace_atoms(p)
        # 3) font 块容器分组
        self._group_font_blocks()
        # 4) 逐段落行内区段包裹（em / 上下标 / font 行内）
        for p in list(self.body.iter(_qn(_W, "p"))):
            if any(a.tag == _qn(_W, "txbxContent") for a in p.iterancestors()):
                continue
            self._wrap_inline(p, lambda r: "em" if _has_em(r) else None,
                              "A", lambda: {})
            self._wrap_inline(p, _vert_align_kind, "V",
                              lambda: {},
                              type_map={"superscript": "V", "subscript": "U"})
            # 行内代码（Consolas）优先于 font span 包裹
            self._wrap_inline(p, _code_run_kind, "G", lambda: {})
            self._wrap_font_spans(p)
        return self._repack()

    def _repack(self) -> io.BytesIO:
        new_xml = etree.tostring(
            self.root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        self.files["word/document.xml"] = new_xml
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in self.files.items():
                zout.writestr(name, data)
        buf.seek(0)
        return buf

    # ---------- G：columns 表格展平 ----------

    @staticmethod
    def _grid_spec(grid_cols: list[str], n_cells: int) -> str:
        nums = [int(x) for x in grid_cols]
        if len(nums) != n_cells:
            return str(n_cells)
        if len(set(nums)) == 1:
            return str(n_cells)
        # 比例：gcd 约分（规约支持 a:b）
        from math import gcd

        g = 0
        for x in nums:
            g = gcd(g, x)
        if g:
            nums = [x // g for x in nums]
        return ":".join(str(x) for x in nums)

    @staticmethod
    def _cell_boxed(tc) -> bool:
        borders = tc.find(f"{_qn(_W, 'tcPr')}/{_qn(_W, 'tcBorders')}")
        if borders is None:
            return False
        top = borders.find(_qn(_W, "top"))
        if top is None:
            return False
        return top.get(_qn(_W, "val")) != "nil"

    @staticmethod
    def _cell_align(tc) -> str:
        jcs: list[str] = []
        for p in tc.findall(_qn(_W, "p")):
            jc = p.find(f"{_qn(_W, 'pPr')}/{_qn(_W, 'jc')}")
            if jc is not None:
                jcs.append(jc.get(_qn(_W, "val")) or "left")
        if jcs and len(set(jcs)) == 1:
            return jcs[0]
        return "left"

    def _marker_pair(self, kind: str, payload: dict):
        """块级起止 marker：独占段的单开 + 单闭，共享一个 payload/序号。"""
        om, cm, _ = self._marks(kind, payload)
        sp = etree.Element(_qn(_W, "p"))
        sp.append(_make_run(om))
        ep = etree.Element(_qn(_W, "p"))
        ep.append(_make_run(cm))
        return sp, ep

    def _flatten_columns(self) -> None:
        for tbl in list(self.body.findall(_qn(_W, "tbl"))):
            pr = tbl.find(_qn(_W, "tblPr"))
            if pr is None or pr.find(_qn(_W, "tblStyle")) is not None:
                continue
            rows = tbl.findall(_qn(_W, "tr"))
            if len(rows) != 1:
                continue
            cells = rows[0].findall(_qn(_W, "tc"))
            if not cells:
                continue
            grid_cols = [g.get(_qn(_W, "w")) for g in tbl.iter(_qn(_W, "gridCol"))]
            spacing = pr.find(_qn(_W, "tblCellSpacing"))
            is_cols = spacing is not None

            insert_nodes: list[etree._Element] = []
            lend = None
            if is_cols:
                spec = self._grid_spec(grid_cols, len(cells))
                sp, lend = self._marker_pair("L", {"spec": spec})
                insert_nodes.append(sp)
            for tc in cells:
                boxed = self._cell_boxed(tc)
                align = self._cell_align(tc)
                sp, ep = self._marker_pair(
                    "N", {"boxed": boxed, "align": align})
                insert_nodes.append(sp)
                for child in list(tc):
                    if child.tag == _qn(_W, "tcPr"):
                        continue
                    insert_nodes.append(child)  # w:p 等原样移动
                # 本列结束标记紧跟本列内容——列之间是并列兄弟而非嵌套
                insert_nodes.append(ep)
            if lend is not None:
                insert_nodes.append(lend)

            for node in insert_nodes:
                tbl.addprevious(node)
            tbl.getparent().remove(tbl)

    # ---------- 代码围栏展平 ----------

    @staticmethod
    def _is_code_fence(p) -> bool:
        ppr = p.find(_qn(_W, "pPr"))
        if ppr is None:
            return False
        shd = ppr.find(_qn(_W, "shd"))
        if shd is None:
            return False
        return (shd.get(_qn(_W, "fill")) or "").upper() == _CODE_FENCE_FILL

    @staticmethod
    def _fence_text_lines(p) -> list[str]:
        """按文档顺序收集 w:t 文本与 w:br/w:cr 软换行，切为代码行。"""
        parts: list[str] = []
        for el in p.iter():
            if el.tag == _qn(_W, "t"):
                parts.append(el.text or "")
            elif el.tag in (_qn(_W, "br"), _qn(_W, "cr")):
                parts.append("\n")
        return "".join(parts).split("\n")

    def _flatten_code_fences(self) -> None:
        for p in list(self.body.findall(_qn(_W, "p"))):
            if not self._is_code_fence(p):
                continue
            lines = self._fence_text_lines(p)
            sp, ep = self._marker_pair("C", {})
            # 代码行放在同一段落内以 w:br 连接——markitdown 输出为单个
            # md 行（br → \n），避免独立段落产生的段间空行
            cp = etree.Element(_qn(_W, "p"))
            for n, text in enumerate(lines):
                if n:
                    br_run = etree.SubElement(cp, _qn(_W, "r"))
                    etree.SubElement(br_run, _qn(_W, "br"))
                cp.append(_make_run(text))
            p.addprevious(sp)
            p.addprevious(cp)
            p.addprevious(ep)
            p.getparent().remove(p)

    # ---------- H：font 块容器 ----------

    @staticmethod
    def _para_runs(p):
        """段落可见 run（排除 txbxContent 残留；drawing run 不参与字体判定）。"""
        out = []
        for r in p.iter(_qn(_W, "r")):
            if any(a.tag == _qn(_W, "txbxContent") for a in r.iterancestors()):
                continue
            if r.find(_qn(_W, "drawing")) is not None:
                continue
            out.append(r)
        return out

    def _para_font_key(self, p):
        """段落级 (family, size_half_pt)。

        块判据：段内**所有**参与判定的可见 run（排除标记、特殊字体 run）
        都显式使用同一非默认字体/字号——区别于只覆盖部分 run 的行内 span。
        """
        fams: set[str] = set()
        sizes: set[str] = set()
        total = fam_hits = size_hits = 0
        for r in self._para_runs(p):
            if _is_marker_run(r) or not _el_text(r):
                continue
            if self._is_pinyin_gap_run(r):
                continue
            pr = _rpr(r)
            special = False
            fam = None
            size = None
            if pr is not None:
                rf = pr.find(_qn(_W, "rFonts"))
                if rf is not None:
                    v = rf.get(_qn(_W, "ascii"))
                    if v in _SPECIAL_FONTS:
                        special = True
                    elif v and v != _FONT_BODY:
                        fam = v
                if not special:
                    sz = pr.find(_qn(_W, "sz"))
                    if sz is not None:
                        sv = sz.get(_qn(_W, "val"))
                        if sv and sv != _SIZE_BODY_HALF_PT:
                            size = sv
            if special:
                # 代码/拼音 run 的字体字号是用途自带的，不参与块判定
                continue
            total += 1
            if fam is not None:
                fams.add(fam)
                fam_hits += 1
            if size is not None:
                sizes.add(size)
                size_hits += 1
        fam = (next(iter(fams)) if len(fams) == 1 and fam_hits == total
               else None)
        size = (next(iter(sizes)) if len(sizes) == 1 and size_hits == total
                else None)
        return fam, size

    @staticmethod
    def _para_align(p) -> str | None:
        jc = p.find(f"{_qn(_W, 'pPr')}/{_qn(_W, 'jc')}")
        if jc is None:
            return None
        v = jc.get(_qn(_W, "val"))
        return v if v in ("left", "center", "right", "both") else None

    @staticmethod
    def _is_heading(p) -> bool:
        ps = p.find(f"{_qn(_W, 'pPr')}/{_qn(_W, 'pStyle')}")
        return ps is not None and (ps.get(_qn(_W, "val")) or "").lower().startswith(
            "heading")

    def _group_font_blocks(self) -> None:
        children = [c for c in self.body if isinstance(c.tag, str)]
        i = 0
        while i < len(children):
            p = children[i]
            if p.tag != _qn(_W, "p") or _is_marker_run_in_para(p) \
                    or self._is_heading(p):
                i += 1
                continue
            fam, size = self._para_font_key(p)
            if fam is None and size is None:
                i += 1
                continue
            # 向后收集同 key 连续段落
            j = i + 1
            aligns = [self._para_align(p)]
            while j < len(children):
                q_ = children[j]
                if q_.tag != _qn(_W, "p"):
                    break
                if _is_marker_run_in_para(q_) or self._is_heading(q_):
                    break
                f2, s2 = self._para_font_key(q_)
                if f2 != fam or s2 != size:
                    break
                aligns.append(self._para_align(q_))
                j += 1
            attrs = self._font_attrs(fam, size)
            align = aligns[0] if len(set(aligns)) == 1 and aligns[0] not in (
                None, "left") else None
            if align:
                attrs["align"] = {"both": "justify"}.get(align, align)
            start, end = self._marker_pair("K", {"attrs": attrs})
            p.addprevious(start)
            children[j - 1].addnext(end)
            # children 列表过期，重建后跳过本组
            children = [c for c in self.body if isinstance(c.tag, str)]
            i = children.index(end) + 1

    @staticmethod
    def _font_attrs(fam: str | None, size_half: str | None) -> dict:
        attrs: dict = {}
        if fam:
            attrs["family"] = fam
        if size_half:
            pt = int(size_half) / 2
            attrs["size"] = (f"{pt:g}pt")
        return attrs

    # ---------- 段落行内重写 ----------

    # ---- 3.1 原子替换 ----

    def _replace_atoms(self, p) -> None:
        # ruby：w:p 直接子级 w:ruby
        for ruby in list(p.findall(_qn(_W, "ruby"))):
            self._replace_ruby(p, ruby)
        # drawing / B2 拼音：按 run 扫描（drawing run 与 py run 均为普通 w:r）
        for r in list(self._all_runs(p)):
            par = r.getparent()
            if par is not p and not self._under_hyperlink(r, p):
                continue
            drawing = r.find(_qn(_W, "drawing"))
            if drawing is not None:
                self._replace_drawing(p, r, drawing)
                continue
            if self._is_pinyin_run(r) and _el_text(r).strip():
                self._replace_pinyin(p, r)

    @staticmethod
    def _all_runs(p):
        return [r for r in p.iter(_qn(_W, "r"))
                if not any(a.tag == _qn(_W, "txbxContent")
                           for a in r.iterancestors())]

    @staticmethod
    def _under_hyperlink(r, p) -> bool:
        par = r.getparent()
        return par is not None and par.tag == _qn(_W, "hyperlink") \
            and par.getparent() is p

    def _replace_ruby(self, p, ruby) -> None:
        rt_el = ruby.find(_qn(_W, "rt"))
        base_el = ruby.find(_qn(_W, "rubyBase"))
        pinyin = untone_pinyin(_el_text(rt_el).strip()) if rt_el is not None else ""
        base = _el_text(base_el) if base_el is not None else ""
        # em 成员身份：rubyBase 任一 run 带 w:em
        model_em = None
        if base_el is not None:
            for r in base_el.iter(_qn(_W, "r")):
                if _has_em(r):
                    model_em = _rpr(r)
                    break
        marker = self._atom("R", {"base": base, "pinyin": pinyin}, model_em)
        ruby.addprevious(marker)
        ruby.getparent().remove(ruby)

    def _replace_drawing(self, p, r, drawing) -> None:
        doc_pr = drawing.find(f".//{_qn(_WP, 'docPr')}")
        name = doc_pr.get("name", "") if doc_pr is not None else ""

        if name.startswith("circledSup"):
            num = ""
            for t in drawing.iter(_qn(_W, "t")):
                num += t.text or ""
            r.addprevious(self._atom("E", {"num": num}))
            r.getparent().remove(r)
            return

        if name == "tianziGrid":
            text = "".join(t.text or "" for t in drawing.iter(_qn(_W, "t")))
            r.addprevious(self._atom("T", {"text": text}))
            r.getparent().remove(r)
            return

        # 普通图片（pic:blip）
        blip = drawing.find(f".//{_qn(_A, 'blip')}")
        rid = blip.get(_qn(_R, "embed")) if blip is not None else None
        if rid is None:
            # 非图片且非已知形状：无法还原，移除避免 mammoth 噪音
            r.getparent().remove(r)
            return

        extent = drawing.find(f"{_qn(_WP, 'inline')}/{_qn(_WP, 'extent')}")
        if extent is None:
            extent = drawing.find(f"{_qn(_WP, 'anchor')}/{_qn(_WP, 'extent')}")
        cx = int(extent.get("cx")) if extent is not None else None
        cy = int(extent.get("cy")) if extent is not None else None

        sp_pr = drawing.find(f".//{_qn(_PIC, 'spPr')}")
        if sp_pr is None:
            # 形状（非 pic）场景回退到 a:spPr
            sp_pr = drawing.find(f".//{_qn(_A, 'spPr')}")
        border = shadow = radius = False
        if sp_pr is not None:
            ln = sp_pr.find(_qn(_A, "ln"))
            if ln is not None:
                clr = ln.find(f".//{_qn(_A, 'srgbClr')}")
                border = clr is not None and clr.get("val", "").upper() == _BORDER_COLOR
            shadow = sp_pr.find(
                f"{_qn(_A, 'effectLst')}/{_qn(_A, 'outerShdw')}") is not None
            geom = sp_pr.find(_qn(_A, "prstGeom"))
            radius = geom is not None and geom.get("prst") == "roundRect"

        align = None
        jc = p.find(f"{_qn(_W, 'pPr')}/{_qn(_W, 'jc')}")
        if jc is not None:
            av = jc.get(_qn(_W, "val"))
            if av in ("left", "center", "right"):
                align = av

        alt, caption_p = self._take_caption(p, align)

        payload = {
            "rid": rid, "cx": cx, "cy": cy, "align": align,
            "border": border, "shadow": shadow, "radius": radius,
            "alt": alt,
        }
        r.addprevious(self._atom("I", payload))
        r.getparent().remove(r)
        if caption_p is not None and not _el_text(caption_p).strip():
            # 已掏空的题注段保留空壳（mammoth 对空段输出空），不删以免影响结构
            pass

    def _take_caption(self, p, align: str | None):
        """图片段的下一段若为题注（居中斜体 9pt #666），取其文本并掏空。"""
        nxt = p.getnext()
        while nxt is not None and not isinstance(nxt.tag, str):
            nxt = nxt.getnext()
        if nxt is None or nxt.tag != _qn(_W, "p"):
            return "", None
        jc = nxt.find(f"{_qn(_W, 'pPr')}/{_qn(_W, 'jc')}")
        if jc is None or jc.get(_qn(_W, "val")) != "center":
            return "", None
        runs = [r for r in nxt.iter(_qn(_W, "r"))
                if not any(a.tag == _qn(_W, "txbxContent")
                           for a in r.iterancestors())]
        if not runs:
            return "", None
        for r in runs:
            pr = _rpr(r)
            if pr is None or pr.find(_qn(_W, "i")) is None:
                return "", None
            sz = pr.find(_qn(_W, "sz"))
            color = pr.find(_qn(_W, "color"))
            if sz is None or sz.get(_qn(_W, "val")) != "18":
                return "", None
            if color is None or color.get(_qn(_W, "val")) != "666666":
                return "", None
        alt = "".join(_el_text(r) for r in runs)
        for r in runs:
            r.getparent().remove(r)
        return alt, nxt

    @staticmethod
    def _is_pinyin_run(r) -> bool:
        pr = _rpr(r)
        if pr is None:
            return False
        rf = pr.find(_qn(_W, "rFonts"))
        sz = pr.find(_qn(_W, "sz"))
        color = pr.find(_qn(_W, "color"))
        return (
            rf is not None and rf.get(_qn(_W, "ascii")) == "Segoe UI"
            and sz is not None and sz.get(_qn(_W, "val")) == "20"
            and color is not None and color.get(_qn(_W, "val")) == "666666"
        )

    @staticmethod
    def _is_pinyin_gap_run(r) -> bool:
        """B2 拼音前置间隙：纯空白 run，Segoe UI 或 10pt+灰色（rFonts 可缺）。"""
        if _el_text(r).strip():
            return False
        pr = _rpr(r)
        if pr is None:
            return False
        rf = pr.find(_qn(_W, "rFonts"))
        sz = pr.find(_qn(_W, "sz"))
        color = pr.find(_qn(_W, "color"))
        is_segoe = rf is not None and rf.get(_qn(_W, "ascii")) == "Segoe UI"
        is_small_gray = (
            sz is not None and sz.get(_qn(_W, "val")) == "20"
            and color is not None and color.get(_qn(_W, "val")) == "666666"
        )
        return is_segoe or is_small_gray

    def _replace_pinyin(self, p, r) -> None:
        # 吞掉同特征的前置间隙 run（空白）
        prev = r.getprevious()
        while prev is not None and prev.tag == _qn(_W, "r") \
                and self._is_pinyin_gap_run(prev):
            gap = prev
            prev = gap.getprevious()
            gap.getparent().remove(gap)
        pinyin = untone_pinyin(_el_text(r).strip())
        model_em = _rpr(r) if _has_em(r) else None
        r.addprevious(self._atom("P", {"pinyin": pinyin}, model_em))
        r.getparent().remove(r)

    # ---- 3.2/3.3 区段包裹（通用） ----

    def _wrap_inline(self, p, predicate, _default_kind, _payload,
                     type_map=None) -> None:
        """按 predicate(run)→组值 把连续同组 run 用成对 marker 包裹。

        分类语义见 :func:`_group_runs`；原子图形 marker（E/T/I）为中性
        项，穿透相邻同组（如 ``@.字^{12}.@`` 的圆圈数字随着重号区段）；
        普通 run 与其他标记 run 强断组。
        """
        type_map = type_map or {}

        def classify(r):
            if _is_marker_run(r):
                kind = _marker_kind(r)
                if kind in ("E", "T", "I"):
                    return "neutral"
                if kind in ("R", "P"):
                    # 拼音/带格式原子 marker 复制了原 run 的 rPr（如 w:em），
                    # 按其真实格式身份参与分组
                    v = predicate(r)
                    return ("v", v) if v else "break"
                # 区段边界 marker（A/U/V/F）：强断组
                return "break"
            v = predicate(r)
            return ("v", v) if v else "break"

        for value, members in _group_runs(self._ordered_runs(p), classify):
            kind = type_map.get(value, _default_kind)
            open_m, close_m, _ = self._marks(kind, {})
            first, last = members[0], members[-1]
            first.addprevious(_make_run(open_m))
            last.addnext(_make_run(close_m))

    def _ordered_runs(self, p):
        """p 及 p/hyperlink 下按文档序的直属 run（不进嵌套形状）。"""
        out = []

        def walk(container):
            for ch in container:
                if ch.tag == _qn(_W, "r"):
                    out.append(ch)
                elif ch.tag == _qn(_W, "hyperlink"):
                    walk(ch)

        walk(p)
        return out

    # ---- 3.4 H 行内字体 ----

    def _span_key(self, r, inherited: dict):
        """返回 (family, size) 键；特殊字体 run（代码/拼音）整体不参与。

        标记 run：R/P 携带复制的 rPr（可能含 KaiTi 等字体属性），按真实
        rPr 判定；A/U/V 等区段边界无格式，作为中立项穿透 font 组。
        """
        if _is_marker_run(r):
            if _marker_kind(r) in ("R", "P"):
                pass  # 落到下方 rPr 判定
            else:
                return "neutral"
        if self._is_pinyin_gap_run(r):
            return "break"
        pr = _rpr(r)
        fam = size = None
        special = False
        if pr is not None:
            rf = pr.find(_qn(_W, "rFonts"))
            if rf is not None:
                v = rf.get(_qn(_W, "ascii"))
                if v in _SPECIAL_FONTS:
                    special = True
                elif v and v != _FONT_BODY:
                    fam = v
            sz = pr.find(_qn(_W, "sz"))
            if sz is not None:
                v = sz.get(_qn(_W, "val"))
                if v and v != _SIZE_BODY_HALF_PT:
                    size = v
        if special:
            return "break"
        if fam == inherited.get("family"):
            fam = None
        if size and inherited.get("size"):
            inherited_half = str(round(float(inherited["size"][:-2]) * 2))
            if size == inherited_half:
                size = None
        if fam is None and size is None:
            return "break"
        return ("v", (fam, size))

    def _wrap_font_spans(self, p) -> None:
        # 继承自块容器的属性：所在 K 组
        inherited = self._inherited_font_attrs(p)

        def classify(r):
            return self._span_key(r, inherited)

        groups = _group_runs(self._ordered_runs(p), classify)
        for (fam, size_half), members in groups:
            attrs = self._font_attrs(fam, size_half)
            open_m, close_m, _ = self._marks("F", {"attrs": attrs})
            members[0].addprevious(_make_run(open_m))
            members[-1].addnext(_make_run(close_m))

    def _inherited_font_attrs(self, p) -> dict:
        """沿 body 序列维护 K marker 栈，返回包裹当前段的最近 K 块属性。"""
        stack: list[tuple[int, dict]] = []
        for el in self.body:
            if not (isinstance(el.tag, str) and el.tag == _qn(_W, "p")):
                continue
            if _is_marker_run_in_para(el):
                txt = "".join(t.text or "" for t in el.iter(_qn(_W, "t")))
                for m in _MARK_RE.finditer(txt):
                    if m.group(1) != "K":
                        continue
                    idx = int(m.group(2))
                    if m.group(0)[0] == M0:
                        pl = self.payloads[idx] if 0 <= idx < len(
                            self.payloads) else {}
                        stack.append((idx, pl.get("attrs", {})))
                    elif stack and stack[-1][0] == idx:
                        stack.pop()
            if el is p:
                return dict(stack[-1][1]) if stack else {}
        return {}


def _vert_align_kind(r) -> str | None:
    return _vert_align(r)


def _code_run_kind(r) -> str | None:
    """行内代码：rFonts ascii=Consolas。"""
    pr = _rpr(r)
    if pr is None:
        return None
    rf = pr.find(_qn(_W, "rFonts"))
    if rf is not None and rf.get(_qn(_W, "ascii")) == "Consolas":
        return "code"
    return None


def _marker_kind(r) -> str | None:
    txt = _el_text(r)
    m = _MARK_RE.match(txt)
    return m.group(1) if m else None


def _is_marker_run_in_para(p) -> bool:
    runs = [r for r in p.iter(_qn(_W, "r"))
            if not any(a.tag == _qn(_W, "txbxContent")
                       for a in r.iterancestors())]
    return bool(runs) and all(_is_marker_run(r) or not _el_text(r)
                              for r in runs) and any(_is_marker_run(r)
                                                     for r in runs)


# ============================ markitdown 主链路 =============================

def _run_markitdown(docx_buf) -> str:
    from markitdown.converters._docx_converter import DocxConverter
    from markitdown._stream_info import StreamInfo

    info = StreamInfo(
        extension=".docx",
        mimetype="application/vnd.openxmlformats-officedocument."
                 "wordprocessingml.document",
    )
    result = DocxConverter().convert(docx_buf, info)
    return result.text_content


# ============================ 行内 marker 还原 =============================

def _image_uri(payload: dict, image_store) -> str:
    rid = payload["rid"]
    info = image_store.get(rid)
    if info is None:
        return ""
    name, data, mime = info
    if Enable_Typora_Image_Base64:
        b64 = base64.b64encode(data).decode("ascii")
        return f"data:{mime};base64,{b64}"
    out_dir = Path(Image_Path)
    out_dir.mkdir(parents=True, exist_ok=True)
    (out_dir / name).write_bytes(data)
    return (out_dir / name).as_posix()


def _image_syntax(payload: dict, image_store) -> str:
    alt = payload.get("alt", "")
    tokens: list[str] = [alt]
    if payload.get("cx"):
        tokens.append(f"{round(payload['cx'] / _EMU_PER_PX)}px")
    if payload.get("cy"):
        tokens.append(f"{round(payload['cy'] / _EMU_PER_PX)}px")
    if payload.get("align"):
        tokens.append(payload["align"])
    if payload.get("border"):
        tokens.append("B")
    if payload.get("shadow"):
        tokens.append("S")
    if payload.get("radius"):
        tokens.append("R")
    desc = "#".join(tokens)
    uri = _image_uri(payload, image_store)
    return f"![{desc}]({uri})"


def restore_inline(md: str, payloads: list[dict], image_store) -> str:
    """栈式还原所有行内 PUA 标记（块类型 K/L/N 原样保留给行级阶段）。"""
    tokens = list(_MARK_RE.finditer(md))
    if not tokens:
        return md

    def render(kind: str, idx: int, content: str) -> str | None:
        pl = payloads[idx] if 0 <= idx < len(payloads) else {}
        if kind == "A":
            return f"@.{content}.@"
        if kind == "U":
            return f"_{{{content}}}"
        if kind == "V":
            return f"^{{{content}}}"
        if kind == "F":
            attrs = _format_font_attrs(pl.get("attrs", {}))
            return "{{= {} : {}}}".format(attrs, content)
        if kind == "G":
            # 行内代码（内容中的反引号不做转义处理）
            return f"`{content}`"
        if kind == "R":
            base = pl.get("base", "")
            py = pl.get("pinyin", "")
            return f"{base}({py})" if py else base
        if kind == "E":
            return f"^{{{pl.get('num', '')}}}"
        if kind == "T":
            return f"++{pl.get('text', '')}++"
        if kind == "P":
            return f"[{pl.get('pinyin', '')}]"
        if kind == "I":
            return _image_syntax(pl, image_store)
        return None  # 未知 / 块类型

    out: list[str] = []
    stack: list[list] = []  # [kind, idx, parts]
    pos = 0
    for m in tokens:
        # 标记前的普通文本
        seg = md[pos:m.start()]
        if stack:
            stack[-1][2].append(seg)
        else:
            out.append(seg)
        pos = m.end()

        kind, idx = m.group(1), int(m.group(2))
        is_open = m.group(0)[0] == M0

        if kind in BLOCK_KINDS:
            # 块标记逐字保留（开闭都原样输出）
            token_text = m.group(0)
            if stack:
                stack[-1][2].append(token_text)
            else:
                out.append(token_text)
            continue

        if is_open:
            stack.append([kind, idx, []])
        else:
            # 找匹配的开标记（容错：弹到同 kind/idx）
            depth = -1
            for k in range(len(stack) - 1, -1, -1):
                if stack[k][0] == kind and stack[k][1] == idx:
                    depth = k
                    break
            if depth < 0:
                # 孤立闭标记：原样
                if stack:
                    stack[-1][2].append(m.group(0))
                else:
                    out.append(m.group(0))
                continue
            inner = "".join(stack[depth][2])
            rendered = render(kind, idx, inner)
            if rendered is None:
                rendered = inner
            del stack[depth:]
            if stack:
                stack[-1][2].append(rendered)
            else:
                out.append(rendered)

    tail = md[pos:]
    if stack:
        stack[-1][2].append(tail)
        # 未闭合：尽力展平
        while stack:
            kind, idx, parts = stack.pop()
            text = "".join(parts)
            if stack:
                stack[-1][2].append(text)
            else:
                out.append(text)
    else:
        out.append(tail)
    return "".join(out)


def _format_font_attrs(attrs: dict) -> str:
    parts = []
    if attrs.get("family"):
        parts.append(f"family={attrs['family']}")
    if attrs.get("size"):
        parts.append(f"size={attrs['size']}")
    if attrs.get("align"):
        parts.append(f"align={attrs['align']}")
    return " ".join(parts)


# ============================ 块级 marker 重组 =============================

_LINE_MARK_RE = re.compile(
    f"^\\s*(?:[{M0}{M1}][A-Z]\\d+{M2})+\\s*$"
)


def _line_markers(line: str):
    """提取独占一行的 marker 序列 → [(open_bool, kind, idx), ...]。"""
    stripped = line.strip()
    if not _LINE_MARK_RE.match(line):
        return None
    ms = list(_MARK_RE.finditer(stripped))
    if not ms:
        return None
    return [(m.group(0)[0] == M0, m.group(1), int(m.group(2)),
             stripped[m.start():m.end()]) for m in ms]


def _line_event(line: str):
    """把独占一行的 marker 归一为块事件。

    :return: ``("open", kind, idx)`` / ``("close", kind, idx)`` /
             ``("atom", kind, idx)`` / ``None``（非 marker 行或复杂组合）
    """
    if not _LINE_MARK_RE.match(line):
        return None
    marks = _line_markers(line)
    if not marks:
        return None
    if len(marks) == 1:
        is_open, kind, idx, _ = marks[0]
        if kind not in BLOCK_KINDS:
            return None
        return ("open" if is_open else "close", kind, idx)
    if len(marks) == 2:
        (o1, k1, i1, _), (o2, k2, i2, _) = marks
        if (o1 and not o2 and k1 == k2 and i1 == i2
                and k1 in BLOCK_KINDS):
            return ("atom", k1, i1)
    return None


def restore_blocks(md: str, payloads: list[dict]) -> str:
    lines = md.split("\n")
    result = _parse_blocks(lines, 0, len(lines), payloads)[0]
    # 压缩 3+ 连续空行为 2 个（空题注段等会带来多余空行）
    text = "\n".join(result)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip("\n") + "\n"


def _parse_blocks(lines, start, end, payloads):
    """递归解析行区间，返回 (输出行列表, 下一位置)。"""
    out: list[str] = []
    i = start
    while i < end:
        ev = _line_event(lines[i])
        if ev is None:
            out.append(lines[i])
            i += 1
            continue
        etype, kind, idx = ev
        if etype == "close":
            # 孤立闭标记：丢弃
            i += 1
            continue
        if etype == "atom":
            pl = payloads[idx] if 0 <= idx < len(payloads) else {}
            out.extend(_emit_block(kind, pl, []))
            i += 1
            continue
        # open：区间块
        close_i = _find_close(lines, i + 1, end, kind, idx)
        if close_i is None:
            # 未闭合：标记丢弃，内容照常解析
            i += 1
            continue
        inner, _ = _parse_blocks(lines, i + 1, close_i, payloads)
        pl = payloads[idx] if 0 <= idx < len(payloads) else {}
        out.extend(_emit_block(kind, pl, inner))
        i = close_i + 1
    return out, i


def _find_close(lines, start, end, kind, idx):
    depth = 1
    for j in range(start, end):
        ev = _line_event(lines[j])
        if ev is None:
            continue
        etype, k2, i2 = ev
        if k2 != kind or i2 != idx:
            continue
        if etype == "open":
            depth += 1
        elif etype == "close":
            depth -= 1
            if depth == 0:
                return j
        # atom 自闭合不影响深度
    return None


def _trim_lines(lines):
    lo, hi = 0, len(lines)
    while lo < hi and not lines[lo].strip():
        lo += 1
    while hi > lo and not lines[hi - 1].strip():
        hi -= 1
    return lines[lo:hi]


def _emit_block(kind, payload, inner):
    body = _trim_lines(inner)
    if kind == "K":
        attrs = _format_font_attrs(payload.get("attrs", {}))
        return [f":::font{{{attrs}}}", *body, ":::"]

    if kind == "N":
        boxed = payload.get("boxed", False)
        align = payload.get("align", "left")
        header = "@" + ("box" if boxed else "")
        if align and align != "left":
            header += "#" + align
        indented = [("    " + ln.rstrip()) if ln.strip() else ""
                    for ln in body]
        if indented:
            indented[-1] = indented[-1].rstrip() + " @"
        return [header, *indented]

    if kind == "C":
        # 代码围栏：内容行原样保留；剥除 markdownify 为 <br> 生成的
        # Markdown 硬换行尾随两空格（代码行内真实尾随空格不做保留）
        code = [ln.rstrip() for ln in _trim_lines(inner)]
        return ["```", *code, "```"]

    # kind == "L"：内层 _parse_blocks 已把各 N 块转成语法行，直接包 @@cols
    spec = payload.get("spec", "")
    return [f"@@cols {spec}", *body, "@@"]


# ============================ 顶层 API / CLI ===============================

def docx_to_markdown(docx_path: str | Path) -> str:
    """单个 docx → 还原扩展语法后的 Markdown。"""
    rw = DocxRewriter(docx_path)
    buf = rw.rewrite()
    md = _run_markitdown(buf)
    md = restore_inline(md, rw.payloads, rw.image_store)
    md = restore_blocks(md, rw.payloads)
    # markdownify 把 w:br 渲染为 CommonMark 硬换行（两空格+换行）；本管线
    # 固定 breaks=True，w:br 对应的源文本就是裸换行，去掉硬换行尾随空格
    md = md.replace("  \n", "\n")
    # 还原字面反斜杠保护符
    md = md.replace(M3, "\\")
    return md


def convert_file(docx_path: Path, md_path: Path) -> None:
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md = docx_to_markdown(docx_path)
    md_path.write_text(md, encoding="utf-8", newline="\n")


def _collect_inputs(paths, recursive=False):
    files = []
    for p in paths:
        if p.is_dir():
            files.extend(sorted(p.rglob("*.docx") if recursive else p.glob("*.docx")))
        else:
            files.append(p)
    # 排除 Word 临时锁文件
    return [f for f in files if not f.name.startswith("~$")]


def main() -> None:
    parser = argparse.ArgumentParser(
        description="使用 markitdown 将 docx 转为 Markdown（还原自定义扩展）")
    parser.add_argument("inputs", nargs="+", help="docx 文件或目录")
    parser.add_argument("-o", "--output", help="单文件输出路径")
    parser.add_argument("-d", "--outdir", help="输出目录（多文件/目录输入）")
    parser.add_argument("-r", "--recursive", action="store_true",
                        help="目录输入时递归查找")
    args = parser.parse_args()

    inputs = _collect_inputs([Path(p) for p in args.inputs], args.recursive)
    if not inputs:
        print("未找到 docx 文件", file=sys.stderr)
        sys.exit(1)

    if args.output:
        if len(inputs) != 1:
            print("错误: 多个输入时不能用 -o/--output 指定单文件，请改用 -d/--outdir",
                  file=sys.stderr)
            sys.exit(2)
        convert_file(inputs[0], Path(args.output))
        print(f"[1/1] {inputs[0]}  ->  {args.output}")
        return

    out_dir = Path(args.outdir) if args.outdir else None
    total = len(inputs)
    for n, src in enumerate(inputs, 1):
        md_path = (out_dir / (src.stem + ".md")) if out_dir else src.with_suffix(".md")
        try:
            convert_file(src, md_path)
            print(f"[{n}/{total}] {src}  ->  {md_path}")
        except Exception as e:
            print(f"[{n}/{total}] 失败 {src}: {e}", file=sys.stderr)
            raise
    print(f"完成: {total}/{total}")


if __name__ == "__main__":
    main()
