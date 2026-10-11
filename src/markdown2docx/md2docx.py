# -*- coding: utf-8 -*-
r"""md2docx.py — Markdown → docx，数学公式转为原生可编辑 OMML

支持的 Markdown 子集（面向 word2md.py / anydoc 的产物）：
  - ATX 标题（# .. ######）
  - 段落、有序/无序列表
  - 行内公式 ``$...$``   → 行内 ``<m:oMath>``
  - 显示公式 ``$$...$$``（可跨行）→ 居中独立段落 ``<m:oMathPara>``
  - 图片 ``![alt](src)``：data URI（base64 内嵌）与本地/绝对路径
  - 粗体 ``**x**``、斜体 ``*x*``（可与公式交错，如 ``*$x^2$*``）
  - GFM 反斜杠转义标点（``\.`` ``\*`` 等，公式区内不处理）

转换失败的公式不阻断整体流程，回退为原样文本 run。

用法:
  python md2docx.py 输入.md [输出.docx]
"""
from __future__ import annotations

import base64
import io
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches

try:  # 支持包内导入与脚本直跑
    from . import mj_omml
except ImportError:  # pragma: no cover
    import mj_omml  # type: ignore

# 页内可用最大宽（A4/Letter 默认 1 英寸页边距 ≈ 6.5 英寸）
_MAX_IMG_WIDTH_IN = 6.5

# 行内 token 正则的组成部分
_RE_HEADER = re.compile(r"^(#{1,6})\s+(.*\S)\s*$")
_RE_ULIST = re.compile(r"^[-*+]\s+(.*)$")
_RE_OLIST = re.compile(r"^(\d+)[.)]\s+(.*)$")
_RE_HR = re.compile(r"^-{3,}$|^\*{3,}$")
_RE_IMG = re.compile(r"!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)")
_RE_DATA_URI = re.compile(r"data:image/([a-zA-Z0-9.+-]+);base64,(.*)", re.S)

# GFM 可转义 ASCII 标点
_ESCAPABLE = set(r"""!"#$%&'()*+,-./:;<=>?@[\]^_`{|}~""")


# ============================ 行内解析 =====================================

def tokenize_inline(text: str) -> list[tuple]:
    """把一段行内 Markdown 扫描为 token 序列。

    token 形如：
      ("text", 内容, bold: bool, italic: bool)
      ("formula", latex 源)
      ("image", alt, src)
    用 bold/italic 开关状态实现 ``*``/``**`` 成对配对，因此 ``*$f$*``
    这类斜体包裹公式的写法也能正确处理。
    """
    tokens: list[tuple] = []
    buf: list[str] = []
    bold = italic = False
    i, n = 0, len(text)

    def flush():
        if buf:
            tokens.append(("text", "".join(buf), bold, italic))
            buf.clear()

    while i < n:
        ch = text[i]

        # GFM 反斜杠转义：\ + ASCII 标点 → 字面量（不触发样式/公式）
        if ch == "\\" and i + 1 < n and text[i + 1] in _ESCAPABLE:
            buf.append(text[i + 1])
            i += 2
            continue

        # 行内公式 $...$（读到下一个未转义 $）
        if ch == "$":
            j = i + 1
            while j < n and text[j] != "$":
                j += 1
            if j < n:  # 找到闭合 $
                flush()
                tokens.append(("formula", text[i + 1:j]))
                i = j + 1
                continue
            # 没有闭合 $，按普通字符处理
            buf.append(ch)
            i += 1
            continue

        # 图片 ![alt](src)
        m = _RE_IMG.match(text, i)
        if m:
            flush()
            tokens.append(("image", m.group(1), m.group(2)))
            i = m.end()
            continue

        # 粗体 ** / 斜体 *
        if ch == "*":
            if text.startswith("**", i):
                flush()
                bold = not bold
                i += 2
                continue
            flush()
            italic = not italic
            i += 1
            continue

        buf.append(ch)
        i += 1

    flush()
    return tokens


# ============================ 图片处理 =====================================

def _resolve_image_bytes(src: str, md_dir: Path,
                         log=None) -> tuple[io.BytesIO | None, str | None]:
    """把图片引用解析为 (字节流, 扩展名)。

    支持 data:image/xxx;base64,... 与文件路径（绝对路径优先，
    其次相对 md 所在目录，最后按文件名到 settings.json 的 image_path 兜底）。
    """
    dm = _RE_DATA_URI.fullmatch(src.strip())
    if dm:
        ext, b64 = dm.group(1).lower(), dm.group(2)
        try:
            return io.BytesIO(base64.b64decode(b64)), ("jpg" if ext == "jpeg" else ext)
        except Exception as e:  # noqa: BLE011
            if log:
                log(f"  ! base64 图片解码失败: {e}")
            return None, None

    path = Path(src)
    candidates = []
    if path.is_absolute():
        candidates.append(path)
    else:
        candidates.append(md_dir / path)
    # Typora 图片目录兜底（settings.json 的 image_path）
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
        from settings import Image_Path  # noqa: E402
        candidates.append(Path(Image_Path) / path.name)
    except Exception:  # noqa: BLE011
        pass

    for cand in candidates:
        if cand.exists():
            return io.BytesIO(cand.read_bytes()), cand.suffix.lstrip(".").lower()
    if log:
        log(f"  ! 图片文件找不到，跳过: {src}")
    return None, None


def _add_image(paragraph, src: str, md_dir: Path, log=None) -> None:
    """向段落追加一张图片，超宽时按页宽等比缩小。"""
    stream, _ext = _resolve_image_bytes(src, md_dir, log)
    if stream is None:
        paragraph.add_run(f"[图片缺失: {src[:80]}]")
        return
    try:
        from PIL import Image
        with Image.open(stream) as im:
            w_px, h_px = im.size
        stream.seek(0)
        # 96 DPI 估算物理宽度；超 6.5in 则限制
        width_in = w_px / 96.0
        run = paragraph.add_run()
        if width_in > _MAX_IMG_WIDTH_IN:
            run.add_picture(stream, width=Inches(_MAX_IMG_WIDTH_IN))
        else:
            run.add_picture(stream)
    except Exception as e:  # noqa: BLE011
        stream.seek(0)
        try:
            paragraph.add_run().add_picture(stream)
        except Exception:
            if log:
                log(f"  ! 图片插入失败 ({src[:60]}): {e}")
            paragraph.add_run(f"[图片无法插入: {src[:80]}]")


# ============================ 段落写出 =====================================

def _render_inline(paragraph, text: str, md_dir: Path,
                   log=None, formula_stats: dict | None = None) -> None:
    """把一条行内 Markdown 文本写进已存在的段落（文本 run / OMML / 图片）。"""
    for tok in tokenize_inline(text):
        kind = tok[0]
        if kind == "text":
            _, content, bold, italic = tok
            if content:
                run = paragraph.add_run(content)
                run.bold = bold or None
                run.italic = italic or None
        elif kind == "image":
            _add_image(paragraph, tok[2], md_dir, log)
        elif kind == "formula":
            latex = tok[1].strip()
            if not latex:
                continue
            try:
                mj_omml.insert_equation_into_paragraph(
                    paragraph, latex, display=False)
                if formula_stats is not None:
                    formula_stats["ok"] = formula_stats.get("ok", 0) + 1
            except Exception as e:  # noqa: BLE011 — 单条公式失败不阻断
                paragraph.add_run(f"${latex}$")
                if formula_stats is not None:
                    formula_stats["fail"] = formula_stats.get("fail", 0) + 1
                if log:
                    log(f"  ! 公式转换失败，保留原文: {latex[:60]} ← {e}")


def _add_display_formula(doc, latex: str, log=None,
                         formula_stats: dict | None = None) -> None:
    """添加居中显示公式段落（m:oMathPara），失败回退为原文段落。"""
    latex = latex.strip()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if not latex:
        return
    try:
        mj_omml.insert_equation_into_paragraph(p, latex, display=True)
        if formula_stats is not None:
            formula_stats["ok"] = formula_stats.get("ok", 0) + 1
    except Exception as e:  # noqa: BLE011
        p.add_run(f"$${latex}$$")
        if formula_stats is not None:
            formula_stats["fail"] = formula_stats.get("fail", 0) + 1
        if log:
            log(f"  ! 显示公式转换失败，保留原文: {latex[:60]} ← {e}")


# ============================ 块级解析 =====================================

def _iter_blocks(lines: list[str]):
    """把行序列切为 (类型, 负载) 块。

    类型：header / ulist / olist / display_math / image / paragraph / hr
    显示公式 ``$$`` 可跨行；图片独占一行单独成块（居中）。
    """
    i, n = 0, len(lines)
    while i < n:
        line = lines[i].rstrip()

        if not line.strip():
            i += 1
            continue

        # 显示公式 $$...$$（开始标记）
        if line.lstrip().startswith("$$"):
            buf = [line.lstrip()[2:]]
            # 同行闭合？$$x$$
            joined0 = buf[0]
            if joined0.rstrip().endswith("$$") and len(joined0.strip()) > 0:
                yield "display_math", joined0.rstrip()[:-2].strip()
                i += 1
                continue
            i += 1
            pieces = [buf[0]]
            closed = False
            while i < n:
                cur = lines[i].rstrip()
                if "$$" in cur:
                    before, _after = cur.split("$$", 1)
                    pieces.append(before)
                    closed = True
                    i += 1
                    break
                pieces.append(cur)
                i += 1
            yield "display_math", "\n".join(pieces).strip()
            if not closed and pieces == [""]:
                pass
            continue

        m = _RE_HEADER.match(line)
        if m:
            yield "header", (len(m.group(1)), m.group(2).strip())
            i += 1
            continue

        if _RE_HR.match(line.strip()):
            yield "hr", None
            i += 1
            continue

        m = _RE_ULIST.match(line)
        if m:
            yield "ulist", m.group(1).strip()
            i += 1
            continue

        m = _RE_OLIST.match(line)
        if m:
            yield "olist", m.group(2).strip()
            i += 1
            continue

        # 整行仅一张图片 → 居中图片块
        stripped = line.strip()
        img_m = _RE_IMG.fullmatch(stripped)
        if img_m:
            yield "image", img_m.group(2)
            i += 1
            continue

        # 普通段落：吸收后续连续非空行（md 软换行），遇块级起始停止
        para_lines = [line]
        i += 1
        while i < n:
            nxt = lines[i].rstrip()
            if not nxt.strip():
                break
            if (nxt.lstrip().startswith("$$")
                    or _RE_HEADER.match(nxt)
                    or _RE_ULIST.match(nxt)
                    or _RE_OLIST.match(nxt)
                    or _RE_HR.match(nxt.strip())
                    or _RE_IMG.fullmatch(nxt.strip())):
                break
            para_lines.append(nxt)
            i += 1
        yield "paragraph", "\n".join(para_lines).strip()


def markdown_to_docx(md_path: str | Path,
                     docx_path: str | Path,
                     log=None) -> dict:
    """Markdown 文件 → docx 文件。

    :param log: 日志回调 ``log(str)``
    :return: 统计 ``{"formula_ok": n, "formula_fail": n, "images": n}``
    """
    md_path = Path(md_path)
    docx_path = Path(docx_path)
    md_dir = md_path.parent
    text = md_path.read_text(encoding="utf-8")
    lines = text.split("\n")

    if log:
        log(f"初始化公式引擎（MathJax V8）...")
    mj_omml.init()

    doc = Document()
    stats = {"ok": 0, "fail": 0}
    img_count = 0

    for kind, payload in _iter_blocks(lines):
        if kind == "header":
            level, content = payload
            p = doc.add_heading(level=min(level, 9))
            _render_inline(p, content, md_dir, log, stats)
        elif kind == "hr":
            continue
        elif kind == "ulist":
            p = doc.add_paragraph(style="List Bullet")
            _render_inline(p, payload, md_dir, log, stats)
        elif kind == "olist":
            p = doc.add_paragraph(style="List Number")
            _render_inline(p, payload, md_dir, log, stats)
        elif kind == "display_math":
            _add_display_formula(doc, payload, log, stats)
        elif kind == "image":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _add_image(p, payload, md_dir, log)
            img_count += 1
        else:  # paragraph
            p = doc.add_paragraph()
            _render_inline(p, payload, md_dir, log, stats)

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))
    if log:
        log(f"完成: {md_path.name} → {docx_path}")
        log(f"  公式 OMML 成功 {stats['ok']} 条，失败回退 {stats['fail']} 条，"
            f"图片块 {img_count} 个")
    return {"formula_ok": stats["ok"], "formula_fail": stats["fail"],
            "images": img_count}


def main() -> int:
    if len(sys.argv) < 2:
        print("用法: python md2docx.py 输入.md [输出.docx]")
        return 2
    # 相对路径基于当前工作目录
    md_path = Path(sys.argv[1]).resolve()
    docx_path = (Path(sys.argv[2]).resolve() if len(sys.argv) >= 3
                 else md_path.with_suffix(".docx"))
    markdown_to_docx(md_path, docx_path, log=print)
    return 0


if __name__ == "__main__":
    sys.exit(main())
