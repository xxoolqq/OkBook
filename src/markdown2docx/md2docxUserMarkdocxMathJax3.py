# -*- coding: utf-8 -*-
"""md2docxUserMarkdocxMathJax3.py — markdocx 库转 docx，公式改用 MathJax V8 引擎

整体走 vendored markdocx（``markdown2docx.markdocx`` 子包，源自
https://github.com/shynor-source/markdocx）的 Markdown → docx 管线
（代码高亮/表格/列表/图片/图示），但把其默认公式引擎（latex2mathml）
替换为本工程 ``mj_omml.py`` 的 MathJax v3 + V8 引擎：

  markdocx 默认:  LaTeX --latex2mathml--> MathML --MML2OMML.XSL--> OMML
  本脚本替换为:   LaTeX --MathJax V8--->  MathML --MML2OMML.XSL--> OMML

MathJax 对 legacy LaTeX（``{\\rm{}}``、``\\operatorname``、``\\sqrt[]``、
``\\left|`` 等）容错性更高，公式转换成功率更好。替换方式为
``DocxBuilder.set_math_renderer`` 注册类级渲染器，MathJax 转换失败时
自动回退 latex2mathml 原引擎，最终失败回退原文显示。

8 套 Markdown 扩展语法（规约 A/B/B2/D/E/F/G/H）以两步装配：
(1) ``md_parser.register_plugin`` / ``register_preprocessor`` 注册解析插件；
(2) ``DocxBuilder.register_inline`` / ``register_inline_pair`` /
    ``register_block`` / ``register_block_pair`` 注册渲染 handler。
统一 ``_process_inline`` / ``_process_tokens`` 循环按 token 顺序分发，
不再依赖包装链与装配顺序。

安装依赖（markdocx 已 vendored，仅需运行时依赖）::

    pip install py-mini-racer

用法（支持单文件 / 输出路径 / 目录递归 / 通配符批量）::

    python md2docxUserMarkdocxMathJax3.py 输入.md [输出.docx]
    python md2docxUserMarkdocxMathJax3.py 输入.md -d 输出目录
    python md2docxUserMarkdocxMathJax3.py 目录 [-r] [-d 输出目录]
    python md2docxUserMarkdocxMathJax3.py "*.md" [-d 输出目录]
"""

from __future__ import annotations

import argparse
import base64
import logging
import re
import shutil
import sys
import tempfile
from pathlib import Path

try:  # 支持包内导入与脚本直跑
    from .markdocx import convert_file
    from .markdocx.docx_builder import DocxBuilder
    from .markdocx import math_renderer as _mr
    from .markdocx.math_renderer import latex_to_omml as _l2m_inline
    from .markdocx.math_renderer import latex_to_omml_para as _l2m_para
    from . import mj_omml
    from .md_extensions import (
        emph_dot, pinyin_ruby, pinyin_inline, image_style, circled_sup,
        tianzi_grid, columns, font_style, sub_sup,
    )
except ImportError:  # pragma: no cover  （脚本直跑：把 src/ 加入 path）
    import os as _os, sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
    from markdown2docx.markdocx import convert_file
    from markdown2docx.markdocx.docx_builder import DocxBuilder
    from markdown2docx.markdocx import math_renderer as _mr
    from markdown2docx.markdocx.math_renderer import latex_to_omml as _l2m_inline
    from markdown2docx.markdocx.math_renderer import latex_to_omml_para as _l2m_para
    from markdown2docx import mj_omml
    from markdown2docx.md_extensions import (
        emph_dot, pinyin_ruby, pinyin_inline, image_style, circled_sup,
        tianzi_grid, columns, font_style, sub_sup,
    )

_MD_EXTS = {".md", ".markdown"}

# data URI base64 内嵌图片（markdocx 只支持本地路径，需先落盘）
_RE_DATA_URI_IMG = re.compile(
    r"!\[([^\]]*)\]\(data:image/([a-zA-Z0-9.+-]+);base64,([A-Za-z0-9+/=]+)\)")


# ============================ 公式引擎替换 ==================================

def install_mathjax_renderer() -> None:
    """把公式引擎替换为 mj_omml（MathJax V8），MathJax 失败回退 latex2mathml。

    通过 ``DocxBuilder.set_math_renderer`` 注册类级渲染器，供统一
    ``_process_inline`` / ``_handle_math_block`` 调用，无需 patch 命名空间。
    """

    def _mj_inline(latex_str: str):
        """行内公式：MathJax 失败回退 latex2mathml。"""
        if not latex_str or not latex_str.strip():
            return None
        try:
            cleaned = _mr._clean_latex(latex_str)
            return mj_omml.latex_to_omml(cleaned, display=False)
        except Exception as e:  # MathJax 不支持 → 原 latex2mathml 引擎
            print(f"  ! MathJax 行内公式失败, 回退 latex2mathml: "
                  f"{latex_str[:40]!r} ({e})")
            return _l2m_inline(latex_str)

    def _mj_para(latex_str: str):
        """显示公式：MathJax 失败回退 latex2mathml。"""
        if not latex_str or not latex_str.strip():
            return None
        try:
            cleaned = _mr._clean_latex(latex_str)
            return mj_omml.latex_to_omml(cleaned, display=True)
        except Exception as e:
            print(f"  ! MathJax 显示公式失败, 回退 latex2mathml: "
                  f"{latex_str[:40]!r} ({e})")
            return _l2m_para(latex_str)

    DocxBuilder.set_math_renderer(inline_fn=_mj_inline, block_para_fn=_mj_para)


# ============================ base64 图片落盘 ================================

def _materialize_data_uris(md_text: str, workdir: Path) -> str:
    """把 md 中的 data URI base64 图片落盘为临时文件并改写为本地引用。"""
    counter = 0

    def repl(m: re.Match) -> str:
        nonlocal counter
        counter += 1
        ext = "jpg" if m.group(2).lower() == "jpeg" else m.group(2).lower()
        img_path = workdir / f"_embedded_{counter}.{ext}"
        img_path.write_bytes(base64.b64decode(m.group(3)))
        return f"![{m.group(1)}]({img_path.as_posix()})"

    return _RE_DATA_URI_IMG.sub(repl, md_text)


def convert_one(src: Path, dst: Path, verbose: bool = False) -> None:
    """转换单个 .md → .docx（公式走 MathJax V8 引擎）。"""
    workdir = Path(tempfile.mkdtemp(prefix="md2docx_mj3_"))
    try:
        md_text = src.read_text(encoding="utf-8")
        tmp_md = workdir / src.name
        tmp_md.write_text(_materialize_data_uris(md_text, workdir),
                          encoding="utf-8")
        convert_file(str(tmp_md), str(dst), verbose=verbose)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


# ============================ 管线装配 / 库调用入口 ==========================

_pipeline_ready = False


def ensure_pipeline() -> None:
    """装配 MathJax 公式引擎与 9 套 Markdown 扩展（幂等）。

    CLI ``main()`` 与 GUI worker（markdown2docx.worker）共用此入口；
    各扩展模块的 ``install()`` 自身幂等，另以模块级标志短路重复调用。
    """
    global _pipeline_ready
    if _pipeline_ready:
        return

    install_mathjax_renderer()
    # 9 套扩展：解析侧 register_plugin / register_preprocessor，
    # 渲染侧 DocxBuilder.register_inline / register_inline_pair /
    # register_block / register_block_pair。
    pinyin_ruby.install()      # 规约B：汉字(拼音) → Word 拼音指南 w:ruby（上方）
    pinyin_inline.install()   # 规约B2：汉字[拼音] → 同行小字灰色拼音（右侧）
    circled_sup.install()     # 规约E：汉字^{数字} → 汉字右上角带圈序号
    tianzi_grid.install()      # 规约G：++汉字++/++(N)++/++(拼音)++ 田字格
    font_style.install()      # 规约H：:::font{...} 块级 / {= .. : 文本} 行内字体
    emph_dot.install()        # 规约A：字下着重号 @.内容.@ → w:em 着重号（点）
    image_style.install()     # 规约D：图片 ![alt#宽#高#对齐#B/S/R](url) 样式
    sub_sup.install()         # 规约C：通用上下标 _{x} / ^{x} → w:vertAlign
    columns.install()         # 规约F：@box..@ 子块 / @@cols..@@ 分栏

    _pipeline_ready = True


class _CallbackLogHandler(logging.Handler):
    """把 markdocx 日志记录转发给 GUI 的 log(str) 回调。"""

    def __init__(self, emit):
        super().__init__()
        self._emit = emit

    def emit(self, record) -> None:
        try:
            self._emit(self.format(record))
        except Exception:  # noqa: BLE011 — 日志失败不影响转换
            pass


def markdown_to_docx(md_path, docx_path, log=None, verbose: bool = False):
    """库调用入口：单个 .md → .docx（markdocx + MathJax + 9 套扩展）。

    供 GUI（markdown2docx.worker.MarkdownConvertWorker）与其他脚本使用，
    无需关心扩展装配；``log`` 为可选的 ``log(str)`` 日志回调。
    """
    ensure_pipeline()

    pkg_logger = logging.getLogger("markdown2docx.markdocx")
    handler = None
    if log is not None:
        handler = _CallbackLogHandler(log)
        handler.setFormatter(logging.Formatter("%(message)s"))
        # 阻止记录继续冒泡到 root（basicConfig 的 stderr handler），
        # 避免 GUI 场景重复输出到控制台
        old_propagate = pkg_logger.propagate
        pkg_logger.addHandler(handler)
        pkg_logger.setLevel(logging.DEBUG if verbose else logging.INFO)
        pkg_logger.propagate = False
    try:
        convert_one(Path(md_path), Path(docx_path), verbose=verbose)
    finally:
        if handler is not None:
            pkg_logger.removeHandler(handler)
            pkg_logger.propagate = old_propagate


# ============================ CLI ===========================================

def expand_inputs(inputs: list[str], recursive: bool) -> list[Path]:
    """把命令行输入（文件 / 通配符 / 目录）展开为 .md 文件列表。"""
    files: list[Path] = []
    for item in inputs:
        p = Path(item)
        if p.is_dir():
            pattern = "**/*" if recursive else "*"
            found = [f for f in p.glob(pattern)
                     if f.is_file() and f.suffix.lower() in _MD_EXTS]
            if not found:
                print(f"! 目录中未找到 .md 文件: {p}")
            files.extend(found)
        elif any(ch in item for ch in "*?["):
            found = [f for f in Path().glob(item)
                     if f.is_file() and f.suffix.lower() in _MD_EXTS]
            if not found:
                print(f"! 通配符未匹配到 .md 文件: {item}")
            files.extend(found)
        elif p.is_file():
            files.append(p)
        else:
            print(f"! 输入不存在: {item}")
    # 去重保序
    seen: set[Path] = set()
    return [f for f in files if not (f in seen or seen.add(f))]


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Markdown -> docx 转换器 (markdocx 管线 + "
                    "mj_omml MathJax V8 公式引擎)")
    ap.add_argument("inputs", nargs="+",
                    help="输入文件 / 通配符 / 目录 (*.md 或目录路径)")
    ap.add_argument("-o", "--output", help="输出 docx 路径 (仅单个输入时有效)")
    ap.add_argument("-d", "--outdir", help="批量输出目录 (默认与源文件同目录)")
    ap.add_argument("-v", "--verbose", action="store_true",
                    help="显示详细处理日志")
    args = ap.parse_args()

    files = expand_inputs(args.inputs, recursive=True)
    if not files:
        print("未找到任何 .md 文件")
        return 1
    if args.output and len(files) > 1:
        print("错误: 多个输入时不能用 -o/--output 指定单文件, 请改用 -d/--outdir")
        return 2
    if args.outdir:
        Path(args.outdir).mkdir(parents=True, exist_ok=True)

    ensure_pipeline()

    ok = 0
    for i, src in enumerate(files, 1):
        if args.output:
            dst = Path(args.output)
        elif args.outdir:
            dst = Path(args.outdir) / (src.stem + ".docx")
        else:
            dst = src.with_suffix(".docx")
        print(f"[{i}/{len(files)}] {src}  ->  {dst}")
        try:
            convert_one(src, dst, verbose=args.verbose)
            ok += 1
        except Exception as e:
            print(f"  ! 失败: {type(e).__name__}: {e}")

    print(f"完成: {ok}/{len(files)}")
    return 0 if ok == len(files) else 3


if __name__ == "__main__":
    sys.exit(main())
