# -*- coding: utf-8 -*-
"""md2docxUseMarkdocx.py — 基于 markdocx 库的 Markdown → docx 转换器

使用第三方库 markdocx（https://github.com/shynor-source/markdocx）完成
Markdown → Word 转换，特点：
  - 行内 ``$...$`` / 显示 ``$$...$$`` LaTeX 公式 → Word 原生 OMML 公式
  - 代码块 Pygments 高亮、表格、列表、引用、图片、脚注
  - ``matrix`` / ``chart`` / ``graph`` / ``workflow`` 围栏块 → PNG 图示

安装依赖::

    pip install markdocx

用法（支持单文件 / 输出路径 / 目录递归 / 通配符批量）::

    python md2docxUseMarkdocx.py 输入.md [输出.docx]
    python md2docxUseMarkdocx.py 输入.md -d 输出目录
    python md2docxUseMarkdocx.py 目录 [-r] [-d 输出目录]
    python md2docxUseMarkdocx.py "*.md" [-d 输出目录]
"""

from __future__ import annotations

import argparse
import base64
import re
import sys
import tempfile
from pathlib import Path

from markdocx import convert_file

_MD_EXTS = {".md", ".markdown"}

# data URI base64 内嵌图片（markdocx 只支持本地路径，需先落盘）
_RE_DATA_URI_IMG = re.compile(
    r"!\[([^\]]*)\]\(data:image/([a-zA-Z0-9.+-]+);base64,([A-Za-z0-9+/=]+)\)")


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
    """转换单个 .md → .docx，先落盘 base64 内嵌图片再交给 markdocx。"""
    workdir = Path(tempfile.mkdtemp(prefix="md2docx_emb_"))
    try:
        md_text = src.read_text(encoding="utf-8")
        tmp_md = workdir / src.name
        tmp_md.write_text(_materialize_data_uris(md_text, workdir),
                          encoding="utf-8")
        convert_file(str(tmp_md), str(dst), verbose=verbose)
    finally:
        import shutil
        shutil.rmtree(workdir, ignore_errors=True)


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
    unique = [f for f in files if not (f in seen or seen.add(f))]
    return unique


def main() -> int:
    ap = argparse.ArgumentParser(
        description="Markdown -> docx 转换器 (markdocx 库, 公式转原生 OMML)")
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
