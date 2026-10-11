# -*- coding: utf-8 -*-
r"""word2md.py — 使用 anydoc（firecrawl-anydoc）将 docx 转为 Markdown

docx 中已是 LaTeX 文本的公式（$...$ 行内 / $$...$$ 显示，例如
docxFormula2LaTex.py 的转换产物）不做任何转换，原样输出到 .md。

原理：
  anydoc 会对正文特殊字符做 GFM 转义（``\`` → ``\\``、``$`` → ``\$``、
  ``_`` → ``\_``），且对 ``$...$`` 的识别/转义行为不稳定（同一文档中
  有的公式原样保留、有的被转义、还有的只转义一半）。因此本脚本不依赖
  它的公式识别，而是：
  1. 从源 docx 的 document.xml 按文档顺序提取全部 ``$...$`` 公式原文；
  2. 在 anydoc 输出的 Markdown 中按顺序定位每条公式（定位时允许任意
     ASCII 标点前多出一个转义反斜杠，从而同时匹配原样/被转义两种形态）；
  3. 把命中的片段整条替换回 docx 中的公式原文。
  公式外的 Markdown 文本保持 anydoc 输出不动，仅有一处例外：
  docxFormula2LaTex 阶段 4 产出的规约C 上下标标记（``_{x}``/``^{x}``）
  被 anydoc 转义时还原（restore_sub_sup_markers）。

  anydoc 还会丢弃无 alt text 的嵌入图片（渲染为空字符串），但图片二进
  制数据保留在 ``to_document().assets`` 中。本脚本将图片写出到 md 同级
  目录，并按段落文本指纹在 md 中定位插入 ``![image](filename)``。

依赖：
  pip install firecrawl-anydoc        # 安装名 firecrawl-anydoc，导入名 anydoc

用法：
  python word2md.py                      # 默认 test_all.docx → test_all.md
  python word2md.py 输入.docx 输出.md
"""

import argparse
import base64
import re
import sys
import zipfile
from pathlib import Path
from lxml import etree
from xml.sax.saxutils import unescape as xml_unescape

# 项目内模块（src 在 sys.path）
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from settings import Enable_Typora_Image_Base64, Image_Path

try:
    import anydoc
except ImportError:
    print("缺少依赖：请先执行  pip install firecrawl-anydoc", file=sys.stderr)
    raise

# GFM 中可被反斜杠转义的 ASCII 标点（含反斜杠自身）
_ESCAPABLE = set(r"""!"#$%&'()*+,-./:;<=>?@[\]^_`{|}~""")
# 从纯文本中提取公式：显示 $$...$$ 优先，其次行内 $...$
_FORMULA_RE = re.compile(r"\$\$[^$]*\$\$|\$[^$]*\$")
# XML 命名空间
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def extract_docx_formulas(docx_path: str | Path) -> list[str]:
    """按文档顺序提取 docx 正文 XML 中的全部 ``$...$`` / ``$$...$$`` 公式。

    公式在 docx 中就是普通文本 run，剥标签、还原 XML 实体后按定界符截取。
    """
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    text = re.sub(r"<[^>]+>", "", xml)
    text = xml_unescape(text)  # &lt; &gt; &amp; 等还原为 < > &
    return _FORMULA_RE.findall(text)


def _formula_pattern(formula: str) -> re.Pattern:
    """构造公式的定位正则。

    - 每个 ASCII 标点/反斜杠前允许多一个 GFM 转义反斜杠；
    - 公式中的连续空白（含换行）在 md 中可能被压成空格，用 ``\\s+`` 通配。
    """
    parts: list[str] = []
    i, n = 0, len(formula)
    while i < n:
        ch = formula[i]
        if ch.isspace():
            j = i
            while j < n and formula[j].isspace():
                j += 1
            parts.append(r"\s+")
            i = j
            continue
        parts.append(r"\\?" if ch == "\\" or ch in _ESCAPABLE else "")
        parts.append(re.escape(ch))
        i += 1
    return re.compile("".join(parts))


def restore_sub_sup_markers(markdown: str) -> str:
    r"""还原被 anydoc GFM 转义的规约C 上下标标记。

    docxFormula2LaTex 阶段 4 把上下标排版转为裸 ``_{x}``/``^{x}`` 扩展
    语法（与 markitdown 逆向引擎一致）；anydoc 会不稳定地在其中的
    ``_``/``^`` 前多出转义反斜杠，破坏正向（md→docx sub_sup 扩展）解析
    闭环。此处把 ``\_{``/``\^{`` 还原为 ``_{``/``^{``。

    只处理紧跟 ``{`` 的形态：普通 snake_case 的 ``\_``（字面下划线
    保护）不受影响。必须在 :func:`restore_latex` 之前执行——``$LaTeX$``
    公式内容中的 ``\_``（数学模式字面下划线）是合法语法，不能误还原。
    """
    return re.sub(r"\\(_\{|\^\{)", r"\1", markdown)


def restore_latex(markdown: str, formulas: list[str]) -> tuple[str, list[str]]:
    """把 markdown 中各公式（可能被 GFM 转义）整条还原为 docx 原文。

    按 ``formulas`` 的文档顺序依次在 markdown 中向后定位、替换，
    保证重复公式也能各自归位。

    :return: (还原后的 markdown, 未能定位的公式列表)
    """
    out: list[str] = []
    cursor = 0
    missing: list[str] = []
    for formula in formulas:
        match = _formula_pattern(formula).search(markdown, cursor)
        if not match:
            missing.append(formula)
            continue
        out.append(markdown[cursor:match.start()])
        out.append(formula)  # 原样写回
        cursor = match.end()
    out.append(markdown[cursor:])
    return "".join(out), missing


def extract_image_contexts(docx_path: str | Path) -> list[dict]:
    """提取 docx 中所有浮动图片（``wp:anchor``）的上下文信息。

    anydoc 会丢弃无 alt text 的嵌入图片，但图片数据保留在 assets 中。
    此函数按文档顺序提取每张浮动图片的关系 ID、所在段落的文本指纹，
    用于后续在 md 中定位插入 ``![](filename)``。

    :return: ``[{"rel_id": str, "fingerprint": str}, ...]``
    """
    with zipfile.ZipFile(docx_path) as z:
        xml_bytes = z.read("word/document.xml")
    root = etree.fromstring(xml_bytes)
    anchor_tag = f"{{{_WP}}}anchor"
    blip_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
    embed_attr = f"{{{_R}}}embed"

    contexts = []
    for p in root.iter(f"{{{_W}}}p"):
        for anchor in p.iter(anchor_tag):
            # 找 blip r:embed → 关系 ID
            blip = anchor.find(f".//{blip_tag}")
            if blip is None:
                continue
            rel_id = blip.get(embed_attr)
            if not rel_id:
                continue
            # 段落文本作为指纹（用于在 md 中定位插入位置）
            text = "".join(t.text or "" for t in p.iter(f"{{{_W}}}t"))
            contexts.append({"rel_id": rel_id, "fingerprint": text})
    return contexts


def resolve_image_filename(docx_path: str | Path, rel_id: str) -> str:
    """通过关系 ID 查找 docx 中图片的原始文件名（如 ``image27.png``）。"""
    with zipfile.ZipFile(docx_path) as z:
        rels = z.read("word/_rels/document.xml.rels").decode("utf-8")
    for m in re.finditer(rf'Id="{rel_id}"[^>]*Target="([^"]*)"', rels):
        return Path(m.group(1)).name  # media/image27.png → image27.png
    return f"{rel_id}.png"


def insert_images(markdown: str, docx_path: str | Path,
                  output_dir: Path) -> str:
    """把 anydoc 丢弃的浮动图片写回并插入 md 中。

    根据 settings.json 的 ``enable_typora_image_base64`` 开关：

    - **True**：图片以 base64 data URI 内嵌到 md 中
      （``![image](data:image/png;base64,....)``）；
    - **False**：图片以 .png 文件写出到 settings.json 的
      ``image_path`` 目录，
      md 中引用相对路径 ``![image](D:\\Data\\TyporaImages\\image27.png)``。

    定位策略：用图片所在段落的文本指纹（末尾 40 字符）在 md 中搜索，
    找到后在段落末尾换行插入图片引用。
    """
    contexts = extract_image_contexts(docx_path)
    if not contexts:
        return markdown

    # 从 anydoc 拿 assets（含图片二进制数据）
    with open(docx_path, "rb") as f:
        doc = anydoc.to_document(f.read())
    assets = {a.origin_part: a for a in doc.assets}

    for ctx in contexts:
        fname = resolve_image_filename(docx_path, ctx["rel_id"])
        origin = f"word/media/{fname}"
        asset = assets.get(origin)
        if asset is None:
            for key, val in assets.items():
                if key.endswith(fname):
                    asset = val
                    break
        if asset is None:
            print(f"  ! 图片 {fname} 在 anydoc assets 中未找到，跳过",
                  file=sys.stderr)
            continue

        # ---- 按开关生成图片引用 ----
        if Enable_Typora_Image_Base64:
            # base64 内嵌
            b64 = base64.b64encode(asset.data).decode("ascii")
            img_ref = f"\n\n![{fname}](data:{asset.media_type};base64,{b64})\n\n"
        else:
            # 写出 png 文件到 settings.json 的 image_path
            img_dir = Path(Image_Path)
            img_dir.mkdir(parents=True, exist_ok=True)
            img_path = img_dir / fname
            img_path.write_bytes(asset.data)
            img_ref = f"\n\n![{fname}]({img_path.as_posix()})\n\n"

        # ---- 在 md 中按段落文本指纹定位插入位置 ----
        fp = ctx["fingerprint"]
        anchor = fp[-40:] if len(fp) >= 40 else fp
        pos = markdown.find(anchor)
        if pos < 0:
            compact = re.sub(r"\s+", "", anchor)
            compact_md = re.sub(r"\s+", "", markdown)
            p2 = compact_md.find(compact)
            if p2 >= 0:
                pos = markdown.find(anchor[:10], max(0, p2 - 20))
        if pos >= 0:
            insert_pos = pos + len(anchor)
            markdown = markdown[:insert_pos] + img_ref + markdown[insert_pos:]
            print(f"  图片 {fname} 已写入并插入 md"
                  f" ({'base64' if Enable_Typora_Image_Base64 else '文件'})")
        else:
            markdown += img_ref
            print(f"  ! 图片 {fname} 无法定位，追加到 md 末尾", file=sys.stderr)

    return markdown


def docx_to_markdown(docx_path: str | Path,
                     output_dir: Path | None = None) -> tuple[str, list[str]]:
    """docx → Markdown，LaTeX 公式原样保留，浮动图片写回并插入引用。

    :param output_dir: 图片写出目录（默认与 md 同级）
    :return: (md文本, 未还原公式)
    """
    formulas = extract_docx_formulas(docx_path)
    markdown = anydoc.to_markdown(str(docx_path))
    markdown = restore_sub_sup_markers(markdown)
    markdown, missing = restore_latex(markdown, formulas)
    if output_dir is not None:
        markdown = insert_images(markdown, docx_path, output_dir)
    return markdown, missing


def main() -> None:
    src_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(
        description="使用 anydoc 将 docx 转为 Markdown（LaTeX 公式原样输出）")
    parser.add_argument("docx", nargs="?", default=str(src_dir / "test_all.docx"),
                        help="输入 docx 路径（默认同级 test_all.docx）")
    parser.add_argument("md", nargs="?", default=None,
                        help="输出 md 路径（默认与输入同名、后缀 .md）")
    args = parser.parse_args()

    docx_path = Path(args.docx)
    if not docx_path.is_absolute():
        docx_path = (src_dir / docx_path).resolve()
    if not docx_path.exists():
        print(f"文件不存在: {docx_path}", file=sys.stderr)
        sys.exit(1)

    md_path = Path(args.md) if args.md else docx_path.with_suffix(".md")
    if not md_path.is_absolute():
        md_path = (src_dir / md_path).resolve()

    markdown, missing = docx_to_markdown(docx_path, md_path.parent)
    md_path.write_text(markdown, encoding="utf-8")

    print(f"转换完成: {docx_path.name} → {md_path}")
    print(f"  $ 定界符共 {markdown.count('$')} 个（{markdown.count('$') // 2} 对），"
          f"残留转义 \\$: {markdown.count(chr(92) + '$')} 个")
    if missing:
        print(f"  ! 有 {len(missing)} 条公式未能在转换结果中定位，保持 anydoc 原样：",
              file=sys.stderr)
        for formula in missing[:10]:
            print("   ", repr(formula), file=sys.stderr)


if __name__ == "__main__":
    main()
