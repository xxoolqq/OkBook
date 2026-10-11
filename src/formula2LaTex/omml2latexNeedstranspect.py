# -*- coding: utf-8 -*-
r"""omml2latexNeedstranspect.py - OMML 公式转 LaTeX（transpect/mml2tex + SaxonC）

转换链路（XSLT 2.0，基于 saxonche/SaxonC-HE 执行）:
  OMML (m:oMath)
    --omml2mathml.xsl (Microsoft, XSLT 1.0)-->  MathML (m:math)
    --transpect mml2tex.xsl (XSLT 2.0)-->  LaTeX

transpect/mml2tex 说明（https://github.com/transpect/mml2tex）:
  - 主样式表 transpect/mml2tex/xsl/mml2tex.xsl（master 分支原样文件，未改动），
    入口为 mode="mathml2tex" 匹配 MathML 的 math 根元素
  - 依赖链（均从 GitHub 下载原文件，按上游仓库目录结构镜像存放）:
      mml2tex/xsl/function-names.xsl
      mml2tex/texmap/texmap.xml + texmap-upgreek.xml   (Unicode→LaTeX 字符映射)
      xslt-util/colors/xsl/colors.xsl + colors.mappings.xsl
      xslt-util/hex/xsl/hex.xsl
      xslt-util/num/xsl/num.xsl + num-3.0.xsl
  - 上游以绝对 URI 引用 transpect.io 域名（colors/hex），为离线可用，
    transpect/catalog.xml 将其重定向到本地镜像（saxonche 的 set_catalog_files）
  - 本模块内置驱动样式表（ASCII 注释，规避 SaxonC stylesheet_text 编码问题），
    仅负责调用 mml2tex.xsl 的 mathml2tex 模式，未覆盖其任何模板/逻辑

transpect 输出为标准 LaTeX（\frac、\sqrt、\pm 等，无自定义宏依赖），
对 KaTeX/MathJax/pdflatex 均友好，比 Carlisle pmml2tex 的输出更干净。

依赖:
  pip install saxonche lxml

目录要求（与本模块同级）:
  omml2mathml.xsl
  transpect/catalog.xml
  transpect/mml2tex/...   (xsl + texmap)
  transpect/xslt-util/... (colors / hex / num)

用法示例:
  python omml2latexNeedstranspect.py formula.xml    # OMML XML 文件 → LaTeX
  python omml2latexNeedstranspect.py input.docx     # 提取 docx 中全部公式并转换，
                                                    # 同时输出 input_latex.docx
                                                    # （公式替换为 $...$/$$...$$ 文本）
  python omml2latexNeedstranspect.py input.docx -o out.docx
  python omml2latexNeedstranspect.py input.docx --display
"""

import argparse
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree

# OMML / MathML 命名空间
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_PARA = f"{{{M}}}oMathPara"
M_MATH = f"{{{M}}}oMath"
MML = "http://www.w3.org/1998/Math/MathML"
# Word 命名空间（写回 docx 时构造 w:p / w:r / w:t）
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _wq(tag: str) -> str:
    """构造 w: 命名空间限定标签。"""
    return f"{{{W}}}{tag}"

XSL_DIR = Path(__file__).resolve().parent
OMML2MML_XSL = XSL_DIR / "omml2mathml.xsl"
MML2TEX_XSL = XSL_DIR / "transpect" / "mml2tex" / "xsl" / "mml2tex.xsl"
TEXMAP_XML = XSL_DIR / "transpect" / "mml2tex" / "texmap" / "texmap.xml"
CATALOG_XML = XSL_DIR / "transpect" / "catalog.xml"

# MathML → LaTeX 驱动: 仅调用 transpect mml2tex.xsl 的 mathml2tex 模式
# (注释保持 ASCII, 避免 SaxonC 编译 stylesheet_text 时的编码问题)
DRIVER_XSLT = f"""<xsl:stylesheet version="2.0"
  xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
  xmlns:mml="http://www.w3.org/1998/Math/MathML">
  <xsl:import href="{MML2TEX_XSL.as_uri()}"/>
  <xsl:output method="text" encoding="UTF-8"/>
  <xsl:template match="/">
    <xsl:apply-templates select="//mml:math[1]" mode="mathml2tex"/>
  </xsl:template>
</xsl:stylesheet>"""

# saxonche 单例（进程内复用，避免重复加载/编译）
_proc = None
_exe_omml2mml = None
_exe_mml2tex = None


def _get_executables():
    """懒加载 SaxonC 处理器并预编译两份样式表（含 catalog 离线重定向）。"""
    global _proc, _exe_omml2mml, _exe_mml2tex
    if _proc is None:
        missing = [p for p in (OMML2MML_XSL, MML2TEX_XSL, TEXMAP_XML, CATALOG_XML)
                   if not p.exists()]
        if missing:
            raise FileNotFoundError("缺少文件: " + "; ".join(map(str, missing)))
        from saxonche import PySaxonProcessor
        _proc = PySaxonProcessor(license=False)
        # catalog: 把 http://transpect.io/... 导入重定向到本地镜像（离线可用）
        _proc.set_catalog_files([str(CATALOG_XML)])
        _exe_omml2mml = _proc.new_xslt30_processor().compile_stylesheet(
            stylesheet_file=str(OMML2MML_XSL))
        _exe_mml2tex = _proc.new_xslt30_processor().compile_stylesheet(
            stylesheet_text=DRIVER_XSLT)
    return _proc, _exe_omml2mml, _exe_mml2tex


def close():
    """释放 SaxonC 资源（可选调用）。"""
    global _proc, _exe_omml2mml, _exe_mml2tex
    _proc = _exe_omml2mml = _exe_mml2tex = None


def _clean(latex: str) -> str:
    """去除输出首尾空白并压缩空行。"""
    return re.sub(r"\n\s*\n+", "\n", latex).strip()


# \text{...} 块内需要还原为文本字符的数学模式命令。
# transpect/mml2tex 会把冒号统一输出为 \colon，但 \colon 仅数学模式合法，
# 落在 \text{} 文本模式内会被 KaTeX/MathJax 拒绝（is only supported in math
# mode）；中文试卷里这些位置本就是中文全角冒号“：”。
_TEXT_MODE_CMD = {
    r"\colon": "：",
}


def _sanitize_text_inner(inner: str) -> str:
    """清洗单个 ``\\text{...}`` 块的内部文本。

    块内用 ``$...$`` 包裹的数学片段保持不动，仅替换纯文本区的数学命令。
    """
    parts = re.split(r"(\$[^$]*\$)", inner)
    for idx, seg in enumerate(parts):
        if seg.startswith("$") and seg.endswith("$") and len(seg) >= 2:
            continue  # 数学片段，保持原样
        for cmd, ch in _TEXT_MODE_CMD.items():
            seg = seg.replace(cmd, ch)
        parts[idx] = seg
    return "".join(parts)


def _sanitize_text_mode(latex: str) -> str:
    """清洗 ``\\text{...}`` 文本模式块内的非法数学命令。

    逐块定位 ``\\text{`` 并按花括号配平找到块结束位置，避免误伤数学区
    （数学区里的 ``\\colon`` 表示比例冒号，是合法的）。
    """
    out = []
    i, n = 0, len(latex)
    marker = r"\text{"
    mlen = len(marker)
    while i < n:
        j = latex.find(marker, i)
        if j < 0:
            out.append(latex[i:])
            break
        out.append(latex[i:j])
        k = j + mlen
        depth = 1
        while k < n and depth > 0:
            if latex[k] == "{":
                depth += 1
            elif latex[k] == "}":
                depth -= 1
            k += 1
        inner = latex[j + mlen:k - 1]
        out.append(marker)
        out.append(_sanitize_text_inner(inner))
        out.append("}")
        i = k
    return "".join(out)


_MATHRM_RE = re.compile(r"\\mathrm\{([^{}]*)\}")


def _merge_mathrm_letters(latex: str) -> str:
    """合并 ``\\mathrm{l n }`` 这类被空格拆开的多字母函数名。

    transpect/mml2tex 对多字母函数名（OMML ``m:fName``，如 ln/sin）会
    逐字母输出为 ``\\mathrm{l n }``，LaTeX 渲染成 "l n"；纯字母+空格的
    内容合并为 ``\\mathrm{ln}``。含其他命令/符号的块保持不动。
    """
    def _sub(m):
        inner = m.group(1)
        if re.fullmatch(r"[A-Za-z\s]+", inner) and " " in inner.strip():
            return "\\mathrm{" + re.sub(r"\s+", "", inner) + "}"
        return m.group(0)

    return _MATHRM_RE.sub(_sub, latex)


def _clean_compat(latex: str) -> str:
    """调用 tools.latex_cleaner 做引擎兼容清洗（旧式语法/Unicode/全角标点/空格）。

    懒加载：包内调用时 src 在 sys.path；本文件直接以脚本运行时补入 src 路径。
    cleaner 缺失时静默跳过，不阻断主链路。
    """
    if not latex:
        return latex
    try:
        from tools.latex_cleaner import clean_latex
    except ImportError:
        sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
        try:
            from tools.latex_cleaner import clean_latex
        except ImportError:
            return latex
    return clean_latex(latex)


def _omml_doc_to_latex(omml_xml: str, display: bool) -> str:
    """单个 OMML XML 字符串 → LaTeX: 先 OMML→MathML，再 transpect MathML→TeX。"""
    proc, exe1, exe2 = _get_executables()
    omml_node = proc.parse_xml(xml_text=omml_xml)
    mathml_val = exe1.transform_to_value(xdm_node=omml_node)
    mathml_node = mathml_val.item_at(0) if mathml_val.size else mathml_val
    latex_val = exe2.transform_to_value(xdm_node=mathml_node)
    latex = (latex_val.item_at(0).string_value
             if latex_val.size else "").strip()
    latex = _clean(latex)
    latex = _sanitize_text_mode(latex)
    latex = _merge_mathrm_letters(latex)
    # 最后统一过 tools.latex_cleaner：全角标点/Unicode 符号/空格等归一
    latex = _clean_compat(latex)
    if display and latex:
        latex = "\\[" + latex + "\\]"
    return latex


def _serializable(node) -> str:
    """lxml 元素序列化为带命名空间声明的 XML 字符串。"""
    return etree.tostring(node, encoding="unicode")


def omml_to_latex(omml_xml: str, display: bool = False) -> str:
    """将 OMML XML 字符串（可含多个公式）转换为 LaTeX。

    :param omml_xml: 以 m:oMath / m:oMathPara 为根的 XML，或包含它们的任意 XML
    :param display: 显示公式时用 \\[...\\] 包裹
    :return: LaTeX 字符串（多公式时按顺序换行连接）
    """
    root = etree.fromstring(omml_xml.encode("utf-8"))
    parts = []
    # oMathPara（显示公式）优先单独处理，避免其内层 oMath 重复计入
    for para in root.iter(M_PARA):
        parts.append(_omml_doc_to_latex(_serializable(para), display))
    for om in root.iter(M_MATH):
        if any(anc.tag == M_PARA for anc in om.iterancestors()):
            continue
        parts.append(_omml_doc_to_latex(_serializable(om), display))
    return "\n".join(p for p in parts if p)


def extract_omml_from_docx(docx_path: str) -> list:
    """从 docx 提取全部 OMML 公式并转为 LaTeX。

    :return: [{"type": "display"|"inline", "latex": str, "omml": str}, ...]
    """
    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml")
    root = etree.fromstring(xml)
    results = []
    for para in root.iter(M_PARA):
        omml = _serializable(para)
        try:
            latex = _omml_doc_to_latex(omml, display=True)
        except Exception as e:
            latex = f"% 转换失败: {type(e).__name__}: {e}"
        if latex:
            results.append({"type": "display", "latex": latex, "omml": omml})
    for om in root.iter(M_MATH):
        if any(anc.tag == M_PARA for anc in om.iterancestors()):
            continue
        omml = _serializable(om)
        try:
            latex = _omml_doc_to_latex(omml, display=False)
        except Exception as e:
            latex = f"% 转换失败: {type(e).__name__}: {e}"
        if latex:
            results.append({"type": "inline", "latex": latex, "omml": omml})
    return results


def _make_text_run(text: str):
    """构造 ``w:r > w:t`` 文本 run（保留首尾空格）。"""
    r = etree.Element(_wq("r"))
    t = etree.SubElement(r, _wq("t"))
    t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def convert_docx(docx_path: str, output_path: str) -> int:
    """将 docx 中全部 OMML 公式替换为 LaTeX 文本并另存为新 docx。

    - 行内公式（``m:oMath``）替换为同段落内的 ``$...$`` 文本 run；
    - 显示公式（``m:oMathPara``）替换为仅含 ``$$...$$`` 的新段落；
    - 嵌套在其他公式内的 ``m:oMath`` 不单独处理（随外层公式整体转换）；
    - 转换失败的公式保留原节点不动。

    :param docx_path: 输入 docx 路径
    :param output_path: 输出 docx 路径
    :return: 成功替换的公式数量
    """
    from docx import Document

    doc = Document(docx_path)
    root = doc.element

    # 快照收集目标节点：oMathPara 整体替换；oMath 仅处理顶层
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
            latex = _omml_doc_to_latex(_serializable(node), display=False)
        except Exception as e:
            print(f"  ! 公式转换失败，保留原节点: {type(e).__name__}: {e}")
            continue
        if not latex:
            continue

        if is_display:
            if parent.tag == _wq("p"):
                # oMathPara 位于 w:p 内：原位替换为 $$...$$ 文本 run。
                # 注意不能替换为新 w:p——w:p 嵌套 w:p 是非法 OOXML，Word 无法打开
                parent.replace(node, _make_text_run(f"$${latex}$$"))
            else:
                # body 等块级容器：替换为仅含 $$...$$ 的独立段落
                new_p = etree.Element(_wq("p"))
                new_p.append(_make_text_run(f"$${latex}$$"))
                parent.replace(node, new_p)
        else:
            # 行内公式：原位替换为 $...$ 文本 run
            parent.replace(node, _make_text_run(f"${latex}$"))
        count += 1

    doc.save(output_path)
    return count


def main():
    ap = argparse.ArgumentParser(
        description="OMML 公式转 LaTeX (omml2mathml.xsl + transpect/mml2tex + SaxonC)")
    ap.add_argument("inputs", nargs="+", help=".docx 或 .xml/.omml 文件")
    ap.add_argument("--display", action="store_true",
                    help="XML 输入的公式用 \\[...\\] 包裹（docx 输入自动区分显示/行内）")
    ap.add_argument("-d", "--dump", default=None, help="LaTeX 结果输出到文本文件")
    ap.add_argument("-o", "--out", default=None,
                    help="转换后 docx 输出路径（仅当输入为单个 docx 时生效；"
                         "缺省在输入旁生成 <名称>_latex.docx）")
    args = ap.parse_args()

    docx_inputs = [s for s in args.inputs if s.lower().endswith(".docx")]
    blocks = []
    for src in args.inputs:
        if not Path(src).exists():
            print(f"  ! 找不到: {src}")
            continue
        if src.lower().endswith(".docx"):
            results = extract_omml_from_docx(src)
            if not results:
                print(f"  ! {src}: 未找到 OMML 公式")
                continue
            body = "\n\n".join(f"% {r['type']}\n{r['latex']}" for r in results)

            # 写回转换后的 docx：公式替换为 $...$ / $$...$$ 文本
            if args.out and len(docx_inputs) == 1:
                out_docx = args.out
            else:
                if args.out and len(docx_inputs) > 1:
                    print("  ! --out 仅支持单个 docx 输入，多文件改用自动命名")
                p = Path(src)
                out_docx = str(p.with_name(p.stem + "_latex.docx"))
            try:
                replaced = convert_docx(src, out_docx)
                print(f"  → 转换后 docx: {out_docx}（替换 {replaced} 处公式）")
            except Exception as e:
                print(f"  ! docx 写回失败: {type(e).__name__}: {e}")
        else:
            body = omml_to_latex(Path(src).read_text(encoding="utf-8"),
                                 display=args.display)
            if not body:
                print(f"  ! {src}: 未找到 OMML 公式")
                continue
        blocks.append(f"### {src}\n{body}")
        print(body)

    if args.dump and blocks:
        Path(args.dump).write_text("\n\n".join(blocks) + "\n", encoding="utf-8")
        print(f"结果已写入: {args.dump}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
