# -*- coding: utf-8 -*-
"""png2latex.py - 截图数学公式转 LaTeX（基于 pix2text）

功能:
  - 单张纯公式截图 → LaTeX（公式识别 MFR）
  - 含文字+公式的混合截图 → Markdown（公式以 $...$ / $$...$$ 内嵌）
  - 批量转换目录下所有图片
  - 批量识别 docx 文档内嵌的公式图片并替换为 LaTeX 文本（写回新 docx）

依赖:
  pip install pix2text python-docx
  首次运行会自动下载模型（约几百 MB），存于 %APPDATA%\\pix2text 目录。

用法示例:
  python png2latex.py formula.png                 # 纯公式截图 → LaTeX
  python png2latex.py mixed.png --mixed           # 文字+公式混合截图 → Markdown
  python png2latex.py pics -d result.txt          # 批量转换目录，结果写入文件
  python png2latex.py --docx                      # 转换同级目录 test.docx → test_png.docx
"""

import argparse
import contextlib
import io
import logging
import os
import re
import subprocess
import sys
import tempfile
import warnings

_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")

_p2t_instance = None

# 模型加载/推理时会产生大量噪音的第三方日志器
_NOISY_LOGGERS = (
    "transformers", "optimum", "onnxruntime", "huggingface_hub", "pymupdf",
)


@contextlib.contextmanager
def _silence_model_output():
    """静默 pix2text 底层库（transformers/optimum/tqdm/pymupdf）的输出。

    抑制内容：warnings 警告（如 use_fast 提示）、logging 日志（如 ONNX
    文件名回退提示）、tqdm 进度条与库自身的 print。异常仍正常抛出，
    不影响调用方的错误处理。
    """
    saved_levels = {}
    for name in _NOISY_LOGGERS:
        lg = logging.getLogger(name)
        saved_levels[name] = lg.level
        lg.setLevel(logging.CRITICAL)
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            with contextlib.redirect_stdout(io.StringIO()), \
                 contextlib.redirect_stderr(io.StringIO()):
                yield
    finally:
        for name, lvl in saved_levels.items():
            logging.getLogger(name).setLevel(lvl)


def get_p2t():
    """延迟初始化 Pix2Text（加载模型较慢，全局复用单例）。"""
    global _p2t_instance
    if _p2t_instance is None:
        with _silence_model_output():
            from pix2text import Pix2Text
            _p2t_instance = Pix2Text.from_config()
    return _p2t_instance


def _formula_item_to_latex(item) -> str:
    """兼容 pix2text 不同版本的返回结构，提取 LaTeX 文本。"""
    # 1.1.x: Segment/LatexFormula 对象，带 latex 属性
    latex = getattr(item, "latex", None)
    if latex:
        return latex
    # 旧版: (position, latex) 元组
    if isinstance(item, (tuple, list)) and len(item) == 2:
        return str(item[1])
    return str(item)


def image_to_latex(img_path: str) -> str:
    """将一张纯公式截图转为 LaTeX 字符串（多个公式用换行连接）。

    :param img_path: 图片路径
    :return: LaTeX 公式字符串
    """
    p2t = get_p2t()
    with _silence_model_output():
        formulas = p2t.recognize_formula(img_path)
    if not formulas:
        return ""
    # return_text=True 时返回 str 或 List[str]
    if isinstance(formulas, str):
        return formulas
    return "\n".join(_formula_item_to_latex(f) for f in formulas)


def image_to_markdown(img_path: str) -> str:
    """识别文字+公式混合截图，公式以 $...$ 内嵌，返回 Markdown 文本。"""
    p2t = get_p2t()
    with _silence_model_output():
        result = p2t.recognize_text_formula(img_path, return_text=True)
    if isinstance(result, str):
        return result
    # 返回列表时，逐项拼接文本
    parts = []
    for item in result:
        text = getattr(item, "text", None) or getattr(item, "latex", None)
        if text:
            parts.append(text)
        elif isinstance(item, (tuple, list)) and item:
            parts.append(str(item[-1]))
    return "\n".join(parts)


def collect_images(inputs) -> list:
    """解析输入：文件或目录 → 图片路径列表。"""
    files = []
    for item in inputs:
        if os.path.isdir(item):
            for f in sorted(os.listdir(item)):
                if f.lower().endswith(_IMAGE_EXTS):
                    files.append(os.path.join(item, f))
        elif os.path.isfile(item):
            files.append(item)
        else:
            print(f"  ! 跳过 (找不到): {item}")
    return files


# ============================ docx 公式图片批量转换 ============================
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_VML_NS = "urn:schemas-microsoft-com:vml"


def _iter_docx_paragraphs(doc):
    """遍历 docx 正文与表格单元格中的所有段落（python-docx Paragraph 对象）。"""
    for para in doc.paragraphs:
        yield para
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    yield para


def _run_has_image(run_elem, qn) -> bool:
    """检测 ``w:r`` 是否含图片（``w:drawing`` 或旧式 ``w:pict``）。"""
    for child in run_elem:
        if child.tag in (qn("w:drawing"), qn("w:pict")):
            return True
    return False


def _extract_image_rel_ids(run_elem, qn) -> list:
    """提取 ``w:r`` 中所有图片的关系 ID（DrawingML ``r:embed`` / VML ``r:id``）。"""
    rel_ids = []
    for blip in run_elem.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        if rid:
            rel_ids.append(rid)
    for img in run_elem.iter(f"{{{_VML_NS}}}imagedata"):
        rid = img.get(qn("r:id"))
        if rid:
            rel_ids.append(rid)
    return rel_ids


def _run_text(run_elem, qn) -> str:
    """获取 ``w:r`` 中所有 ``w:t`` 文本拼接。"""
    return "".join(t.text or "" for t in run_elem.iter(qn("w:t")))


# WMF/EMF 矢量公式的渲染参数（PIL 在 Windows 上按 DPI 光栅化，默认仅
# 72 DPI，字形过小识别率极差；先高 DPI 渲染再按公式形状降采样）
_WMF_RENDER_DPI = 300     # 矢量高 DPI 渲染（GDI+ 原生渲染，清晰无锯齿）
_WIDE_TARGET_H = 48       # 宽扁图（单行公式）降采样目标高度
_TALL_TARGET_H = 384      # 高/方形图（多行、大括号、叠式分式）目标高度

# Windows 原生 GDI+ 渲染 WMF/EMF 的 PowerShell 脚本（保真度与 Word 一致；
# PIL 内置 drawwmf 对部分字体会画成粗体重叠，GDI+ 无此问题）
_GDI_RENDER_PS1 = r'''
param([string]$Wmf, [string]$OutPng, [double]$Dpi = 300)
Add-Type -AssemblyName System.Drawing
$img = [System.Drawing.Image]::FromFile($Wmf)
$pd = $img.PhysicalDimension
$w = [int][math]::Round(($pd.Width  / 100.0) / 25.4 * $Dpi)
$h = [int][math]::Round(($pd.Height / 100.0) / 25.4 * $Dpi)
if ($w -lt 4) { $w = 4 }
if ($h -lt 4) { $h = 4 }
$bmp = New-Object System.Drawing.Bitmap($w, $h)
$bmp.SetResolution([float]$Dpi, [float]$Dpi)
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.Clear([System.Drawing.Color]::White)
$g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$g.DrawImage($img, [System.Drawing.Rectangle]::new(0, 0, $w, $h))
$bmp.Save($OutPng, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose(); $img.Dispose()
'''


def _render_wmf_gdi(blob: bytes, dpi: int):
    """用 Windows 原生 GDI+（经 PowerShell）高保真渲染 WMF/EMF。

    :return: PIL 图像；非 Windows / 调用失败时返回 ``None``
    """
    if not sys.platform.startswith("win"):
        return None
    from PIL import Image

    ps1 = os.path.join(tempfile.gettempdir(), "png2latex_wmf_render.ps1")
    wmf_path = png_path = None
    try:
        with open(ps1, "w", encoding="utf-8-sig") as f:
            f.write(_GDI_RENDER_PS1)
        with tempfile.NamedTemporaryFile(suffix=".wmf", delete=False) as tf:
            tf.write(blob)
            wmf_path = tf.name
        fd, png_path = tempfile.mkstemp(suffix=".png")
        os.close(fd)
        r = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
             "-File", ps1, "-Wmf", wmf_path, "-OutPng", png_path,
             "-Dpi", str(dpi)],
            capture_output=True, timeout=90,
        )
        if r.returncode != 0 or not os.path.exists(png_path):
            return None
        im = Image.open(png_path)
        im.load()  # 读入内存后即可删除临时文件
        return im
    except Exception:
        return None
    finally:
        for p in (wmf_path, png_path):
            if p and os.path.exists(p):
                try:
                    os.unlink(p)
                except OSError:
                    pass

# 识别退化（模型对超宽/异常输入反复生成 \! 或重复片段）检测
_DEGEN_LENGTH = 240       # 正常单张公式结果超过此长度视为异常
_DEGEN_BANG_COUNT = 12    # \!（负薄空格）出现次数超过此值视为异常
_DEGEN_REPEAT_RE = re.compile(r"(.{6,}?)\1{3,}")  # 任意 6+ 字符片段重复 4 次以上
_OPERATORNAME_RE = re.compile(r"\\operatorname\{([^{}]*)\}")


def _render_vector_image(blob: bytes, ext: str):
    """WMF/EMF 矢量图高保真渲染并按形状自适应降采样，返回 PIL 图像。

    模型对单行公式的最佳输入高度约 40~60px，对多行/大括号/叠式分式则需要
    大尺寸；因此高 DPI 渲染后：宽扁图（宽 ≥ 高，多为单行）按高 48px
    降采样，高/方形图（多行、堆叠分式）保留至不超过 384px 高。

    渲染优先用 Windows 原生 GDI+（保真度与 Word 一致，PIL 内置 drawwmf
    对部分字体会画成粗体重叠导致无法识别），失败时回退 PIL。
    其他格式返回 ``None``（按原位图处理）。
    """
    if ext.lower().lstrip(".") not in ("wmf", "emf"):
        return None
    from PIL import Image

    # 优先 GDI+ 原生渲染；失败回退 PIL 的 drawwmf
    im = _render_wmf_gdi(blob, _WMF_RENDER_DPI)
    if im is None:
        im = Image.open(io.BytesIO(blob))
        im.load(dpi=_WMF_RENDER_DPI)
    w, h = im.size
    target_h = _WIDE_TARGET_H if w >= h else _TALL_TARGET_H
    if h > target_h:
        scale = target_h / h
        im = im.resize((max(1, int(w * scale)), target_h), Image.LANCZOS)
    return im


def _clean_latex(latex: str) -> str:
    """清洗识别结果中的微调命令噪音。

    - 删除模型反复输出的负薄间距 ``\\!``（Word 转换场景无意义）；
    - 合并被模型误拆的函数名字母，如 ``\\operatorname{t a n}`` →
      ``\\operatorname{tan}``（避免渲染为 t·a·n）；
    - 数字无需加粗，``\\mathbf{1}`` → ``1``；
    - 最后统一过 ``tools.latex_cleaner``：旧式字体命令、Unicode 数学符号、
      全角标点、上下标冗余空格等归一。
    """
    latex = latex.replace("\\!", "")
    latex = re.sub(r"\\mathbf\{(\d)\}", r"\1", latex)

    def _join_operator(m):
        inner = m.group(1)
        # 仅处理纯字母/数字被空格拆开的情况
        if re.fullmatch(r"[A-Za-z0-9\s]+", inner) and " " in inner.strip():
            return "\\operatorname{" + re.sub(r"\s+", "", inner) + "}"
        return m.group(0)

    latex = _OPERATORNAME_RE.sub(_join_operator, latex)
    latex = latex.strip()
    try:
        from tools.latex_cleaner import clean_latex
    except ImportError:
        # 直接以脚本运行（src 不在 sys.path）时补入 src 目录
        sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        try:
            from tools.latex_cleaner import clean_latex
        except ImportError:
            return latex
    return clean_latex(latex)


def _is_degenerate(latex: str) -> bool:
    """检测识别结果是否退化（长度失控 / ``\\!`` 堆叠 / 片段重复）。

    退化为识别失败的表现，调用方应保留原图片而不是写入垃圾 LaTeX。
    """
    if not latex or len(latex) > _DEGEN_LENGTH:
        return True
    if latex.count("\\!") >= _DEGEN_BANG_COUNT:
        return True
    if _DEGEN_REPEAT_RE.search(latex):
        return True
    return False


def _recognize_blob(blob: bytes, ext: str) -> str:
    """把图片二进制数据准备为模型友好输入并识别为 LaTeX。

    WMF/EMF 矢量图先高 DPI 渲染再自适应降采样（见
    :func:`_render_vector_image`）；结果经清洗，退化（识别失控）时返回空
    串，调用方据此保留原图。临时文件结束后删除。
    """
    import tempfile

    tmp_path = None
    try:
        im = _render_vector_image(blob, ext)
        if im is not None:
            tmp_path = tempfile.NamedTemporaryFile(
                suffix=".png", delete=False
            ).name
            im.save(tmp_path)
        else:
            with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
                tmp.write(blob)
                tmp_path = tmp.name
        with _silence_model_output():
            raw = image_to_latex(tmp_path)
        # 退化检测必须在清洗前（清洗会删除 \\!）
        if _is_degenerate(raw):
            return ""
        return _clean_latex(raw)
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass


def convert_docx(docx_path: str, out_path: str) -> int:
    """识别 docx 中所有内嵌公式图片并替换为 LaTeX 文本，另存为新 docx。

    - 逐段落（含表格单元格）扫描含 ``w:drawing`` / ``w:pict`` 的 Run；
    - 提取图片二进制，逐张调用 :func:`image_to_latex` 识别；
    - 识别成功的图片替换为 ``$...$``（行内）或 ``$$...$$``（图片为段落
      唯一内容时）文本 Run；识别失败的图片保留原样。

    :param docx_path: 输入 docx 路径
    :param out_path: 输出 docx 路径
    :return: 成功替换的公式图片数
    """
    from docx import Document
    from docx.oxml.ns import qn
    from lxml import etree

    doc = Document(str(docx_path))
    count = 0

    for para in _iter_docx_paragraphs(doc):
        para_elem = para._element
        # 快照 Run 列表，避免边遍历边修改
        for run_elem in [c for c in para_elem if c.tag == qn("w:r")]:
            if not _run_has_image(run_elem, qn):
                continue

            rel_ids = _extract_image_rel_ids(run_elem, qn)
            if not rel_ids:
                continue

            latex_parts = []
            for rid in rel_ids:
                try:
                    part = doc.part.related_parts[rid]
                    blob = part.blob
                    ext = part.partname.ext or ".png"
                except (KeyError, AttributeError):
                    continue
                if not blob:
                    continue
                try:
                    latex = _recognize_blob(blob, ext)
                except Exception as e:
                    print(f"  ! 图片识别失败: {type(e).__name__}: {e}")
                    latex = ""
                if latex:
                    latex_parts.append(latex.strip())

            if not latex_parts:
                continue  # 全部识别失败，保留原图

            # 图片为段落唯一实质内容 → 显示公式 $$...$$，否则行内 $...$
            is_display = all(
                c.tag != qn("w:r")
                or c is run_elem
                or not _run_text(c, qn).strip()
                for c in para_elem
            )
            wrapper = "$$" if is_display else "$"
            text = "".join(f"{wrapper}{lp}{wrapper}" for lp in latex_parts)

            # 用新文本 Run 原位替换图片 Run
            insert_idx = list(para_elem).index(run_elem)
            new_r = etree.Element(qn("w:r"))
            new_t = etree.SubElement(new_r, qn("w:t"))
            new_t.set(_XML_SPACE, "preserve")
            new_t.text = text
            para_elem.insert(insert_idx, new_r)
            para_elem.remove(run_elem)
            count += len(latex_parts)

    doc.save(str(out_path))
    return count


def test_docx() -> int:
    """测试入口：转换本文件同级目录的 ``test.docx`` → ``test_png.docx``。

    :return: 进程退出码（0 成功 / 1 失败）
    """
    here = os.path.dirname(os.path.abspath(__file__))
    src = os.path.join(here, "test.docx")
    out = os.path.join(here, "test_png.docx")

    print("=" * 60)
    print("【测试】png2latex 批量识别 docx 公式图片")
    print("=" * 60)
    if not os.path.isfile(src):
        print(f"  ✗ 文件不存在: {src}")
        return 1

    print(f"  输入: {src}")
    print(f"  输出: {out}")
    try:
        count = convert_docx(src, out)
    except ImportError as e:
        print(f"  ✗ 缺少依赖: {e}（请执行 pip install python-docx pix2text）")
        return 1
    except Exception as e:
        print(f"  ✗ 异常: {type(e).__name__}: {e}")
        return 1

    print(f"  转换公式图片数: {count}")

    # 打印转换后的文档文本，便于人工核对
    try:
        from docx import Document

        out_doc = Document(out)
        full_text = "\n".join(
            p.text for p in out_doc.paragraphs if p.text.strip()
        )
        print("  转换后文本:")
        print(full_text)
    except Exception:
        pass
    return 0


def main():
    ap = argparse.ArgumentParser(description="截图数学公式转 LaTeX (pix2text)")
    ap.add_argument("inputs", nargs="*", help="图片文件或目录路径")
    ap.add_argument("--mixed", action="store_true",
                    help="按「文字+公式混合截图」识别，输出 Markdown（默认按纯公式图识别）")
    ap.add_argument("-d", "--dump", default=None,
                    help="结果输出到文本文件（默认打印到控制台）")
    ap.add_argument("--docx", action="store_true",
                    help="测试模式：识别本文件同级目录 test.docx 中的公式图片，"
                         "替换为 LaTeX 后输出 test_png.docx")
    args = ap.parse_args()

    # docx 测试模式：转换同级目录 test.docx → test_png.docx
    if args.docx:
        return test_docx()

    if not args.inputs:
        ap.print_help()
        return 1

    files = collect_images(args.inputs)
    if not files:
        print("未找到任何图片文件")
        return 1

    lines = []
    for i, src in enumerate(files, 1):
        print(f"[{i}/{len(files)}] {src}")
        try:
            text = image_to_markdown(src) if args.mixed else image_to_latex(src)
            if not text:
                print("  ! 未识别到内容")
                continue
            lines.append(f"### {os.path.basename(src)}\n{text}")
            print(text)
        except ImportError:
            print("错误: 未安装 pix2text，请先执行 pip install pix2text")
            return 2
        except Exception as e:
            print(f"  ! 失败: {type(e).__name__}: {e}")

    if args.dump and lines:
        with open(args.dump, "w", encoding="utf-8") as f:
            f.write("\n\n".join(lines) + "\n")
        print(f"结果已写入: {args.dump}")
    return 0


if __name__ == "__main__":
    # 直接运行即测试：转换本文件同级目录 test.docx → test_png.docx
    sys.exit(test_docx())
