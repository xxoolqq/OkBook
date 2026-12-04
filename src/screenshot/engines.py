# -*- coding: utf-8 -*-
"""截屏识别的识别后端与输入归一化。

两个后端：
- ``recognize_mathcraft``：MathCraft OCR（ONNX-only，无 torch 依赖）。模型缓存在
  ``%APPDATA%\\MathCraft\\models``（可用环境变量 ``MATHCRAFT_HOME`` 改路径），
  首次使用需下载 formula-det + formula-rec 约 168 MB。
- ``recognize_pix2text``：复用 ``formula2LaTex/png2latex`` 的识别/清洗/退化检测管线。

混排（同一张图里文字 + 公式）同样有两个后端，输出 Markdown：
- ``recognize_mixed``（MathCraft，需另加文字检测/识别模型）；
- ``recognize_pix2text_mixed``（pix2text ``recognize_text_formula``）。

输入归一化（两个后端共用，必做）：先把图片合成到白底再转 RGB。MathCraft 的
``load_image_rgb`` 对「调色板 P + transparency」的 PNG 会转成黑底（PIL 会警告
``Palette images with Transparency``）；公式在黑底上不可见时会触发模型复读退化，
而 score 仍有 0.887 —— 不能只靠置信度阈值拦截，必须前置归一化。截屏得到的图
本来就不透明，但该步骤同时覆盖「从文件/剪贴板读入透明 PNG」的路径。

MathCraft 还会在识别过程中把 ``USE_TORCH``/``USE_TF``/``USE_FLAX`` 置 0。如果
transformers 恰好是在这次调用期间才**首次**进入进程，它的框架探测就会按「无
torch」分支固化成惰性模块，``transformers.generation`` 此后不再导出
``GenerationMixin``，pix2text/optimum 的导入会永久失败——事后恢复环境变量已
来不及（模块已进 ``sys.modules``）。因此识别时要登记「transformers 是否本来就
在内存里」，若是被这次调用带入的，事后连同 ``sys.modules`` 一并清除，让
pix2text 重新干净导入。
"""
from __future__ import annotations

import contextlib
import io
import os
import sys
import tempfile
import threading

from PIL import Image, ImageChops

# MathCraft 识图所需的两个模型
_MATHCRAFT_MODELS = ("mathcraft-formula-det", "mathcraft-formula-rec")
# 混排（文字 + 公式）另需文字检测/识别两个模型（合计约 18 MB）
_MATHCRAFT_MIXED_MODELS = _MATHCRAFT_MODELS + (
    "mathcraft-text-det", "mathcraft-text-rec")
# MathCraft 会改写、需识别前后复原的框架开关
_FRAMEWORK_FLAGS = ("USE_TORCH", "USE_TF", "USE_FLAX")

_runtime = None
_runtime_lock = threading.Lock()


# ============================ 输入归一化 ============================

def _open_image(image) -> Image.Image:
    """打开为 PIL 图像。

    注意：Pillow 的 ``Image.open`` 用 ``is_path()`` 判定入参，而它把 ``bytes``
    当成文件路径（``os.fspath``），Windows 下会把 PNG 字节流拿去当路径解码并抛
    ``UnicodeDecodeError: 'utf-8' codec can't decode byte 0x89``。故字节流必须
    自己包成 ``BytesIO``。
    """
    if isinstance(image, Image.Image):
        return image
    if isinstance(image, (bytes, bytearray, memoryview)):
        return Image.open(io.BytesIO(bytes(image)))
    return Image.open(image)


def to_white_rgb_image(image) -> Image.Image:
    """把图片合成到白底并转 RGB（消除调色板/alpha 导致的黑底）。

    ``image`` 可为路径、字节流（PNG/JPEG 等）或 PIL 图像。
    """
    im = _open_image(image)
    if im.mode == "P" and "transparency" in im.info:
        im = im.convert("RGBA")
    if im.mode in ("RGBA", "LA"):
        base = Image.new("RGBA", im.size, (255, 255, 255, 255))
        im = Image.alpha_composite(base, im)
    return im.convert("RGB")


def _trim_to_content(im: Image.Image, thresh: int = 24,
                     pad_ratio: float = 0.02) -> Image.Image:
    """裁掉四周空白，只留内容包围盒。

    框选时很难刚好贴合公式，留白过多会让两个识别模型都产生**看似正常的幻觉
    输出**（实测：1400×500 的画布中放一个公式，pix2text 给出
    ``\\Leftrightarrow\\hspace{-1.2cm}\\mathrm{dist}...``、
    MathCraft 给出 ``\\Phi\\alpha(S+\\beta)=...``，都是错的且不报错）。
    裁到内容后同一张图两者都立即给出正确结果。

    背景色取四角中位数，故深色底同样适用。
    """
    rgb = im.convert("RGB")
    width, height = rgb.size
    if width < 4 or height < 4:
        return rgb
    corners = [rgb.getpixel(p) for p in
               ((0, 0), (width - 1, 0), (0, height - 1), (width - 1, height - 1))]
    background = tuple(sorted(c[i] for c in corners)[1] for i in range(3))
    diff = ImageChops.difference(rgb, Image.new("RGB", rgb.size, background))
    mask = diff.convert("L").point(lambda v: 255 if v > thresh else 0)
    box = mask.getbbox()
    if not box:
        return rgb
    pad = int(max(1, min(width, height) * pad_ratio))
    box = (max(0, box[0] - pad), max(0, box[1] - pad),
           min(width, box[2] + pad), min(height, box[3] + pad))
    if (box[2] - box[0]) < 4 or (box[3] - box[1]) < 4:
        return rgb
    return rgb.crop(box)


def prepare_image(image) -> Image.Image:
    """识别前的统一预处理：白底合成 → 裁掉四周空白。

    ``image`` 可为路径、字节流（PNG/JPEG 等）或 PIL 图像。
    """
    return _trim_to_content(to_white_rgb_image(image))


# ============================ MathCraft 后端 ============================

def _get_mathcraft_runtime():
    """MathCraft 运行时单例（首次构造仅读 manifest，不加载模型）。"""
    global _runtime
    with _runtime_lock:
        if _runtime is None:
            from mathcraft_ocr import MathCraftRuntime
            _runtime = MathCraftRuntime(provider_preference="auto")
    return _runtime


def mathcraft_models_ready() -> bool:
    """formula 两个模型是否已全部就绪。"""
    try:
        states = _get_mathcraft_runtime().check_models()
    except Exception:
        return False
    return all(getattr(states.get(mid), "complete", False)
               for mid in _MATHCRAFT_MODELS)


def ensure_mathcraft_models(log=None, model_ids=None) -> None:
    """下载缺失的 MathCraft 模型（formula 两模型约 168 MB，混排另加约 18 MB）。"""
    model_ids = tuple(model_ids or _MATHCRAFT_MODELS)
    runtime = _get_mathcraft_runtime()
    states = runtime.check_models()
    missing = [mid for mid in model_ids
               if not getattr(states.get(mid), "complete", False)]
    if not missing:
        return
    if log:
        log(f"首次使用，下载 MathCraft 模型 {missing}（支持断点续传）...")
    runtime.download_models(model_ids=missing)
    if log:
        log("模型下载完成")


def _purge_transformers() -> None:
    """清掉 transformers 及其子模块，供下次干净导入（框架开关已复原）。"""
    for name in [n for n in sys.modules
                 if n == "transformers" or n.startswith("transformers.")]:
        sys.modules.pop(name, None)


@contextlib.contextmanager
def _mathcraft_isolated():
    """隔离 MathCraft 调用对进程的副作用（框架开关与 transformers 模块）。"""
    saved = {flag: os.environ.get(flag) for flag in _FRAMEWORK_FLAGS}
    had_transformers = "transformers" in sys.modules
    try:
        yield
    finally:
        # 复原框架开关，避免破坏同进程 pix2text 的 transformers 导入
        for flag, value in saved.items():
            if value is None:
                os.environ.pop(flag, None)
            else:
                os.environ[flag] = value
        # 若 transformers 是被本次调用带进内存的，说明它是在 USE_TORCH=0 下
        # 完成框架探测的，必须丢弃重来
        if not had_transformers:
            _purge_transformers()


def recognize_mathcraft(image, log=None) -> str:
    """MathCraft 识别公式图，返回 LaTeX 文本。"""
    with _mathcraft_isolated():
        runtime = _get_mathcraft_runtime()
        prepared = prepare_image(image)
        if log:
            log(f"输入预处理：{prepared.width}×{prepared.height} 像素")
        result = runtime.recognize_formula(prepared)
        if log:
            log(f"MathCraft provider={result.provider} "
                f"score={result.score:.3f}")
        return (result.text or "").strip()


def _join_inline(parts: list[str]) -> str:
    """同行片段拼接：相邻 ASCII 字母数字之间补空格，中文直接相连。"""
    if not parts:
        return ""
    joined = parts[0]
    for part in parts[1:]:
        need_space = (joined[-1].isascii() and joined[-1].isalnum()
                      and part[0].isascii() and part[0].isalnum())
        joined += (" " if need_space else "") + part
    return joined


def _blocks_to_text(blocks) -> str:
    """把 MathCraft 区块拼成 Markdown 文本。

    仅作兜底：0.3.1 的 ``recognize_mixed().text`` 在部分版面上返回空串（实测
    文字 + 公式的样本图返回 ``''``，而 ``blocks`` 内容完整），此时按区块顺序
    自行拼装：行内公式 ``$...$``、独立公式 ``$$...$$``、文字原样。
    """
    from mathcraft_ocr.layout import group_blocks_into_lines

    lines: list[str] = []
    for line in group_blocks_into_lines(list(blocks)):
        parts: list[str] = []
        for block in line:
            content = (block.text or "").strip()
            if not content:
                continue
            if block.kind == "isolated" or block.is_display is True:
                parts.append(f"$$\n{content}\n$$")
            elif block.kind in ("embedding", "formula"):
                parts.append(f"${content}$")
            else:
                parts.append(content)
        merged = _join_inline(parts)
        if merged:
            lines.append(merged)
    return "\n\n".join(lines)


def recognize_mixed(image, log=None) -> str:
    """MathCraft 混排识别（同一张图里文字 + 公式），返回 Markdown 文本。"""
    with _mathcraft_isolated():
        runtime = _get_mathcraft_runtime()
        ensure_mathcraft_models(log=log, model_ids=_MATHCRAFT_MIXED_MODELS)
        prepared = prepare_image(image)
        if log:
            log(f"输入预处理：{prepared.width}×{prepared.height} 像素")
        result = runtime.recognize_mixed(prepared)
        text = (result.text or "").strip()
        if not text:
            text = _blocks_to_text(result.blocks)
        if log:
            log(f"MathCraft provider={result.provider} 区块={len(result.blocks)}")
        return text


# ============================ pix2text 后端 ============================

def recognize_pix2text(image, log=None) -> str:
    """pix2text 识别公式图，返回 LaTeX 文本（含清洗与退化检测）。"""
    from formula2LaTex.png2latex import _recognize_blob

    prepared = prepare_image(image)
    if log:
        log(f"输入预处理：{prepared.width}×{prepared.height} 像素")
    buffer = io.BytesIO()
    prepared.save(buffer, format="PNG")
    return _recognize_blob(buffer.getvalue(), "png").strip()


def recognize_pix2text_mixed(image, log=None) -> str:
    """pix2text 混排识别（文字 + 公式），返回 Markdown 文本。

    走 ``png2latex.image_to_markdown``（即 ``Pix2Text.recognize_text_formula``：
    版面分析 + 公式检测 + 文字 OCR + 公式识别），公式以 ``$...$``/``$$...$$``
    内嵌。该函数只接受文件路径，故预处理后落临时文件。
    """
    from formula2LaTex.png2latex import image_to_markdown

    prepared = prepare_image(image)
    if log:
        log(f"输入预处理：{prepared.width}×{prepared.height} 像素")
    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as handle:
        prepared.save(handle, format="PNG")
        temp_path = handle.name
    try:
        return image_to_markdown(temp_path).strip()
    finally:
        os.unlink(temp_path)
