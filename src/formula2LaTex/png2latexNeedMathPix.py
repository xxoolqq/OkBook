# -*- coding: utf-8 -*-
"""png2latexNeedMathPix.py - 截图数学公式转 LaTeX（基于 Mathpix API）

与 png2latex.py（本地 pix2text）功能一致，改用 Mathpix 云端 OCR，识别质量更高，
需要联网并消耗 API 配额（免费版每月有限额）。

接口说明:
  - POST https://api.mathpix.com/v3/text（官方当前推荐端点，v3/latex 已废弃）
  - 请求头携带 app_id / app_key
  - 图片以 base64 Data URI 放入 src 字段（上限 2MB，超限自动压缩）

凭据（优先级从高到低）:
  1. 命令行参数 --app-id / --app-key
  2. 环境变量 MATHPIX_APP_ID / MATHPIX_APP_KEY
  凭据可在 https://console.mathpix.com 的 API keys 页面获取。

用法示例:
  python png2latexNeedMathPix.py formula.png          # 纯公式截图 → LaTeX
  python png2latexNeedMathPix.py mixed.png --mixed    # 文字+公式混合截图 → Markdown
  python png2latexNeedMathPix.py pics -d result.txt   # 批量转换目录，结果写入文件
"""

import argparse
import base64
import io
import json
import os
import sys
import urllib.request
import urllib.error

_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")

# Mathpix base64 请求体上限 5MB JSON / 2MB base64，留余量
_MAX_BASE64_BYTES = 2 * 1024 * 1024

API_URL = "https://api.mathpix.com/v3/text"


def _load_credentials(app_id: str = None, app_key: str = None) -> tuple:
    """获取凭据：命令行参数 > 环境变量。"""
    app_id = app_id or os.environ.get("MATHPIX_APP_ID")
    app_key = app_key or os.environ.get("MATHPIX_APP_KEY")
    if not app_id or not app_key:
        raise RuntimeError(
            "缺少 Mathpix 凭据：请设置环境变量 MATHPIX_APP_ID / MATHPIX_APP_KEY，"
            "或用 --app-id / --app-key 传入（获取地址 https://console.mathpix.com）"
        )
    return app_id, app_key


def _image_to_data_uri(img_path: str) -> str:
    """读取图片并转为 base64 Data URI；超过 2MB 时自动压缩。"""
    with open(img_path, "rb") as f:
        raw = f.read()

    def _b64(data: bytes) -> str:
        return "data:image/jpeg;base64," + base64.b64encode(data).decode()

    data_uri = _b64(raw)
    if len(data_uri) <= _MAX_BASE64_BYTES:
        return data_uri

    # 超限：用 Pillow 压缩（转 JPEG，逐级降低质量与尺寸）
    try:
        from PIL import Image
    except ImportError:
        raise RuntimeError(
            f"图片 base64 后超过 2MB 且未安装 Pillow 无法压缩: {img_path}"
        )
    img = Image.open(img_path)
    if img.mode != "RGB":
        img = img.convert("RGB")
    for quality in (85, 70, 55, 40):
        for scale in (1.0, 0.75, 0.5):
            w, h = img.size
            resized = img if scale == 1.0 else img.resize(
                (max(1, int(w * scale)), max(1, int(h * scale))))
            buf = io.BytesIO()
            resized.save(buf, format="JPEG", quality=quality)
            data_uri = _b64(buf.getvalue())
            if len(data_uri) <= _MAX_BASE64_BYTES:
                return data_uri
    raise RuntimeError(f"图片压缩后仍超过 Mathpix 2MB 限制: {img_path}")


def _post_v3_text(img_path: str, options: dict, app_id: str, app_key: str,
                  timeout: int = 60) -> dict:
    """调用 Mathpix v3/text，返回解析后的 JSON。"""
    payload = {"src": _image_to_data_uri(img_path), **options}
    req = urllib.request.Request(
        API_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "app_id": app_id,
            "app_key": app_key,
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", errors="replace")[:300]
        if e.code == 401:
            raise RuntimeError(f"Mathpix 认证失败（检查 app_id/app_key）: {detail}")
        if e.code == 429:
            raise RuntimeError(f"Mathpix 配额用尽或请求过于频繁: {detail}")
        raise RuntimeError(f"Mathpix API 错误 {e.code}: {detail}")


def image_to_latex(img_path: str, app_id: str = None, app_key: str = None) -> str:
    """将一张纯公式截图转为 LaTeX 字符串。

    只识别数学（ocr=["math"]），请求 latex_styled 格式获取美观版 LaTeX。
    """
    cid, ckey = _load_credentials(app_id, app_key)
    data = _post_v3_text(
        img_path,
        {"ocr": ["math"], "formats": ["text", "latex_styled"], "rm_spaces": True},
        cid, ckey,
    )
    if "error" in data:
        raise RuntimeError(f"Mathpix 识别失败: {data['error']}")
    # latex_styled 更规范；text 字段带回显定界符
    latex = data.get("latex_styled") or data.get("text") or ""
    return latex.strip()


def image_to_markdown(img_path: str, app_id: str = None, app_key: str = None) -> str:
    """识别文字+公式混合截图，公式以 $...$ / $$...$$ 内嵌，返回 Markdown 文本。"""
    cid, ckey = _load_credentials(app_id, app_key)
    data = _post_v3_text(
        img_path,
        {
            "ocr": ["math", "text"],
            "math_inline_delimiters": ["$", "$"],
            "math_display_delimiters": ["$$", "$$"],
            "rm_spaces": True,
        },
        cid, ckey,
    )
    if "error" in data:
        raise RuntimeError(f"Mathpix 识别失败: {data['error']}")
    return (data.get("text") or "").strip()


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


def main():
    ap = argparse.ArgumentParser(description="截图数学公式转 LaTeX (Mathpix API)")
    ap.add_argument("inputs", nargs="+", help="图片文件或目录路径")
    ap.add_argument("--mixed", action="store_true",
                    help="按「文字+公式混合截图」识别（默认按纯公式图识别）")
    ap.add_argument("-d", "--dump", default=None,
                    help="结果输出到文本文件（默认打印到控制台）")
    ap.add_argument("--app-id", default=None, help="Mathpix app_id")
    ap.add_argument("--app-key", default=None, help="Mathpix app_key")
    args = ap.parse_args()

    try:
        _load_credentials(args.app_id, args.app_key)
    except RuntimeError as e:
        print(str(e))
        return 2

    files = collect_images(args.inputs)
    if not files:
        print("未找到任何图片文件")
        return 1

    lines = []
    for i, src in enumerate(files, 1):
        print(f"[{i}/{len(files)}] {src}")
        try:
            if args.mixed:
                text = image_to_markdown(src, args.app_id, args.app_key)
            else:
                text = image_to_latex(src, args.app_id, args.app_key)
            if not text:
                print("  ! 未识别到内容")
                continue
            lines.append(f"### {os.path.basename(src)}\n{text}")
            print(text)
        except RuntimeError as e:
            print(f"  ! 失败: {e}")
        except Exception as e:
            print(f"  ! 异常: {type(e).__name__}: {e}")

    if args.dump and lines:
        with open(args.dump, "w", encoding="utf-8") as f:
            f.write("\n\n".join(lines) + "\n")
        print(f"结果已写入: {args.dump}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
