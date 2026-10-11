# -*- coding: utf-8 -*-
"""jpg2png.py - 将 JPEG/JPG 图片转换为 PNG (基于 Pillow, 真实转码)

特点:
  - 使用 Pillow 解码 JPEG 再编码为 PNG, 不是简单改后缀
  - 自动处理 CMYK/RGB/灰度等颜色模式转换
  - 支持单文件 / 通配符 / 目录 (批量) 转换
  - 输出后校验 PNG 魔数, 确认是真正的 PNG 文件

用法示例:
  python jpg2png.py in.jpg                  # -> in.png (同目录)
  python jpg2png.py in.jpg -o out.png       # 指定输出
  python jpg2png.py *.jpg                   # 批量转换当前目录
  python jpg2png.py pics -d out -r          # 递归目录, 输出到 out/
"""

import argparse
import glob
import os
import sys

from PIL import Image, UnidentifiedImageError

# PNG 文件魔数 (前 8 字节)
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def convert_one(src: str, dst: str) -> None:
    """将单个 JPEG 文件真实转码为 PNG。"""
    with Image.open(src) as img:
        # JPEG 不支持透明通道, 转 PNG 时需确保 mode 兼容
        if img.mode not in ("RGB", "RGBA", "L", "LA", "P"):
            img = img.convert("RGB")
        img.save(dst, format="PNG")
    # 校验输出文件确为 PNG (防止伪转换)
    with open(dst, "rb") as f:
        header = f.read(8)
    if header != PNG_MAGIC:
        raise RuntimeError(f"输出文件不是合法 PNG (魔数校验失败): {dst}")


def expand_inputs(items, recursive):
    """解析输入: 文件 / 通配符 / 目录 → 文件列表。"""
    result = []
    exts = (".jpg", ".jpeg")
    for item in items:
        if os.path.isdir(item):
            if recursive:
                for root, _, files in os.walk(item):
                    for f in files:
                        if f.lower().endswith(exts):
                            result.append(os.path.join(root, f))
            else:
                for f in os.listdir(item):
                    if f.lower().endswith(exts):
                        result.append(os.path.join(item, f))
        else:
            matched = glob.glob(item)
            if matched:
                result.extend(matched)
            elif os.path.isfile(item):
                result.append(item)
            else:
                print(f"  ! 跳过 (找不到): {item}")
    return result


def resolve_output(src, out_file, out_dir):
    """根据输入和参数确定输出路径。"""
    if out_file:
        return out_file
    base = os.path.splitext(os.path.basename(src))[0] + ".png"
    if out_dir:
        return os.path.join(out_dir, base)
    return os.path.join(os.path.dirname(os.path.abspath(src)), base)


def main():
    ap = argparse.ArgumentParser(description="JPEG/JPG -> PNG 转换器 (Pillow 真实转码)")
    ap.add_argument("inputs", nargs="+",
                    help="输入文件 / 通配符 / 目录 (*.jpg *.jpeg 或目录路径)")
    ap.add_argument("-o", "--output", help="输出 PNG 路径 (仅单个输入时有效)")
    ap.add_argument("-d", "--outdir", help="批量输出目录")
    ap.add_argument("-r", "--recursive", action="store_true",
                    help="对目录输入递归查找")
    args = ap.parse_args()

    files = expand_inputs(args.inputs, args.recursive)
    if not files:
        print("未找到任何 .jpg / .jpeg 文件")
        return 1
    if args.output and len(files) > 1:
        print("错误: 多个输入时不能用 -o/--output 指定单文件, 请改用 -d/--outdir")
        return 2
    if args.outdir:
        os.makedirs(args.outdir, exist_ok=True)

    ok = 0
    for i, src in enumerate(files, 1):
        dst = resolve_output(src, args.output, args.outdir)
        print(f"[{i}/{len(files)}] {src}  ->  {dst}")
        try:
            convert_one(src, dst)
            ok += 1
        except UnidentifiedImageError:
            print(f"  ! 失败: 无法识别图片 (可能已损坏): {src}")
        except FileNotFoundError:
            print(f"  ! 失败: 文件不存在: {src}")
        except RuntimeError as e:
            print(f"  ! 失败: {e}")
        except Exception as e:
            print(f"  ! 异常: {type(e).__name__}: {e}")

    print(f"完成: {ok}/{len(files)}")
    return 0 if ok == len(files) else 1


if __name__ == "__main__":
    sys.exit(main())
