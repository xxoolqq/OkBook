"""
wmf2png.py - 将 WMF/EMF 矢量图像转换为 PNG 位图 (Windows, 基于 GDI+)

特点:
  - 纯系统 GDI+ (gdiplus.dll), 无需任何第三方库
  - 同时支持 WMF (旧式 16 位) 和 EMF (增强型) 元文件
  - 可放大输出 (--scale), 矢量内容保持清晰
  - 支持单文件 / 通配符 / 目录 (批量) 转换

用法示例:
  python wmf2png.py in.wmf                 # -> in.png (同目录)
  python wmf2png.py in.wmf -o out.png      # 指定输出
  python wmf2png.py in.wmf -s 4            # 放大 4 倍
  python wmf2png.py *.wmf                  # 批量转换当前目录
  python wmf2png.py pics -d out -r          # 递归目录, 输出到 out/
"""

import os
import sys
import glob
import argparse
import ctypes


class GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_uint32),
        ("Data2", ctypes.c_uint16),
        ("Data3", ctypes.c_uint16),
        ("Data4", ctypes.c_ubyte * 8),
    ]


class GdiplusStartupInput(ctypes.Structure):
    _fields_ = [
        ("GdiplusVersion", ctypes.c_uint32),
        ("DebugEventCallback", ctypes.c_void_p),
        ("SuppressBackgroundThread", ctypes.c_int32),
        ("SuppressExternalCodecs", ctypes.c_int32),
    ]


# PNG 编码的 MIME (编码器 CLSID 在运行时枚举获取, 保证跨系统正确)
PNG_MIME = "image/png"


class ImageCodecInfo(ctypes.Structure):
    """GDI+ ImageCodecInfo (字符串字段为进程内指针, 仅用于读取 CLSID/MIME)。"""
    _fields_ = [
        ("Clsid", GUID),
        ("FormatID", GUID),
        ("CodecName", ctypes.c_void_p),
        ("DllName", ctypes.c_void_p),
        ("FormatDescription", ctypes.c_void_p),
        ("FilenameExtension", ctypes.c_void_p),
        ("MimeType", ctypes.c_void_p),
        ("Flags", ctypes.c_uint32),
        ("Version", ctypes.c_uint32),
        ("SigCount", ctypes.c_uint32),
        ("SigSize", ctypes.c_uint32),
        ("SigPattern", ctypes.c_void_p),
        ("SigMask", ctypes.c_void_p),
    ]

# GDI+ InterpolationMode: 7 = HighQualityBicubic
INTERP_HIGH = 7

# GDI+ PixelFormat: 32bpp ARGB = 0x0026200A
PIXEL_FORMAT_32BPP_ARGB = 0x0026200A

# ARGB 颜色: 不透明白色
COLOR_WHITE = 0xFFFFFFFF


class GdipError(Exception):
    pass


def _check(status, what):
    # GDI+ 状态码: 0=Ok, 其余为各类错误
    if status != 0:
        raise GdipError(f"{what} 失败 (GDI+ 状态码 {status})")


class Gdiplus:
    """GDI+ flat API 的 ctypes 封装 (仅本脚本用到的子集)。"""

    def __init__(self):
        d = ctypes.WinDLL("gdiplus.dll")
        self.dll = d

        d.GdiplusStartup.argtypes = [ctypes.POINTER(ctypes.c_size_t),
                                     ctypes.POINTER(GdiplusStartupInput),
                                     ctypes.c_void_p]
        d.GdiplusStartup.restype = ctypes.c_int32
        d.GdiplusShutdown.argtypes = [ctypes.c_size_t]

        d.GdipLoadImageFromFile.argtypes = [ctypes.c_wchar_p,
                                           ctypes.POINTER(ctypes.c_void_p)]
        d.GdipLoadImageFromFile.restype = ctypes.c_int32

        d.GdipGetImageWidth.argtypes = [ctypes.c_void_p,
                                        ctypes.POINTER(ctypes.c_uint32)]
        d.GdipGetImageWidth.restype = ctypes.c_int32
        d.GdipGetImageHeight.argtypes = [ctypes.c_void_p,
                                         ctypes.POINTER(ctypes.c_uint32)]
        d.GdipGetImageHeight.restype = ctypes.c_int32

        # 创建 32bpp ARGB 空位图 (scan0=NULL 时 GDI+ 自行分配缓冲)
        d.GdipCreateBitmapFromScan0.argtypes = [
            ctypes.c_int32, ctypes.c_int32, ctypes.c_int32,
            ctypes.c_int32, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
        d.GdipCreateBitmapFromScan0.restype = ctypes.c_int32

        d.GdipGetImageGraphicsContext.argtypes = [ctypes.c_void_p,
                                                  ctypes.POINTER(ctypes.c_void_p)]
        d.GdipGetImageGraphicsContext.restype = ctypes.c_int32

        d.GdipGraphicsClear.argtypes = [ctypes.c_void_p, ctypes.c_uint32]
        d.GdipGraphicsClear.restype = ctypes.c_int32

        d.GdipSetInterpolationMode.argtypes = [ctypes.c_void_p, ctypes.c_int32]
        d.GdipSetInterpolationMode.restype = ctypes.c_int32

        d.GdipDrawImageRectI.argtypes = [
            ctypes.c_void_p, ctypes.c_void_p,
            ctypes.c_int32, ctypes.c_int32,
            ctypes.c_int32, ctypes.c_int32]
        d.GdipDrawImageRectI.restype = ctypes.c_int32

        d.GdipSaveImageToFile.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p,
                                          ctypes.POINTER(GUID), ctypes.c_void_p]
        d.GdipSaveImageToFile.restype = ctypes.c_int32

        d.GdipDisposeImage.argtypes = [ctypes.c_void_p]
        d.GdipDisposeImage.restype = ctypes.c_int32
        d.GdipDeleteGraphics.argtypes = [ctypes.c_void_p]
        d.GdipDeleteGraphics.restype = ctypes.c_int32

        d.GdipGetImageEncodersSize.argtypes = [ctypes.POINTER(ctypes.c_uint32),
                                               ctypes.POINTER(ctypes.c_uint32)]
        d.GdipGetImageEncodersSize.restype = ctypes.c_int32
        d.GdipGetImageEncoders.argtypes = [ctypes.c_uint32, ctypes.c_uint32,
                                           ctypes.c_void_p]
        d.GdipGetImageEncoders.restype = ctypes.c_int32

        self._token = ctypes.c_size_t(0)
        si = GdiplusStartupInput()
        si.GdiplusVersion = 1
        si.DebugEventCallback = None
        si.SuppressBackgroundThread = 0
        si.SuppressExternalCodecs = 0
        _check(d.GdiplusStartup(ctypes.byref(self._token), ctypes.byref(si), None),
               "GDI+ 初始化")

        self._png_clsid = self._find_encoder(PNG_MIME)
        if self._png_clsid is None:
            raise GdipError("未找到 PNG 编码器 (GDI+ 未内置 PNG 支持)")

    def _find_encoder(self, mime):
        d = self.dll
        num = ctypes.c_uint32()
        size = ctypes.c_uint32()
        if d.GdipGetImageEncodersSize(ctypes.byref(num), ctypes.byref(size)) != 0:
            return None
        if num.value == 0 or size.value == 0:
            return None
        buf = (ctypes.c_ubyte * size.value)()
        arr = ctypes.cast(buf, ctypes.POINTER(ImageCodecInfo))
        if d.GdipGetImageEncoders(num.value, size.value, arr) != 0:
            return None
        for i in range(num.value):
            mt = ctypes.cast(arr[i].MimeType, ctypes.c_wchar_p).value
            if mt and mt.lower() == mime.lower():
                out = GUID()
                ctypes.memmove(ctypes.addressof(out),
                               ctypes.addressof(arr[i].Clsid),
                               ctypes.sizeof(GUID))
                return out
        return None

    def shutdown(self):
        self.dll.GdiplusShutdown(self._token.value)

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.shutdown()

    def convert(self, src, dst, scale=2.0):
        """将 src (wmf/emf) 渲染为 dst (png), 按 scale 放大输出。"""
        d = self.dll
        image = ctypes.c_void_p()
        _check(d.GdipLoadImageFromFile(os.path.abspath(src), ctypes.byref(image)),
               f"加载图像 {src}")
        try:
            w = ctypes.c_uint32()
            h = ctypes.c_uint32()
            _check(d.GdipGetImageWidth(image, ctypes.byref(w)), "获取图像宽度")
            _check(d.GdipGetImageHeight(image, ctypes.byref(h)), "获取图像高度")
            bw, bh = int(w.value), int(h.value)
            if bw <= 0 or bh <= 0:
                raise GdipError(f"图像尺寸无效: {bw}x{bh}")
            dw = max(1, int(bw * scale))
            dh = max(1, int(bh * scale))

            bitmap = ctypes.c_void_p()
            _check(d.GdipCreateBitmapFromScan0(dw, dh, 0, PIXEL_FORMAT_32BPP_ARGB,
                                               None, ctypes.byref(bitmap)),
                   "创建目标位图")
            try:
                g = ctypes.c_void_p()
                _check(d.GdipGetImageGraphicsContext(bitmap, ctypes.byref(g)),
                       "获取位图 Graphics")
                try:
                    _check(d.GdipGraphicsClear(g, COLOR_WHITE), "填充白色背景")
                    d.GdipSetInterpolationMode(g, INTERP_HIGH)
                    # 绘制元文件: GDI+ 会枚举并回放矢量记录, 故放大后仍清晰
                    _check(d.GdipDrawImageRectI(g, image, 0, 0, dw, dh),
                           "绘制图像")
                finally:
                    d.GdipDeleteGraphics(g)
                _check(d.GdipSaveImageToFile(bitmap, os.path.abspath(dst),
                                             ctypes.byref(self._png_clsid), None),
                       "保存 PNG")
            finally:
                d.GdipDisposeImage(bitmap)
        finally:
            d.GdipDisposeImage(image)


def expand_inputs(items, recursive):
    result = []
    for item in items:
        if os.path.isdir(item):
            if recursive:
                for root, _, files in os.walk(item):
                    for f in files:
                        if f.lower().endswith((".wmf", ".emf")):
                            result.append(os.path.join(root, f))
            else:
                for f in os.listdir(item):
                    if f.lower().endswith((".wmf", ".emf")):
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
    if out_file:
        return out_file
    base = os.path.splitext(os.path.basename(src))[0] + ".png"
    if out_dir:
        return os.path.join(out_dir, base)
    return os.path.join(os.path.dirname(os.path.abspath(src)), base)


def main():
    ap = argparse.ArgumentParser(
        description="WMF/EMF -> PNG 转换器 (Windows GDI+, 无第三方依赖)")
    ap.add_argument("inputs", nargs="+",
                    help="输入文件 / 通配符 / 目录 (*.wmf *.emf 或目录路径)")
    ap.add_argument("-o", "--output", help="输出 PNG 路径 (仅单个输入时有效)")
    ap.add_argument("-s", "--scale", type=float, default=2.0,
                    help="放大倍数, 默认 2.0 (值越大越清晰, 也越占内存)")
    ap.add_argument("-d", "--outdir", help="批量输出目录")
    ap.add_argument("-r", "--recursive", action="store_true",
                    help="对目录输入递归查找")
    args = ap.parse_args()

    files = expand_inputs(args.inputs, args.recursive)
    if not files:
        print("未找到任何 .wmf / .emf 文件")
        return 1
    if args.output and len(files) > 1:
        print("错误: 多个输入时不能用 -o/--output 指定单文件, 请改用 -d/--outdir")
        return 2
    if args.outdir:
        os.makedirs(args.outdir, exist_ok=True)

    ok = 0
    with Gdiplus() as g:
        for i, src in enumerate(files, 1):
            dst = resolve_output(src, args.output, args.outdir)
            print(f"[{i}/{len(files)}] {src}  ->  {dst}")
            try:
                g.convert(src, dst, scale=args.scale)
                ok += 1
            except GdipError as e:
                print(f"  ! 失败: {e}")
            except Exception as e:
                print(f"  ! 异常: {type(e).__name__}: {e}")
    print(f"完成: {ok}/{len(files)}")
    return 0 if ok == len(files) else 1


if __name__ == "__main__":
    sys.exit(main())
