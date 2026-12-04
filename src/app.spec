# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec — OkBook 主程序打包。
#
# 两种形态（默认绿色版）：
#
# 1) 绿色版（默认，onedir + 内置模型）——产物 dist/OkBook/ 整个目录即绿色包：
#      OkBook/OkBook.exe            启动器（启动快，无解压开销）
#      OkBook/_internal/...         运行时 + 依赖
#      OkBook/_internal/MathCraft/models/   MathCraft 模型（自动识别该位置）
#      OkBook/_internal/models/pix2text/    pix2text 模型
#      OkBook/_internal/models/cnstd|cnocr/ 混排模式文字 OCR 模型
#    模型根目录由 main.py 启动时用环境变量指向包内（PIX2TEXT_HOME /
#    CNSTD_HOME / CNOCR_HOME），MathCraft 自身就会查 _MEIPASS/MathCraft/models，
#    因此解压对应目录即可离线运行。首次运行无需联网下载任何模型。
#
# 2) 单文件版（OKBOOK_ONEFILE=1）：dist/OkBook.exe（不含模型，首次用需联网下载）
#
#   - Python 3.14 runtime + PyQt6 (~50 MB)
#   - mini-racer / V8（markdown2docx 的 LaTeX→OMML 引擎，~40 MB）
#   - SaxonC（docxFormula2LaTex 的 OMML→LaTeX 引擎，~104 MB）
#   - torch / pix2text / cv2（公式图片 OCR，~600 MB）
#   - mathjax-bundle.js + MML2OMML.XSL
#
# 用法（在 src 目录下）：
#   pyinstaller app.spec --clean --noconfirm            # 绿色版目录
#   $env:OKBOOK_ONEFILE=1; pyinstaller app.spec --clean --noconfirm

import os
import sys
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# 默认绿色版（onedir + 内置模型）；OKBOOK_ONEFILE=1 走旧的单文件形态
PORTABLE = os.environ.get("OKBOOK_ONEFILE", "") != "1"

# spec 所在目录即 src
SPEC_DIR = Path(SPECPATH).resolve()
SITE_PKGS = Path(sys.prefix) / "Lib" / "site-packages"


# ---- 校验关键运行时文件存在 ----------------------------------------------

def _require(p: Path, hint: str) -> str:
    if not p.exists():
        raise SystemExit(f"缺少运行时文件: {p}\n{hint}")
    return str(p)

# V8 运行时（mini-racer）
_pmr = SITE_PKGS / "py_mini_racer"
mini_racer_dll = _require(_pmr / "mini_racer.dll",
                          "请执行: pip install mini-racer")
icudtl = _require(_pmr / "icudtl.dat",
                  "请执行: pip install mini-racer")

# SaxonC 运行时（OMML→LaTeX 阶段用）
saxon_dlls = [
    f for f in SITE_PKGS.glob("saxonc-*.dll")
    if f.is_file()
]
if not saxon_dlls:
    raise SystemExit("找不到 SaxonC DLL (saxonc-*.dll)，请执行: pip install saxonche")

# MathJax bundle + XSL
bundle_file = _require(SPEC_DIR / "markdown2docx" / "mathjax-bundle.js",
                       "请先构建 mathjax-bundle.js 并放入 src/markdown2docx/")
xsl_file = _require(SPEC_DIR / "markdown2docx" / "MML2OMML.XSL",
                    "请放入 src/markdown2docx/MML2OMML.XSL")

# 默认 settings.json（打包进包内；首次运行时释放到 exe 同目录供用户修改）
settings_file = _require(SPEC_DIR / "settings.json",
                         "请放入 src/settings.json")

# 窗口图标（Σx）：main.py 按 _MEIPASS/assets/app_icon.png 查找
icon_file = _require(SPEC_DIR / "assets" / "app_icon.png",
                     "请放入 src/assets/app_icon.png")
# exe 文件图标：打包阶段通过 icon= 嵌入 PE 资源
icon_ico = _require(SPEC_DIR / "assets" / "app_icon.ico",
                    "请运行: python -c \"from PIL import Image; Image.open('assets/app_icon.png').convert('RGBA').resize((256,256),Image.Resampling.LANCZOS).save('assets/app_icon.ico',format='ICO',sizes=[(16,16),(32,32),(48,48),(64,64),(128,128),(256,256)])\"")

# ---- 绿色版内置模型（离线可用）--------------------------------------------
# 模型暂存于 src/models_bundle/（见 project memory 的暂存命令）。
MODELS_SRC = SPEC_DIR / "models_bundle"


def _require_dir(p: Path, hint: str) -> str:
    if not p.is_dir():
        raise SystemExit(f"缺少模型目录: {p}\n{hint}")
    return str(p)


if PORTABLE:
    mc_models = _require_dir(
        MODELS_SRC / "MathCraft" / "models",
        "请先暂存 MathCraft 模型到 src/models_bundle/MathCraft/models/"
        "（robocopy %APPDATA%\\MathCraft\\models 目标目录 /E /XD .downloads）")
    p2t_models = _require_dir(
        MODELS_SRC / "pix2text" / "1.1",
        "请先暂存 pix2text 模型到 src/models_bundle/pix2text/1.1/")
    cnstd_models = _require_dir(
        MODELS_SRC / "cnstd", "请先暂存 cnstd 模型到 src/models_bundle/cnstd/")
    cnocr_models = _require_dir(
        MODELS_SRC / "cnocr", "请先暂存 cnocr 模型到 src/models_bundle/cnocr/")


# ---- 第三方包内数据文件（yaml / 词表 / 模型清单）--------------------------
# collect_submodules 只收 .py，包内数据文件会漏，运行时直接 FileNotFoundError
# （典型：rapidocr/default_models.yaml、cnocr 词表、mathcraft_ocr 的模型清单、
# doclayout_yolo/cfg/default.yaml）。这些包没有官方 hook，必须显式收集。
DATA_PKGS = [
    "rapidocr",
    "cnstd",
    "cnocr",
    "pix2text",
    "mathcraft_ocr",
    "doclayout_yolo",
    "ultralytics",
    "spellchecker",
]
pkg_datas = []
for _pkg in DATA_PKGS:
    pkg_datas += collect_data_files(_pkg)

# ---- torchvision 的 C 扩展与随附 DLL --------------------------------------
# torch 2.14 / torchvision 0.29 起，扩展改名为 _C_stable.pyd / image_stable.pyd，
# PyInstaller 官方 hook 仍只认旧的 _C.pyd，会整包漏掉，运行时表现为
# "RuntimeError: operator torchvision::nms does not exist"（pix2text 版面分析会踩）。
# 显式收集该包根目录下所有 .pyd/.dll（jpeg8/libpng16/libwebp/zlib 等）。
_tv_dir = SITE_PKGS / "torchvision"
tv_binaries = [
    (str(f), "torchvision")
    for f in sorted(_tv_dir.iterdir())
    if f.is_file() and f.suffix.lower() in (".pyd", ".dll")
] if _tv_dir.is_dir() else []


# ---- hiddenimports --------------------------------------------------------

hiddenimports = [
    # mini-racer 两种包名都列（运行时实际安装的那个会被解析）
    "mini_racer", "py_mini_racer",
    # lxml C 扩展
    "lxml", "lxml.etree", "lxml._elementpath",
    # python-docx XML 辅助
    "docx", "docx.oxml", "docx.oxml.ns", "docx.oxml.parser",
    "docx.oxml.xmlchemy",
    # OkBook 业务模块（延迟导入，需显式声明）
    "formula2LaTex.png2latex",
    "formula2LaTex.oleObject2latex",
    "formula2LaTex.omml2latexNeedstranspect",
    "formula2LaTex.keyboardMathtoLatext",
    "formula2LaTex.transpect",
    "docx2md.docxFormula2LaTex",
    "docx2md.word2md",
    # docx → md 第二引擎：markitdown（扩展保真模式，标签页2 可选）
    "docx2md.docx2md",
    "markitdown",
    "markitdown.converters._docx_converter",
    "mammoth",
    "markdownify",
    "bs4",
    "doc2docx.doc2docx",
    "markdown2docx.md2docx",
    "markdown2docx.md2docxUserMarkdocxMathJax3",
    "markdown2docx.mj_omml",
    "markdown2docx.worker",
    # markdocx vendored 管线（md2docxUserMarkdocxMathJax3 依赖）
    "markdown2docx.markdocx",
    "markdown2docx.markdocx.core",
    "markdown2docx.markdocx.md_parser",
    "markdown2docx.markdocx.docx_builder",
    "markdown2docx.markdocx.math_renderer",
    "markdown2docx.markdocx.styles",
    "markdown2docx.markdocx.code_renderer",
    "markdown2docx.markdocx.diagram_renderer",
    # 9 套自定义 Markdown 扩展
    "markdown2docx.md_extensions",
    "markdown2docx.md_extensions.emph_dot",
    "markdown2docx.md_extensions.pinyin_ruby",
    "markdown2docx.md_extensions.pinyin_inline",
    "markdown2docx.md_extensions.image_style",
    "markdown2docx.md_extensions.circled_sup",
    "markdown2docx.md_extensions.tianzi_grid",
    "markdown2docx.md_extensions.columns",
    "markdown2docx.md_extensions.font_style",
    "markdown2docx.md_extensions.sub_sup",
    # markdocx 代码块高亮（图示 matplotlib 为延迟导入，保持排除）
    "pygments",
    "pygments.lexers",
    "pygments.filters",
    "pygments.formatters",
    "mtefpy",
    "tools.latex_cleaner",
    "settings",
    # 截屏识别（标签页 5）：screenshot 包 + MathCraft ONNX 运行时
    "screenshot.capture",
    "screenshot.engines",
    "mathcraft_ocr",
    *collect_submodules("mathcraft_ocr"),
    # transformers 按字符串懒加载模型类（AutoProcessor 会 import
    # transformers.models.<model_type>，如 metaclip_2），必须全量收集，
    # 否则冻结态报 ModuleNotFoundError: No module named 'transformers.models.xxx'
    *collect_submodules("transformers.models"),
    # 可选依赖（docx→md 阶段用，缺失时该阶段降级但不崩溃）
    "saxonche",
    "pix2text",
    "PIL",
    "sympy",
    "cv2",
    "anydoc",
]


a = Analysis(
    [str(SPEC_DIR / "main.py")],
    pathex=[str(SPEC_DIR)],
    binaries=[
        # V8 运行时：必须进 py_mini_racer 包目录，
        # importlib.resources.files("py_mini_racer") 才能找到
        (mini_racer_dll, "py_mini_racer"),
        (icudtl, "py_mini_racer"),
        # SaxonC DLL：进 exe 根目录，saxonche.pyd 通过 ctypes 加载
    ] + [(str(d), ".") for d in saxon_dlls] + tv_binaries,
    datas=[
        # MathJax bundle + MML2OMML.XSL：进 markdown2docx 子目录，
        # mj_omml._base_dir() 冻结态会查 sys._MEIPASS/markdown2docx/
        (bundle_file, "markdown2docx"),
        (xsl_file, "markdown2docx"),
        # settings.json 模板：进包根目录，settings.py 首次运行时
        # 释放到 exe 同目录
        (settings_file, "."),
        # 窗口图标：进 assets 子目录，main.py 冻结态查 _MEIPASS/assets/
        (icon_file, "assets"),
    ] + pkg_datas + ([
        # 绿色版内置模型（离线）：MathCraft 放在自身默认查找位置；
        # 其余三个引擎由 main.py 用 *_HOME 环境变量指向 models/
        (mc_models, "MathCraft/models"),
        (p2t_models, "models/pix2text/1.1"),
        (cnstd_models, "models/cnstd"),
        (cnocr_models, "models/cnocr"),
    ] if PORTABLE else []),
    hiddenimports=hiddenimports,
    # 局部 hook：见 src/hooks/hook-optimum.py（import 期 inspect.getsource 需要源码）
    hookspath=[str(SPEC_DIR / "hooks")],
    runtime_hooks=[],
    excludes=[
        # 与本工具无关的大块依赖。
        # 注意：pandas / matplotlib 不能排除——pix2text 的版面分析链
        # （doclayout_yolo → ultralytics）在 import 期硬依赖它们，排掉会
        # ModuleNotFoundError。tkinter 实测不在该链上，可安全排除。
        "tkinter",
        "PyQt6.QtWebEngineCore",
        "PyQt6.QtWebEngineWidgets",
        "PyQt6.QtQuick3D",
        "PyQt6.QtMultimedia",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

# 绿色版：可执行文件与该目录内容分离（COLLECT 再收集进 dist/OkBook/）；
# 单文件版：全部塞进 exe，启动时解压到临时目录。
exe = EXE(
    pyz,
    a.scripts,
    *([] if PORTABLE else [a.binaries, a.zipfiles, a.datas]),
    [],
    name="OkBook",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(icon_ico),
    exclude_binaries=PORTABLE,
)

if PORTABLE:
    coll = COLLECT(
        exe,
        a.binaries,
        a.zipfiles,
        a.datas,
        strip=False,
        upx=True,
        upx_exclude=[],
        name="OkBook",
    )
