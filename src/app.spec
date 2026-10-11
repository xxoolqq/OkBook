# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec — OkBook 主程序打包（onefile GUI exe）。
#
# 产物 dist/OkBook.exe 内含：
#   - Python 3.14 runtime + PyQt6 (~50 MB)
#   - mini-racer / V8（markdown2docx 的 LaTeX→OMML 引擎，~40 MB）
#   - SaxonC（docxFormula2LaTex 的 OMML→LaTeX 引擎，~104 MB）
#   - torch / pix2text / cv2（公式图片 OCR，~600 MB）
#   - mathjax-bundle.js + MML2OMML.XSL
#
# 用法（在 src 目录下）：
#   pyinstaller app.spec --clean --noconfirm

import sys
from pathlib import Path

block_cipher = None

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
    ] + [(str(d), ".") for d in saxon_dlls],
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
    ],
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=[
        # 与本工具无关的大块依赖
        "matplotlib",
        "pandas",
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

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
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
)
