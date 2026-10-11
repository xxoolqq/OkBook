# OkBook 项目对话历史总结

> 时间跨度：2026-09-03 ~ 2026-09-13

---

## 一、项目概述

OkBook 是一个 doc/Markdown 公式双向转换工具，基于 PyQt6 GUI，支持：

1. **doc → docx**：调用 Word COM 接口批量转换旧 .doc 为 .docx
2. **docx → Markdown**：提取 docx 中的各类公式（EQ 域、MathType OLE、图片公式、键盘公式、OMML 原生、上下标格式）转为 LaTeX，再转出 Markdown
3. **Markdown → docx**：解析 Markdown（含 LaTeX 公式、base64 图片），生成含 Word 原生 OMML 公式的 docx
4. **公式工具**：单公式 LaTeX → OMML 转换

最终打包为单文件 exe（465.9 MB，含 torch/pix2text OCR、V8 引擎、SaxonC 等）。

---

## 二、按时间线的工作记录

### 2026-09-03：PyQt6 GUI 初始搭建

- 创建 `src/main.py`，PyQt6 三按钮界面（选 doc 目录、选输出目录、开始批量转换）
- 重构 `doc2docx.py` 为可被 GUI 调用的函数式接口（`list_doc_files()`、`convert_files()`、`batch_convert()`）
- 在 GUI 线程中加 `pythoncom.CoInitialize()/CoUninitialize()` 保证 COM 稳定性
- 后台 QThread 转换 + 实时日志 + 完成弹窗

### 2026-09-04：邻接字符提取

- 创建 `src/doc2docx/extract_neighbors.py`
- 提取 Word 文档中内联图片或 MathType 公式相邻的数字/英文字母，遇中文/标点停止
- 解析 `word/document.xml`，识别 `w:object`（MathType）、`w:drawing`、`w:pict` 三类内联对象
- 用 `input2.docx` 验证，9 个 MathType 公式正确识别

### 2026-09-05：公式识别工具集

- **OMML → LaTeX**（`src/formula2LaTex/omml2latex.py`）：纯 Python 解析 OMML XML，支持分数、根号、上下标、N-ary 算子、定界符、函数、重音、矩阵等，15 个测试用例全过
- **JPEG → PNG**（`src/tools/jpg2png.py`）：Pillow 真转码，校验 PNG magic number，支持单文件/目录递归/通配符
- **pix2text 混合识别测试**：独立中文行和独立公式识别正常；中文+公式混排行有乱码（MFD 模型误判混合行为公式区域）
- **Mathpix API 版**（`src/formula2LaTex/png2latexNeedMathPix.py`）：标准库 urllib，自动压缩 >2MB 图片，支持纯公式/混合模式，环境变量/命令行配置凭证

### 2026-09-06：OMML → LaTeX 多引擎方案

- **SaxonC 版**（`omml2latexNeedsaxonche.py`）：OMML → MathML（微软 omml2mathml.xsl）→ LaTeX（David Carlisle pmml2texfrag.xsl）
- **transpect 版**（`omml2latexNeedstranspect.py`）：输出最干净的标准 LaTeX，Unicode 映射完整，被推荐为最佳方案
- 13 个典型测试用例（分数、上下标、根号等）在 3 个模块中全部通过
- 保留 Carlisle 版（有宏依赖）和原生 lxml 版作为备选

### 2026-09-07：键盘公式识别与代码拆分

- 将 `extraMathExp2LaTexOrOMML.py` 拆分为 `keyboardMathtoLatext.py`（LaTeX）和 `keyboardMath2ommL.py`（OMML），各自独立依赖，共享逻辑内联
- 单元测试从 33 扩展到 53 个（提取分支、转换分支、sympy 函数规范化等）
- **修复键盘公式漏检**：`sinx+cosy`、`a+b=y`、`c*y-9=10x` 三条公式未检出
  - 原因：检测正则的 `\w` 默认匹配 Unicode（含中文），中文与公式相邻时边界断言失败
  - 修复：改用 ASCII 字符类，支持"数字系数+变量"形式（如 `10x`）
  - `keyboardMathtoLatext.py`：`sinx` → `sin(x)` 函数规范化，防止 sympy 误解析

### 2026-09-08：五源统一公式管线

- **`\colon` 文本模式修复**：transpect 的 mml2tex 将所有冒号转为 `\colon`，在 `\text{}` 块中报错；添加文本模式净化，将 `\text{}` 内的 `\colon` 转为中文全角冒号 `：`
- **MathType OLE 公式处理**：调用 `oleObject2latex.py`（mtefpy）解析 `o:OLEObject` 的 `oleObject.bin`，ProgID 为 `Equation.*`；处理顺序：MathType OLE → 图片 → 键盘
- **上下标公式转换**（`updownFormula2LaTex.py`，后内联入 `docxFormula2LaTex.py`）：将 Word 字体上下标（`w:vertAlign`）排版转为 LaTeX（如 `a下标n` → `$a_{n}$`）
- **EQ 域公式转换**（源自 `eq_updownMath2LaTex.py`，内联）：解析 Word EQ 字段（`\f` 分数、`\r` 根号等）
- **五源统一管线**：`docxFormula2LaTex.py` 统一处理六类公式，四阶段时分处理：
  1. EQ 域公式（最先）
  2. MathType OLE / 公式图片 / 键盘公式
  3. OMML 原生公式
  4. 字体上下标格式（最后）
  - 阶段顺序关键：EQ 域必须在上下标之前，避免误判和重复处理
  - 最终统一写回为 `$LaTeX$` 文本 run，合并相邻公式 run
- **图片公式识别优化**：WMF/EMF 矢量公式图片用 GDI+ 高 DPI（600）渲染，自适应降采样（单行 48px / 多行 384px），结果清洗（合并 `t a n` → `tan`，移除 `\!`），退化检测（无法处理的保留原图）
  - 修复扩展名检查 bug：无点 `wmf` 被跳过预处理

### 2026-09-09：统一识别管线

- `png2latex.py` 改用统一的 `_recognize_blob` 函数处理临时文件、GDI+ 渲染、降采样、结果清洗、退化检测
- `docxFormula2LaTex.py` 同步改用 `_recognize_blob` 替代直接调用 `image_to_latex`
- **OMML 原生公式转换**集成到 `docxFormula2LaTex.py`：新增 `enable_omml` 开关、第 3 阶段处理、`_process_all_omml()` 函数
  - OMML → MathML → LaTeX 链路（transpect）
  - `_merge_mathrm_letters()` 修复多字母函数名渲染
  - 对旧 `Equation.3` OLE 对象的降级：MTEF 解析失败时识别 VML 矢量预览图
  - 测试：75 个公式全部转换，无残留 `m:oMath`、图片、OLE 对象

### 2026-09-10：公式显示与图片处理

- **五源管线原理说明**：向用户解释"五源识别、时分处理、统一写回"的整体设计
- **Typora base64 图片缩放问题**：Typora 不支持 data URI 图片的 Markdown 语法缩放，但支持 `<img>` 标签
- **行内公式 `\displaystyle` 注入**：用户发现 docx→LaTeX 后公式几乎全是行内公式，部分偏小
  - 方案 A（采用）：在 `on_off.py` 添加 `Enable_Inline_DisplayStyle` 开关
  - `docxFormula2LaTex.py` 集中 `_wrap_inline_latex()` 函数，对含大结构的行内公式注入 `\displaystyle`
  - 138 个公式中 61 个被正确注入，无重复前缀、无误注入

### 2026-09-11：回退

- 用户要求回退 `\displaystyle` 相关代码
- `on_off.py` 恢复为 4 行（仅图片 base64/路径开关）
- `docxFormula2LaTex.py` 移除 `Enable_Inline_DisplayStyle`、`_wrap_inline_latex()`、`_strip_displaystyle()` 等，恢复原 `$...$` 写法
- 重新生成 `test_all.docx` 和 `test_all.md`，验证 0 个 `displaystyle` 残留

### 2026-09-12：工程合并

- 用户要求将 `D:\PycharmProjects\PythonProject\md2docx_omml` 合并到 OkBook
- **迁移**：`mj_omml.py` 和 `worker.py` 迁入 `src/markdown2docx/`
- **新增**：`src/markdown2docx/md2docx.py` 自研轻量 Markdown 解析器（标题、列表、图片、行内/显示公式、粗斜体）
- **GUI 合并**：`src/main.py` 改为 QTabWidget 四标签界面（doc→docx / docx→Markdown / Markdown→docx / 公式工具）
- **核心引擎**：MathJax v3 + mini-racer/V8 实现 LaTeX→MathML，结合微软 MML2OMML.XSL 转 Word 原生 OMML
- **延迟导入**：重依赖（torch/pix2text/mini-racer/saxonche/win32com）延迟到工作线程导入，避免 GUI 启动阻塞

### 2026-09-13：打包、测试与配置迁移

#### 1. PyInstaller 打包

- **app.spec** 配置：
  - V8 运行时（mini_racer.dll + icudtl.dat）显式声明到 `py_mini_racer` 目录
  - SaxonC DLL（`saxonc-*.dll`）放入 exe 根目录
  - MathJax bundle + MML2OMML.XSL 放入 `markdown2docx` 子目录
  - 重依赖全部纳入：torch/pix2text（~600MB）、SaxonC（~104MB）、V8（~40MB）
  - UPX 压缩，最终 exe 465.9 MB
- **修复的问题**：
  - 多行公式 JS 语法错误：原工程未转义 LaTeX 中的 `\n`/`\r`/`\t`，拼接 JS 时语法错误
  - V8 运行时缺失：mini_racer.dll 和 icudtl.dat 未被 PyInstaller 自动收集
  - SaxonC DLL 未找到：未被自动收集
  - numpy 依赖冲突：pix2text 依赖 numpy，不能排除
  - 沙箱写入限制：构建时写 `__pycache__` 被沙箱阻止（忽略，实际 exe 已生成）
- **资源路径适配**：`_base_dir()` 函数统一开发态（包目录）和打包态（`sys._MEIPASS`）资源定位

#### 2. markdocx 库集成

- **md2docxUseMarkdocx.py**：基于 markdocx 10.0.2 库实现 md→docx
  - base64 图片预处理：markdocx 只支持本地图片路径，先把 data URI 落盘为临时 PNG 再转换
  - 公式转原生 OMML（markdocx 默认 latex2mathml 引擎）
  - CLI 风格：单文件、`-o` 输出路径、目录递归、通配符批量、`-d` 批量输出目录
- **md2docxUserMarkdocxMathJax3.py**：markdocx + MathJax V8 引擎
  - 运行时 monkey-patch 替换 markdocx 的 `latex_to_omml` / `latex_to_omml_para`
  - 三级回退：MathJax V8 → markdocx 原 latex2mathml → 原文样式文本
  - 138 个公式全部经 MathJax 转换，0 条触发回退
  - MathJax 保真度更高（`\cdot` 用 U+22C5 标准点乘、保留括号、保留 `|t|`）

#### 3. 降级依赖测试

- markdocx 安装时降级了 4 个依赖：
  - latex2mathml 3.81.0 → 3.78.1
  - lxml 6.1.2 → 6.0.2
  - matplotlib 3.11.1 → 3.10.8
  - pillow 12.3.0 → 12.1.0
- 9 项冒烟测试全过：
  - 19 条项目实测公式（含 `\operatorname`、`\sqrt[]`、`\subseteq`、legacy 语法）→ OMML 全链路
  - latex2mathml 3.78.1 vs 3.81.0 MathML 输出对比：仅 1 条差异（`\cdot` 从 `<mo>` 变 `<mi>`），但最终 OMML 字节级一致
  - latex_cleaner legacy 清洗链、MathJax V8 + lxml XSLT、word2md 公式提取、matplotlib Agg 绘图、pillow JPEG→PNG 转码、md2docx 端到端

#### 4. archify 技能安装

- 通过 `npx skills add https://github.com/tt-a1i/archify --skill archify` 安装
- 位置：`.trae/skills/archify` 和 `.agents/skills/`（共 7.9 MB）
- 功能：生成可交互的独立 HTML 架构图（内联 SVG、暗/亮主题、导出 PNG/SVG/WebM）
- 用 archify 画了 Tencent/cherry-markdown 的架构图（`diagrams/cherry-markdown-architecture.html`）
- **不影响 OkBook 打包**：纯 Node.js 工具，不是 Python 包，PyInstaller 不扫描

#### 5. on_off.py → settings.json 配置迁移

- **新增** `src/settings.json`：
  ```json
  {
    "enable_typora_image_base64": true,
    "image_path": "D:\\Data\\TyporaImages",
    "debug_mode": false
  }
  ```
- **新增** `src/settings.py`：容错加载器
  - 文件缺失 / JSON 非法 / 键缺失/类型错误均逐项回退默认值，不阻断启动
  - 仍暴露 `Enable_Typora_Image_Base64` / `Image_Path` / `DEBUG_MODE` 同名常量
  - 打包态首次运行自动释放默认 settings.json 到 OkBook.exe 同目录，之后只读外部文件
- **修改**：`word2md.py`、`md2docx.py` 的 `from on_off import ...` → `from settings import ...`
- **修改**：`app.spec` 的 hiddenimports 和 datas
- **删除**：`src/on_off.py`
- 13 项验证全过

---

## 三、关键技术决策

| 决策点 | 选择 | 原因 |
|---|---|---|
| 公式引擎（md→docx） | MathJax V8 + MML2OMML.XSL | 容错性高，保真度好，支持 legacy 语法 |
| 公式引擎（docx→md） | transpect (OMML→MathML→LaTeX) | 输出最干净的标准 LaTeX，Unicode 映射完整 |
| 双引擎并存 | latex2mathml 默认 + MathJax 回退 | latex2mathml 对 legacy 命令支持好，MathJax 容错更高 |
| Markdown 解析 | 自研轻量解析器 | 满足项目需求，无重依赖 |
| GUI 框架 | PyQt6 QTabWidget | 四标签整合四个功能模块 |
| 打包 | PyInstaller onefile + UPX | 单文件分发，重依赖全部纳入 |
| 配置管理 | settings.json 外部文件 | 可运行时修改，无需重新打包 |
| 图片识别 | pix2text + GDI+ 高 DPI 渲染 | WMF/EMF 矢量公式需高 DPI 渲染才能识别 |

---

## 四、项目结构

```
OkBook/
├── src/
│   ├── main.py                    # PyQt6 四标签 GUI 主窗口
│   ├── settings.py                # 配置加载器（取代 on_off.py）
│   ├── settings.json              # 运行时配置
│   ├── app.spec                   # PyInstaller 打包配置
│   ├── doc2docx/
│   │   ├── doc2docx.py            # doc → docx（Word COM）
│   │   └── extract_neighbors.py   # 邻接字符提取
│   ├── docx2md/
│   │   ├── docxFormula2LaTex.py   # 五源统一公式管线（核心）
│   │   ├── word2md.py             # docx → Markdown（anydoc）
│   │   └── test_all.md            # 测试文档
│   ├── markdown2docx/
│   │   ├── md2docx.py             # 自研 Markdown → docx
│   │   ├── md2docxUseMarkdocx.py  # markdocx 库版
│   │   ├── md2docxUserMarkdocxMathJax3.py  # markdocx + MathJax 版
│   │   ├── mj_omml.py             # LaTeX → OMML 引擎（MathJax V8）
│   │   ├── worker.py              # QThread 后台转换
│   │   ├── mathjax-bundle.js      # MathJax v3 预构建 bundle
│   │   └── MML2OMML.XSL           # 微软 XSLT 样式表
│   ├── formula2LaTex/
│   │   ├── png2latex.py           # 图片公式 → LaTeX（pix2text）
│   │   ├── png2latexNeedMathPix.py # Mathpix API 版
│   │   ├── oleObject2latex.py     # MathType OLE → LaTeX（mtefpy）
│   │   ├── omml2latex.py          # OMML → LaTeX（纯 Python）
│   │   ├── omml2latexNeedstranspect.py  # OMML → LaTeX（transpect）
│   │   ├── omml2latexNeedsaxonche.py    # OMML → LaTeX（SaxonC）
│   │   ├── keyboardMathtoLatext.py  # 键盘公式 → LaTeX（sympy）
│   │   ├── keyboardMath2ommL.py     # 键盘公式 → OMML
│   │   └── latex_cleaner.py       # LaTeX legacy 语法清洗
│   ├── tools/
│   │   ├── jpg2png.py             # JPEG → PNG
│   │   └── wmf2png.py             # WMF/EMF → PNG（GDI+）
│   └── on_off.py                  # [已删除] 旧配置文件
├── diagrams/
│   ├── cherry-markdown.architecture.json
│   └── cherry-markdown-architecture.html
└── .trae/skills/archify/          # archify 技能（不影响打包）
```

---

## 五、打包命令

```powershell
cd d:\PycharmProjects\OkBook\src
pyinstaller app.spec --clean --noconfirm
```

产物：`dist/OkBook.exe`（465.9 MB）

首次运行时自动在 exe 同目录释放 `settings.json`，用户可直接修改配置无需重新打包。
