# -*- coding: utf-8 -*-
"""OkBook 主程序（PyQt6 GUI）—— 五个功能标签页：

1. doc → docx 批量转换（依赖本机 Word，win32com）
2. docx → Markdown（docxFormula2LaTex 公式转 LaTeX + anydoc）
3. Markdown → docx（公式经 MathJax V8 转原生可编辑 OMML）
4. 公式工具（单条 LaTeX → OMML XML 预览/存 docx，迁自 md2docx_omml）
5. 截屏识别（框选屏幕公式区域 → MathCraft / pix2text 识别为 LaTeX）

在 src 目录下运行：python main.py
"""
import os
import sys
import traceback
from datetime import date
from pathlib import Path

# 保证冻结态/脚本态都能 import src 下各包
_SRC_DIR = Path(__file__).resolve().parent
if str(_SRC_DIR) not in sys.path:
    sys.path.insert(0, str(_SRC_DIR))


def _configure_bundled_models():
    """绿色版（模型随包内置）时，把各 OCR 引擎的模型根目录指向包内。

    四个引擎的模型查找位置都可覆盖：MathCraft 自身就会查
    ``_MEIPASS/MathCraft/models``；pix2text / cnstd / cnocr 认各自的
    ``*_HOME`` 环境变量。这些默认值在各自模块 import 时求值，所以必须在
    任何引擎被导入之前设置（本函数在 main() 最开始调用）。
    脚本态不干预，仍用用户目录下已下载的缓存。
    """
    if not getattr(sys, "frozen", False):
        return
    base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
    for key, sub in (
        ("PIX2TEXT_HOME", ("models", "pix2text")),
        ("CNSTD_HOME", ("models", "cnstd")),
        ("CNOCR_HOME", ("models", "cnocr")),
    ):
        path = base.joinpath(*sub)
        if path.is_dir():
            os.environ[key] = str(path)


_configure_bundled_models()

from PyQt6.QtCore import QPointF, QThread, QTimer, Qt, pyqtSignal
from PyQt6.QtGui import (
    QAction,
    QColor,
    QFont,
    QIcon,
    QKeySequence,
    QPainter,
    QPalette,
    QPen,
    QPixmap,
    QShortcut,
)
from PyQt6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


# ===========================================================================
# Element UI 风格主题（参考 https://element.eleme.cn）
# ===========================================================================

ELEMENT_QSS = """
* {
    font-family: "Helvetica Neue", Helvetica, "PingFang SC",
                 "Microsoft YaHei UI", "Microsoft YaHei", Arial, sans-serif;
    font-size: 14px;
    color: #606266;
}
QMainWindow, QDialog { background: #FFFFFF; }

/* ---------- 菜单栏 ---------- */
QMenuBar { background: #FFFFFF; border-bottom: 1px solid #E4E7ED; }
QMenuBar::item { padding: 8px 14px; color: #303133; background: transparent; }
QMenuBar::item:selected { color: #409EFF; background: #ECF5FF; }
QMenu { background: #FFFFFF; border: 1px solid #E4E7ED; border-radius: 4px; padding: 4px 0; }
QMenu::item { padding: 8px 28px; color: #606266; }
QMenu::item:selected { color: #409EFF; background: #ECF5FF; }
QMenu::separator { height: 1px; background: #EBEEF5; margin: 4px 0; }

/* ---------- 标签页：Element 下划线式 ---------- */
QTabWidget::pane { border: none; }
QTabBar { background: #FFFFFF; border-bottom: 1px solid #E4E7ED; }
QTabBar::tab {
    background: transparent;
    color: #303133;
    padding: 12px 4px;
    margin-right: 36px;
    margin-bottom: -1px;
    border: none;
    border-bottom: 2px solid transparent;
}
QTabBar::tab:hover { color: #409EFF; }
QTabBar::tab:selected { color: #409EFF; border-bottom: 2px solid #409EFF; }

/* ---------- 卡片（el-card） ---------- */
QFrame#card { background: #FFFFFF; border: 1px solid #EBEEF5; border-radius: 4px; }
QLabel#cardTitle {
    color: #303133; font-size: 15px; font-weight: bold;
    background: transparent; border: none; padding: 0;
    padding-bottom: 10px; border-bottom: 1px solid #EBEEF5;
}

/* ---------- 按钮（el-button） ---------- */
QPushButton {
    background: #FFFFFF; color: #606266;
    border: 1px solid #DCDFE6; border-radius: 4px;
    padding: 8px 18px; min-height: 17px;
}
QPushButton:hover { color: #409EFF; border-color: #C6E2FF; background: #ECF5FF; }
QPushButton:pressed { color: #3A8EE6; border-color: #3A8EE6; background: #ECF5FF; }
QPushButton:disabled { color: #C0C4CC; background: #FFFFFF; border-color: #EBEEF5; }
QPushButton[type="primary"] { background: #409EFF; border-color: #409EFF; color: #FFFFFF; }
QPushButton[type="primary"]:hover { background: #79BBFF; border-color: #79BBFF; color: #FFFFFF; }
QPushButton[type="primary"]:pressed { background: #337ECC; border-color: #337ECC; color: #FFFFFF; }
QPushButton[type="primary"]:disabled { background: #A0CFFF; border-color: #A0CFFF; color: #FFFFFF; }
/* 带菜单的按钮隐藏下拉箭头，外观与普通 el-button 一致（点击仍弹菜单） */
QPushButton::menu-indicator { image: none; width: 0px; height: 0px; subcontrol-position: right center; }

/* ---------- 复选框：Element el-checkbox 风格（蓝色圆角方块+白对号，
   白对号 PNG 由 _element_check_img() 运行时生成，替换 {check_img} 占位符） ---------- */
QCheckBox { spacing: 8px; background: transparent; }
QCheckBox::indicator {
    width: 14px; height: 14px;
    border: 1px solid #DCDFE6; border-radius: 2px;
    background: #FFFFFF;
}
QCheckBox::indicator:hover { border-color: #409EFF; }
QCheckBox::indicator:checked {
    border: 1px solid #409EFF;
    background: #409EFF;
    image: url({check_img});
}
QCheckBox:checked { color: #409EFF; }

/* ---------- 单选框：Element el-radio 风格（蓝圈+蓝点，选中文字变蓝） ---------- */
QRadioButton { spacing: 8px; background: transparent; }
QRadioButton::indicator {
    width: 14px; height: 14px;
    border: 1px solid #DCDFE6; border-radius: 8px;
    background: #FFFFFF;
}
QRadioButton::indicator:hover { border-color: #409EFF; }
QRadioButton::indicator:checked {
    border: 1px solid #409EFF;
    background: qradialgradient(cx:0.5, cy:0.5, radius:0.5, fx:0.5, fy:0.5,
                                stop:0 #409EFF, stop:0.30 #409EFF,
                                stop:0.38 #FFFFFF, stop:1 #FFFFFF);
}
QRadioButton:checked { color: #409EFF; }

/* ---------- 文本框 / 日志区 ---------- */
QPlainTextEdit, QTextEdit {
    background: #FFFFFF; border: 1px solid #DCDFE6; border-radius: 4px;
    padding: 6px 10px;
    font-family: Consolas, "Courier New", monospace; font-size: 13px;
    selection-background-color: #409EFF; selection-color: #FFFFFF;
}
QPlainTextEdit:focus, QTextEdit:focus { border-color: #409EFF; }
QPlainTextEdit#logView { background: #F5F7FA; border: 1px solid #EBEEF5; }

/* ---------- 标签 ---------- */
QLabel { background: transparent; }
QLabel#hintLabel { color: #909399; font-size: 12px; }
QLabel#pathLabel { color: #909399; }
"""


def _element_check_img() -> str:
    """生成 Element 复选框选中的白对号 PNG（透明底），返回文件路径。

    QSS 的 image: url() 不支持内嵌数据，须落盘一次后复用；路径使用
    正斜杠以兼容 QSS url() 解析。须在 QApplication 创建之后调用。
    """
    import tempfile

    cache = Path(tempfile.gettempdir()) / "okbook_check_white.png"
    if not cache.exists():
        pm = QPixmap(12, 12)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor("#FFFFFF"), 1.8)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        p.drawPolyline([QPointF(2.5, 6.5), QPointF(5.0, 9.0), QPointF(9.5, 3.0)])
        p.end()
        pm.save(str(cache))
    return cache.as_posix()


def element_qss() -> str:
    """返回最终生效的 Element QSS（替换复选框白对号占位符）。"""
    return ELEMENT_QSS.replace("{check_img}", _element_check_img())


def _make_card(title: str) -> tuple[QFrame, QVBoxLayout]:
    """创建 el-card 风格容器，返回 (卡片, 内部布局)。"""
    card = QFrame()
    card.setObjectName("card")
    lay = QVBoxLayout(card)
    lay.setContentsMargins(20, 16, 20, 20)
    lay.setSpacing(12)
    if title:
        t = QLabel(title)
        t.setObjectName("cardTitle")
        lay.addWidget(t)
    return card, lay


# ===========================================================================
# 标签页 1：doc → docx 批量转换（原 OkBook main.py 功能）
# ===========================================================================

class ConvertWorker(QThread):
    """后台转换线程，避免转换时界面卡死。"""

    file_done = pyqtSignal(str, bool, str)
    all_done = pyqtSignal(int, int)

    def __init__(self, doc_files, output_dir, parent=None):
        super().__init__(parent)
        self.doc_files = doc_files
        self.output_dir = output_dir

    def run(self):
        # 延迟导入：pywin32 仅本标签需要
        from doc2docx.doc2docx import convert_files
        success, failed = convert_files(
            self.doc_files, self.output_dir, self.file_done.emit)
        self.all_done.emit(success, failed)


class Doc2DocxTab(QWidget):
    """doc 批量转 docx（原 OkBook 主窗口内容）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.doc_dir = ""
        self.docx_dir = ""
        self.worker = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        card, card_lay = _make_card("转换设置")
        row1 = QHBoxLayout()
        self.btn_doc = QPushButton("1、doc所在目录")
        self.btn_doc.clicked.connect(self.choose_doc_dir)
        self.lbl_doc = QLabel("未选择")
        self.lbl_doc.setObjectName("pathLabel")
        row1.addWidget(self.btn_doc)
        row1.addWidget(self.lbl_doc, 1)
        card_lay.addLayout(row1)

        row2 = QHBoxLayout()
        self.btn_docx = QPushButton("2、转换后docx目录")
        self.btn_docx.clicked.connect(self.choose_docx_dir)
        self.lbl_docx = QLabel("未选择（选好 doc 目录后默认为其下以当天日期命名的子目录）")
        self.lbl_docx.setObjectName("pathLabel")
        row2.addWidget(self.btn_docx)
        row2.addWidget(self.lbl_docx, 1)
        card_lay.addLayout(row2)

        row3 = QHBoxLayout()
        self.btn_convert = QPushButton("3、开始转换")
        self.btn_convert.setProperty("type", "primary")
        self.btn_convert.clicked.connect(self.start_convert)
        row3.addWidget(self.btn_convert)
        row3.addStretch(1)
        card_lay.addLayout(row3)
        layout.addWidget(card)

        log_card, log_lay = _make_card("运行日志")
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setObjectName("logView")
        log_lay.addWidget(self.log)
        layout.addWidget(log_card, 1)

    def choose_doc_dir(self):
        d = QFileDialog.getExistingDirectory(self, "选择 doc 所在目录")
        if d:
            self.doc_dir = d
            self.lbl_doc.setText(d)
            # 默认输出到 doc 目录下以当天日期命名的子目录
            self.docx_dir = str(Path(d) / date.today().strftime("%Y-%m-%d"))
            self.lbl_docx.setText(f"{self.docx_dir}（默认，可点击按钮修改）")

    def choose_docx_dir(self):
        d = QFileDialog.getExistingDirectory(self, "选择转换后 docx 保存目录")
        if d:
            self.docx_dir = d
            self.lbl_docx.setText(d)

    def start_convert(self):
        from doc2docx.doc2docx import list_doc_files
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self, "提示", "转换正在进行中，请稍候")
            return
        if not self.doc_dir:
            QMessageBox.warning(self, "提示", "请先选择 doc 所在目录")
            return
        try:
            doc_files = list_doc_files(self.doc_dir, False)
        except NotADirectoryError as e:
            QMessageBox.warning(self, "提示", str(e))
            return
        if not doc_files:
            QMessageBox.information(self, "提示", "所选目录中没有 .doc 文件")
            return

        self.log.appendPlainText(f"开始转换，共 {len(doc_files)} 个文件...")
        self.log.appendPlainText(f"输出目录：{self.docx_dir}")
        self.btn_convert.setEnabled(False)
        self.worker = ConvertWorker(
            doc_files, self.docx_dir or self.doc_dir)
        self.worker.file_done.connect(self.on_file_done)
        self.worker.all_done.connect(self.on_all_done)
        self.worker.start()

    def on_file_done(self, name, ok, msg):
        self.log.appendPlainText(
            f"[成功] {name} -> {msg}" if ok else f"[失败] {name}: {msg}")

    def on_all_done(self, success, failed):
        self.log.appendPlainText(f"转换完成：成功 {success} 个，失败 {failed} 个")
        self.btn_convert.setEnabled(True)
        QMessageBox.information(self, "完成",
                                f"转换完成：成功 {success} 个，失败 {failed} 个")


# ===========================================================================
# 标签页 2：docx → Markdown
# ===========================================================================

class Docx2MdWorker(QThread):
    """docx → （可选公式转 LaTeX）→ Markdown，支持批量，后台执行。

    ``jobs`` 为 ``(docx_path, md_path)`` 列表；单个文件失败不中断批量。
    """

    log = pyqtSignal(str)
    finished = pyqtSignal(str)  # 汇总信息
    error = pyqtSignal(str)

    def __init__(self, jobs: list[tuple[str, str]], convert_formula: bool,
                 engine: str = "anydoc", parent=None):
        super().__init__(parent)
        self._jobs = jobs
        self._convert_formula = convert_formula
        self._engine = engine

    def _convert_one(self, docx_path: str, md_path: str) -> None:
        """转换单个文件（引擎分流），由 run() 逐个调用。"""
        # 批量模式输出到日期子目录，需先确保存在
        Path(md_path).parent.mkdir(parents=True, exist_ok=True)
        if self._engine == "markitdown":
            # markitdown 扩展保真模式：markdocx 9 套扩展的精确逆向。
            # 可选公式预处理：EQ/MathType/图片OCR/OMML → $LaTeX$，
            # 但跳过上下标排版公式（enable_updown=False），
            # 保住 docx2md 规约 C 的 _{x}/^{x} 扩展语法还原。
            mid_docx = docx_path
            if self._convert_formula:
                self.log.emit("  阶段 1/2：解析 docx 内公式（OCR 可能较慢，跳过上下标）...")
                from docx2md.docxFormula2LaTex import KeyboardFormulaConverter
                mid_path = Path(docx_path).with_name(
                    Path(docx_path).stem + "_latex.docx")
                converter = KeyboardFormulaConverter(
                    docx_path, enable_updown=False)
                count = converter.convert(str(mid_path))
                mid_docx = str(mid_path)
                self.log.emit(f"  公式转换 {count} 处 → {mid_path.name}")
            self.log.emit("  阶段 2/2：markitdown 逆向转换...")
            from docx2md.docx2md import docx_to_markdown
            md_text = docx_to_markdown(mid_docx)
            Path(md_path).write_text(
                md_text, encoding="utf-8", newline="\n")
            self.log.emit(f"  完成，共 {md_text.count(chr(10)) + 1} 行")
            return

        mid_docx = docx_path
        if self._convert_formula:
            # 阶段一：EQ域/MathType/图片/OMML 公式 → $LaTeX$ 文本写回 docx
            self.log.emit("  阶段 1/2：解析 docx 内公式（OCR 可能较慢）...")
            from docx2md.docxFormula2LaTex import KeyboardFormulaConverter
            mid_path = Path(docx_path).with_name(
                Path(docx_path).stem + "_latex.docx")
            converter = KeyboardFormulaConverter(docx_path)
            count = converter.convert(str(mid_path))
            mid_docx = str(mid_path)
            self.log.emit(f"  公式转换 {count} 处 → {mid_path.name}")

        # 阶段二：anydoc 出 Markdown，并还原公式原文 / 补浮动图片
        self.log.emit("  阶段 2/2：生成 Markdown...")
        from docx2md.word2md import docx_to_markdown
        md_text, missing = docx_to_markdown(
            mid_docx, Path(md_path).parent)
        Path(md_path).write_text(md_text, encoding="utf-8")
        self.log.emit(
            f"  $ 定界符 {md_text.count('$')} 个"
            f"（{md_text.count('$') // 2} 对），未定位公式 {len(missing)} 条")

    def run(self):
        try:
            total = len(self._jobs)
            ok = 0
            failed: list[str] = []
            for i, (docx_path, md_path) in enumerate(self._jobs, 1):
                name = Path(docx_path).name
                self.log.emit(f"[{i}/{total}] {name}")
                try:
                    self._convert_one(docx_path, md_path)
                    ok += 1
                except Exception as e:  # noqa: BLE011 单文件失败不中断批量
                    failed.append(name)
                    self.log.emit(f"  [失败] {type(e).__name__}: {e}")
            summary = f"转换完成：成功 {ok}/{total}"
            if failed:
                summary += "，失败：" + "、".join(failed)
            self.finished.emit(summary)
        except Exception as e:  # noqa: BLE011
            self.error.emit(f"{type(e).__name__}: {e}")


class Docx2MdTab(QWidget):
    """docx → Markdown 标签页（支持单文件或目录批量）。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.docx_path = ""   # 单文件模式
        self.docx_dir = ""    # 目录批量模式
        self.worker = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        card, card_lay = _make_card("转换设置")
        row1 = QHBoxLayout()
        btn_pick = QPushButton("1、选择 docx 文件或目录")
        pick_menu = QMenu(btn_pick)
        pick_menu.addAction("选择 docx 文件（单个）...", self.choose_docx_file)
        pick_menu.addAction("选择 docx 目录（批量）...", self.choose_docx_dir)
        btn_pick.setMenu(pick_menu)
        self.lbl_docx = QLabel(
            "未选择（单文件 → md 同目录同名；目录 → md 输出到其下以当天日期命名的子目录）")
        self.lbl_docx.setObjectName("pathLabel")
        row1.addWidget(btn_pick)
        row1.addWidget(self.lbl_docx, 1)
        card_lay.addLayout(row1)

        # 转换引擎选择（"引擎："与 anydoc 同一行，markitdown 在下一行）
        grid_engine = QGridLayout()
        self.rb_anydoc = QRadioButton("anydoc（标准 Markdown，适合无公式文档）")
        self.rb_markitdown = QRadioButton("markitdown（处理数学公式和自定义扩展）")
        self.rb_anydoc.setChecked(True)
        self._engine_group = QButtonGroup(self)
        self._engine_group.addButton(self.rb_anydoc)
        self._engine_group.addButton(self.rb_markitdown)
        self.rb_anydoc.toggled.connect(self._on_engine_changed)
        grid_engine.addWidget(QLabel("引擎："), 0, 0)
        grid_engine.addWidget(self.rb_anydoc, 0, 1)
        grid_engine.addWidget(self.rb_markitdown, 1, 1)
        wrap_engine = QHBoxLayout()
        wrap_engine.addLayout(grid_engine)
        wrap_engine.addStretch(1)
        card_lay.addLayout(wrap_engine)

        row3 = QHBoxLayout()
        self.chk_formula = QCheckBox("预处理公式选项，有公式才选")
        self.chk_formula.setChecked(True)
        row3.addWidget(self.chk_formula)
        row3.addStretch(1)
        card_lay.addLayout(row3)

        row4 = QHBoxLayout()
        self.btn_start = QPushButton("2、开始转换")
        self.btn_start.setProperty("type", "primary")
        self.btn_start.clicked.connect(self.start)
        row4.addWidget(self.btn_start)
        row4.addStretch(1)
        card_lay.addLayout(row4)
        layout.addWidget(card)

        log_card, log_lay = _make_card("运行日志")
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setObjectName("logView")
        log_lay.addWidget(self.log)
        layout.addWidget(log_card, 1)

    def choose_docx_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 docx", "", "Word 文档 (*.docx)")
        if path:
            self.docx_path = path
            self.docx_dir = ""
            self.lbl_docx.setText(f"{path}（md 同目录同名 .md）")

    def choose_docx_dir(self):
        d = QFileDialog.getExistingDirectory(self, "选择 docx 目录")
        if d:
            self.docx_dir = d
            self.docx_path = ""
            out_dir = Path(d) / date.today().strftime("%Y-%m-%d")
            self.lbl_docx.setText(f"{d}（md 输出到 {out_dir}）")

    def _on_engine_changed(self) -> None:
        # 两种引擎均可选做公式预处理；markitdown 模式下自动跳过上下标
        self.chk_formula.setEnabled(True)

    def start(self):
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self, "提示", "转换正在进行中，请稍候")
            return

        jobs: list[tuple[str, str]] = []
        out_info = ""
        if self.docx_path:
            jobs = [(self.docx_path,
                     str(Path(self.docx_path).with_suffix(".md")))]
        elif self.docx_dir:
            # 输出到目录下以当天日期命名的子目录：无则创建，有则直接用；
            # md 全部平铺在该日期目录下，不再建子目录
            out_dir = Path(self.docx_dir) / date.today().strftime("%Y-%m-%d")
            existed = out_dir.exists()
            out_dir.mkdir(parents=True, exist_ok=True)
            files = sorted(
                f for f in Path(self.docx_dir).glob("*.docx")
                if not f.name.startswith("~$")
                and not f.stem.endswith("_latex"))
            if not files:
                QMessageBox.information(
                    self, "提示", "所选目录中没有 .docx 文件")
                return
            jobs = [(str(f), str(out_dir / (f.stem + ".md")))
                    for f in files]
            out_info = (f"输出目录：{out_dir}"
                        + ("（已存在，直接使用）" if existed else "（新创建）"))
        else:
            QMessageBox.warning(self, "提示", "请先选择 docx 文件或目录")
            return

        self.log.clear()
        if out_info:
            self.log.appendPlainText(out_info)
        self.btn_start.setEnabled(False)
        engine = "anydoc" if self.rb_anydoc.isChecked() else "markitdown"
        self.worker = Docx2MdWorker(
            jobs, self.chk_formula.isChecked(), engine=engine)
        self.worker.log.connect(self.log.appendPlainText)
        self.worker.finished.connect(self.on_finished)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_finished(self, summary):
        self.log.appendPlainText(summary)
        self.btn_start.setEnabled(True)
        QMessageBox.information(self, "完成", summary)

    def on_error(self, msg):
        self.log.appendPlainText(f"[失败] {msg}")
        self.btn_start.setEnabled(True)
        QMessageBox.critical(self, "转换失败", msg)


# ===========================================================================
# 标签页 3：Markdown → docx
# ===========================================================================

class Md2DocxTab(QWidget):
    """Markdown → docx（公式转原生 OMML）标签页。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.md_path = ""
        self.worker = None

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        card, card_lay = _make_card("转换设置")
        row1 = QHBoxLayout()
        btn = QPushButton("1、选择 Markdown 文件")
        btn.clicked.connect(self.choose_md)
        self.lbl_md = QLabel("未选择")
        self.lbl_md.setObjectName("pathLabel")
        row1.addWidget(btn)
        row1.addWidget(self.lbl_md, 1)
        card_lay.addLayout(row1)

        row2 = QHBoxLayout()
        btn_out = QPushButton("2、选择 docx 输出位置")
        btn_out.clicked.connect(self.choose_docx)
        self.lbl_docx = QLabel("默认与 md 同目录同名 .docx")
        self.lbl_docx.setObjectName("pathLabel")
        row2.addWidget(btn_out)
        row2.addWidget(self.lbl_docx, 1)
        card_lay.addLayout(row2)

        row3 = QHBoxLayout()
        self.btn_start = QPushButton("3、开始转换")
        self.btn_start.setProperty("type", "primary")
        self.btn_start.clicked.connect(self.start)
        hint = QLabel("markdocx 引擎（支持表格/代码高亮/9 套自定义扩展）；"
                      "公式由 MathJax + MML2OMML.XSL 转为 Word 原生公式，可双击编辑")
        hint.setObjectName("hintLabel")
        hint.setWordWrap(True)
        row3.addWidget(self.btn_start)
        row3.addWidget(hint, 1)
        card_lay.addLayout(row3)
        layout.addWidget(card)

        log_card, log_lay = _make_card("运行日志")
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setObjectName("logView")
        log_lay.addWidget(self.log)
        layout.addWidget(log_card, 1)

    def choose_md(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "选择 Markdown", "", "Markdown (*.md *.markdown)")
        if path:
            self.md_path = path
            self.lbl_md.setText(path)

    def choose_docx(self):
        if not self.md_path:
            QMessageBox.information(self, "提示", "请先选择 Markdown 文件")
            return
        suggested = str(Path(self.md_path).with_suffix(".docx"))
        path, _ = QFileDialog.getSaveFileName(
            self, "保存为 Word 文档", suggested, "Word (*.docx)")
        if path:
            self.lbl_docx.setText(path)

    def start(self):
        if self.worker and self.worker.isRunning():
            QMessageBox.information(self, "提示", "转换正在进行中，请稍候")
            return
        if not self.md_path:
            QMessageBox.warning(self, "提示", "请先选择 Markdown 文件")
            return
        docx_path = self.lbl_docx.text()
        if not docx_path or docx_path.startswith("默认"):
            docx_path = str(Path(self.md_path).with_suffix(".docx"))

        self.log.clear()
        self.btn_start.setEnabled(False)
        from markdown2docx.worker import MarkdownConvertWorker
        self.worker = MarkdownConvertWorker(self.md_path, docx_path)
        self.worker.log.connect(self.log.appendPlainText)
        self.worker.finished.connect(self.on_finished)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_finished(self, path):
        self.log.appendPlainText(f"完成: {path}")
        self.btn_start.setEnabled(True)
        QMessageBox.information(self, "完成", f"已生成:\n{path}")

    def on_error(self, msg):
        self.log.appendPlainText(f"[失败] {msg}")
        self.btn_start.setEnabled(True)
        QMessageBox.critical(self, "转换失败", msg)


# ===========================================================================
# 标签页 4：公式工具（LaTeX → OMML 预览，迁自 md2docx_omml/main.py）
# ===========================================================================

DEFAULT_LATEX = r"x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}"


class EquationTab(QWidget):
    """单条 LaTeX → OMML XML 预览 / 存 docx。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.worker = None

        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 16, 16, 16)
        outer.setSpacing(12)

        card, card_lay = _make_card("LaTeX 输入（无需 $ 定界符）")
        self.latex_input = QPlainTextEdit(DEFAULT_LATEX)
        mono = QFont("Consolas")
        mono.setStyleHint(QFont.StyleHint.TypeWriter)
        self.latex_input.setFont(mono)
        self.latex_input.setMinimumHeight(80)
        card_lay.addWidget(self.latex_input, 1)

        row = QHBoxLayout()
        self.display_checkbox = QCheckBox("显示公式（块级）—— 取消勾选为行内")
        self.display_checkbox.setChecked(True)
        self.preview_btn = QPushButton("预览 OMML XML")
        self.preview_btn.setProperty("type", "primary")
        self.preview_btn.clicked.connect(self.on_preview)
        self.save_btn = QPushButton("另存为 docx")
        self.save_btn.setEnabled(False)
        self.save_btn.clicked.connect(self.on_save)
        row.addWidget(self.display_checkbox)
        row.addWidget(self.preview_btn)
        row.addWidget(self.save_btn)
        row.addStretch(1)
        card_lay.addLayout(row)

        self.status_label = QLabel("就绪。")
        self.status_label.setObjectName("hintLabel")
        card_lay.addWidget(self.status_label)
        outer.addWidget(card)

        preview_card, preview_lay = _make_card("OMML XML 预览")
        self.omml_preview = QTextEdit()
        self.omml_preview.setReadOnly(True)
        self.omml_preview.setFont(mono)
        preview_lay.addWidget(self.omml_preview)
        outer.addWidget(preview_card, 2)

    def set_status(self, text, error=False):
        self.status_label.setText(text)
        self.status_label.setStyleSheet(
            f"color: {'#F56C6C' if error else '#909399'}; font-size: 12px;")

    def on_preview(self):
        latex = self.latex_input.toPlainText().strip()
        if not latex:
            QMessageBox.information(self, "提示", "请先输入 LaTeX 公式")
            return
        self.preview_btn.setEnabled(False)
        self.save_btn.setEnabled(False)
        self.set_status("后台转换中...")
        from markdown2docx.worker import EquationWorker
        self.worker = EquationWorker(latex, self.display_checkbox.isChecked())
        self.worker.finished.connect(self.on_worker_finished)
        self.worker.error.connect(self.on_worker_error)
        self.worker.start()

    def on_worker_finished(self, omml_xml):
        self.omml_preview.setPlainText(omml_xml)
        self.set_status(f"完成（{len(omml_xml)} 字符 OMML）")
        self.preview_btn.setEnabled(True)
        self.save_btn.setEnabled(True)

    def on_worker_error(self, message):
        self.omml_preview.setPlainText("")
        self.set_status(f"错误: {message}", error=True)
        self.preview_btn.setEnabled(True)
        QMessageBox.critical(self, "转换失败", message)

    def on_save(self):
        latex = self.latex_input.toPlainText().strip()
        if not latex:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "保存为 Word 文档", "equation.docx", "Word (*.docx)")
        if not path:
            return
        try:
            from docx import Document
            from markdown2docx import mj_omml
            doc = Document()
            doc.add_heading("Equation", level=1)
            mj_omml.append_equation_to_document(
                doc, latex, display=self.display_checkbox.isChecked())
            doc.save(path)
            QMessageBox.information(self, "已保存", f"已写入:\n{path}")
        except Exception as e:  # noqa: BLE011
            QMessageBox.critical(self, "保存失败", str(e))


# ===========================================================================
# 标签页 5：截屏识公式
# ===========================================================================

class ScreenshotWorker(QThread):
    """后台识别截屏图片（引擎首次加载模型较慢，避免界面卡死）。"""

    log = pyqtSignal(str)
    result = pyqtSignal(str)
    error = pyqtSignal(str)

    def __init__(self, png_bytes: bytes, engine: str, mode: str = "formula",
                 parent=None):
        super().__init__(parent)
        self._png = png_bytes
        self._engine = engine
        self._mode = mode          # formula（纯公式）| mixed（文字 + 公式）

    def run(self):
        try:
            from screenshot import engines
            if self._mode == "mixed":
                if self._engine == "mathcraft":
                    self.log.emit("模式：文字 + 公式混排（MathCraft）")
                    latex = engines.recognize_mixed(self._png, self.log.emit)
                else:
                    self.log.emit("模式：文字 + 公式混排（pix2text）")
                    latex = engines.recognize_pix2text_mixed(
                        self._png, self.log.emit)
            elif self._engine == "mathcraft":
                self.log.emit("引擎：MathCraft（ONNX）")
                engines.ensure_mathcraft_models(self.log.emit)
                latex = engines.recognize_mathcraft(self._png, self.log.emit)
            else:
                self.log.emit("引擎：pix2text")
                latex = engines.recognize_pix2text(self._png, self.log.emit)
            if not latex:
                self.error.emit("未识别到内容（结果为空或识别退化）")
                return
            self.log.emit(f"识别完成，{len(latex)} 字符")
            self.result.emit(latex)
        except Exception as e:  # noqa: BLE011
            # 完整堆栈进日志，便于定位（界面上只显示简短信息）
            self.log.emit(traceback.format_exc().strip())
            self.error.emit(f"{type(e).__name__}: {e}")


class ScreenshotTab(QWidget):
    """截屏识公式标签页：抓屏框选 → 识别 → LaTeX 结果。"""

    HOTKEY = "Ctrl+Alt+Q"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.worker = None
        self._mode = "formula"

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        card, card_lay = _make_card("截屏识别")
        hint = QLabel(
            f"按 {self.HOTKEY} 或点下方按钮，拖拽框选屏幕区域（Esc 取消）；"
            "识别结果自动填入下方并复制到剪贴板。"
            "「文字 + 公式」用于段落混排，两个引擎均可（输出 Markdown）。")
        hint.setObjectName("hintLabel")
        hint.setWordWrap(True)
        card_lay.addWidget(hint)

        # 引擎选择（与标签页 2 同款排列："引擎："与第一个选项同行）
        grid = QGridLayout()
        self.rb_mathcraft = QRadioButton(
            "MathCraft（ONNX，首次需下载模型约 168MB）")
        self.rb_pix2text = QRadioButton("pix2text（本地已有模型）")
        self.rb_mathcraft.setChecked(True)
        self._engine_group = QButtonGroup(self)
        self._engine_group.addButton(self.rb_mathcraft)
        self._engine_group.addButton(self.rb_pix2text)
        grid.addWidget(QLabel("引擎："), 0, 0)
        grid.addWidget(self.rb_mathcraft, 0, 1)
        grid.addWidget(self.rb_pix2text, 1, 1)
        wrap = QHBoxLayout()
        wrap.addLayout(grid)
        wrap.addStretch(1)
        card_lay.addLayout(wrap)

        row = QHBoxLayout()
        self.btn_capture = QPushButton(f"开始截屏识别（{self.HOTKEY}）")
        self.btn_capture.setProperty("type", "primary")
        self.btn_capture.clicked.connect(lambda: self.on_capture("formula"))
        self.btn_mixed = QPushButton("截屏识别（文字 + 公式）")
        self.btn_mixed.clicked.connect(lambda: self.on_capture("mixed"))
        row.addWidget(self.btn_capture)
        row.addWidget(self.btn_mixed)
        row.addStretch(1)
        card_lay.addLayout(row)
        layout.addWidget(card)

        result_card, result_lay = _make_card("识别结果（LaTeX / Markdown）")
        self.result = QPlainTextEdit()
        self.result.setReadOnly(True)
        self.result.setPlaceholderText("识别结果将显示在这里")
        result_lay.addWidget(self.result)
        result_row = QHBoxLayout()
        self.btn_copy = QPushButton("复制结果")
        self.btn_copy.setEnabled(False)
        self.btn_copy.clicked.connect(self.on_copy)
        result_row.addWidget(self.btn_copy)
        result_row.addStretch(1)
        result_lay.addLayout(result_row)
        layout.addWidget(result_card, 1)

        log_card, log_lay = _make_card("运行日志")
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setObjectName("logView")
        log_lay.addWidget(self.log)
        layout.addWidget(log_card, 1)

        QShortcut(QKeySequence(self.HOTKEY), self, activated=self.on_capture)

    def on_capture(self, mode="formula"):
        if self.worker and self.worker.isRunning():
            return
        self._mode = mode          # formula | mixed
        self.log.clear()
        self.result.clear()
        self.btn_copy.setEnabled(False)
        # 先隐藏主窗口，避免自己被抓进截图；留一帧给窗口管理器重绘
        self.window().hide()
        QTimer.singleShot(180, self._capture_now)

    def _set_buttons_enabled(self, enabled: bool):
        self.btn_capture.setEnabled(enabled)
        self.btn_mixed.setEnabled(enabled)

    def _capture_now(self):
        try:
            from screenshot.capture import pixmap_to_png_bytes, select_region

            pixmap = select_region()
        except Exception as e:  # noqa: BLE011
            self.window().show()
            self.log.appendPlainText(f"[失败] {type(e).__name__}: {e}")
            QMessageBox.critical(self, "截屏失败", str(e))
            return
        self.window().show()
        if pixmap is None or pixmap.isNull():
            self.log.appendPlainText("已取消截屏")
            return

        try:
            from screenshot.capture import pixmap_to_png_bytes

            png = pixmap_to_png_bytes(pixmap)
            self.log.appendPlainText(
                f"已选取 {pixmap.width()}×{pixmap.height()} 像素，开始识别...")
            engine = ("mathcraft" if self.rb_mathcraft.isChecked()
                      else "pix2text")
            self._set_buttons_enabled(False)
            self.worker = ScreenshotWorker(png, engine, mode=self._mode)
            self.worker.log.connect(self.log.appendPlainText)
            self.worker.result.connect(self.on_result)
            self.worker.error.connect(self.on_error)
            self.worker.start()
        except Exception as e:  # noqa: BLE011 保证按钮不会卡在禁用态
            self.log.appendPlainText(traceback.format_exc().strip())
            self._set_buttons_enabled(True)
            QMessageBox.critical(self, "识别失败", f"{type(e).__name__}: {e}")

    def on_result(self, latex):
        self.result.setPlainText(latex)
        self.btn_copy.setEnabled(True)
        self._set_buttons_enabled(True)
        QApplication.clipboard().setText(latex)   # 直接可用，省一次点击

    def on_error(self, msg):
        self.log.appendPlainText(f"[失败] {msg}")
        self._set_buttons_enabled(True)
        QMessageBox.warning(self, "识别失败", msg)

    def on_copy(self):
        QApplication.clipboard().setText(self.result.toPlainText())
        self.log.appendPlainText("已复制到剪贴板")


# ===========================================================================
# 主窗口：QTabWidget 聚合五个标签页
# ===========================================================================

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("OkBook — doc/Markdown 公式双向转换工具")
        self.resize(1080, 780)

        tabs = QTabWidget()
        tabs.setDocumentMode(True)
        tabs.addTab(Doc2DocxTab(), "doc → docx")
        tabs.addTab(Docx2MdTab(), "docx → Markdown")
        tabs.addTab(Md2DocxTab(), "Markdown → docx")
        tabs.addTab(EquationTab(), "公式工具")
        tabs.addTab(ScreenshotTab(), "截屏识别")
        self.setCentralWidget(tabs)

        mb = self.menuBar()
        fm = mb.addMenu("文件")
        quit_act = QAction("退出", self)
        quit_act.setShortcut("Ctrl+Q")
        quit_act.triggered.connect(self.close)
        fm.addAction(quit_act)


def main() -> int:
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    # 窗口图标（Σx）：脚本态在 src/assets/，冻结态在 _MEIPASS/assets/
    icon_path = _SRC_DIR / "assets" / "app_icon.png"
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))
    # Fusion 原生复选/单选指示器（勾选带白色对号）使用 Highlight 色，
    # 调成 Element 蓝保持配色统一
    pal = app.palette()
    pal.setColor(QPalette.ColorGroup.Active,
                 QPalette.ColorRole.Highlight, QColor("#409EFF"))
    app.setPalette(pal)
    app.setStyleSheet(element_qss())
    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
