# -*- coding: utf-8 -*-
"""worker.py — md→docx 相关的 QThread 后台线程。

- EquationWorker：单条 LaTeX → OMML XML（公式工具标签用）
- MarkdownConvertWorker：整个 .md 文件 → .docx（md→docx 标签用，
  markdocx + MathJax V8 + 9 套自定义扩展，见 md2docxUserMarkdocxMathJax3）

V8 转换非线程安全，全部调用串行排队走 mj_omml 的常驻事件循环线程。
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional

from PyQt6.QtCore import QThread, pyqtSignal

from . import mj_omml


class EquationWorker(QThread):
    """后台执行单条 LaTeX → OMML XML 字符串。"""

    finished = pyqtSignal(str)
    error = pyqtSignal(str)

    def __init__(self, latex: str, display: bool = True,
                 parent: Optional[QThread] = None) -> None:
        super().__init__(parent)
        self._latex = latex
        self._display = display

    def run(self) -> None:
        try:
            omml_xml = mj_omml.latex_to_omml_xml_str(
                self._latex, display=self._display)
            self.finished.emit(omml_xml)
        except Exception as e:  # noqa: BLE011 — 任何错误都抛给 GUI
            self.error.emit(f"{type(e).__name__}: {e}")


class MarkdownConvertWorker(QThread):
    """后台执行 Markdown 文件 → docx 文件转换。"""

    log = pyqtSignal(str)
    finished = pyqtSignal(str)   # 输出路径
    error = pyqtSignal(str)

    def __init__(self, md_path: str, docx_path: str,
                 parent: Optional[QThread] = None) -> None:
        super().__init__(parent)
        self._md_path = md_path
        self._docx_path = docx_path

    def run(self) -> None:
        try:
            # 延迟导入：重资源（V8 + markdocx + 9 套扩展）在真正转换时才加载
            from .md2docxUserMarkdocxMathJax3 import markdown_to_docx
            markdown_to_docx(
                Path(self._md_path),
                Path(self._docx_path),
                log=self.log.emit,
            )
            self.finished.emit(self._docx_path)
        except Exception as e:  # noqa: BLE011
            self.error.emit(f"{type(e).__name__}: {e}")
