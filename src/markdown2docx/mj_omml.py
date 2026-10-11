# -*- coding: utf-8 -*-
r"""mj_omml.py — LaTeX → MathML → OMML → 插入 python-docx

迁自 md2docx_omml 工程（MathJax v3 + mini-racer/V8 + 微软 MML2OMML.XSL）。

转换链路:
  LaTeX 字符串
    → mini-racer 内嵌 V8 执行 mathjax-bundle.js（MathJax v3 AllPackages）
    → MathML 字符串
    → lxml XSLT（MML2OMML.XSL，微软 Office 16 原版）
    → OMML XML（行内 m:oMath / 显示 m:oMathPara）
    → python-docx 段落

为什么需要专用事件循环线程:
  py_mini_racer 的同步 API（ctx.eval/call）在 Python 3.13/Windows 上会死锁；
  异步 API（eval_cancelable）正常，但单个 MiniRacer 上下文不能跨多个
  asyncio.run() 复用（V8 isolate 绑定创建它的事件循环）。本模块用一个常驻
  daemon 线程 + 常驻 event loop，所有 V8 调用经
  run_coroutine_threadsafe(...).result() 提交（Python 3.14 同步 API 虽已
  正常，此写法同样兼容）。

公开 API:
  init()                                    # 懒加载，可重复调用
  latex_to_mathml(latex, display=True) -> str
  mathml_to_omml(mathml_str, display=True) -> lxml.etree._Element
  latex_to_omml(latex, display=True) -> lxml.etree._Element
  latex_to_omml_xml_str(latex, display=True) -> str
  append_equation_to_document(doc, latex, display=True) -> Paragraph
  insert_equation_into_paragraph(p, latex, display=True) -> None
  get_resource_path(relative_path) -> Path
"""
from __future__ import annotations

import asyncio
import io
import json
import os
import sys
import threading
from pathlib import Path
from typing import Optional

from lxml import etree

# python-docx
from docx import Document
from docx.oxml import parse_xml
from docx.text.paragraph import Paragraph


# --- 资源定位（开发态=包目录；PyInstaller 冻结态=_MEIPASS/markdown2docx） -----

_PACKAGE_DIR = Path(__file__).resolve().parent


def _base_dir() -> Path:
    """资源目录：冻结态为 ``sys._MEIPASS/markdown2docx``，开发态为包目录。"""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        frozen_dir = Path(sys._MEIPASS) / "markdown2docx"
        if frozen_dir.exists():
            return frozen_dir
        return Path(sys._MEIPASS)
    return _PACKAGE_DIR


def get_resource_path(relative_path: str | os.PathLike) -> Path:
    """定位打包资源（mathjax-bundle.js、MML2OMML.XSL）。"""
    p = _base_dir() / relative_path
    if p.exists():
        return p
    # 回退：开发态时资源可能位于 src 上层（兼容历史布局）
    alt = _PACKAGE_DIR.parent / Path(relative_path).name
    return alt if alt.exists() else p


# --- 模块级单例：V8 上下文 + 常驻事件循环线程 + 编译一次的 XSLT --------------

_runner = None  # type: Optional["_AsyncRunner"]
_ctx = None     # type: Optional["MiniRacer"]
_xslt = None    # type: Optional["etree.XSLT"]

_INIT_ATTEMPTED = False


def _import_mini_racer():
    """优先新包 mini-racer（bpcreech），回退旧包 py-mini-racer（sqreen）。"""
    try:
        from py_mini_racer import MiniRacer  # type: ignore
        return MiniRacer
    except ImportError:
        from mini_racer import MiniRacer  # type: ignore
        return MiniRacer


class _AsyncRunner:
    """持有常驻 asyncio 事件循环的 daemon 线程。

    用 ``submit(coro)`` 从任意线程把协程投递到该循环并阻塞等结果；
    绑定到该循环的 MiniRacer 上下文在所有调用间复用。
    """

    def __init__(self) -> None:
        self._loop = asyncio.new_event_loop()
        self._ready = threading.Event()
        self._thread = threading.Thread(
            target=self._run, name="mj-omml-v8-loop", daemon=True
        )
        self._thread.start()
        self._ready.wait(timeout=10)

    def _run(self) -> None:
        asyncio.set_event_loop(self._loop)
        self._ready.set()
        try:
            self._loop.run_forever()
        finally:
            try:
                self._loop.close()
            except Exception:
                pass

    def submit(self, coro, timeout: float = 60.0):
        if self._loop is None:
            raise RuntimeError("AsyncRunner 已关闭")
        future = asyncio.run_coroutine_threadsafe(coro, self._loop)
        return future.result(timeout=timeout)

    def shutdown(self) -> None:
        if self._loop is not None:
            self._loop.call_soon_threadsafe(self._loop.stop)
            self._thread.join(timeout=5)
            self._loop = None


async def _init_async(bundle_path: Path):
    """在专用循环上执行：创建 V8 上下文并加载 MathJax bundle。"""
    global _ctx
    MiniRacer = _import_mini_racer()
    _ctx = MiniRacer()
    bundle_src = bundle_path.read_text(encoding="utf-8")
    await _ctx.eval_cancelable(bundle_src)
    return _ctx


def init(force: bool = False) -> None:
    """一次性初始化 V8 上下文与 XSLT 样式表（幂等）。

    关键：``_INIT_ATTEMPTED`` 只在全部成功后置位；任一步骤抛异常则
    清理半初始化状态，下次调用可重新尝试。
    """
    global _runner, _ctx, _xslt, _INIT_ATTEMPTED

    if _INIT_ATTEMPTED and not force:
        return

    if _runner is not None:
        _runner.shutdown()
        _runner = None
    _ctx = None
    _xslt = None

    try:
        bundle_path = get_resource_path("mathjax-bundle.js")
        if not bundle_path.exists():
            raise FileNotFoundError(
                f"找不到 mathjax-bundle.js: {bundle_path}"
            )
        _runner = _AsyncRunner()
        _runner.submit(_init_async(bundle_path), timeout=120)

        xsl_path = get_resource_path("MML2OMML.XSL")
        if not xsl_path.exists():
            raise FileNotFoundError(f"找不到 MML2OMML.XSL: {xsl_path}")
        with xsl_path.open("rb") as f:
            xsl_doc = etree.parse(f)
        _xslt = etree.XSLT(xsl_doc)
    except Exception:
        if _runner is not None:
            _runner.shutdown()
            _runner = None
        _ctx = None
        _xslt = None
        raise

    _INIT_ATTEMPTED = True


async def _latex_to_mathml_async(latex: str, display: bool) -> str:
    """在专用循环上执行：调用 globalThis.latexToMathML。"""
    if _ctx is None:
        raise RuntimeError("V8 上下文未初始化")
    # 拼 JS 单引号字符串：除反斜杠/引号外，必须转义真实换行/回车/制表符，
    # 否则多行公式（含 array、aligned 等）会产生 JS SyntaxError。
    safe_latex = (
        latex.replace("\\", "\\\\")
        .replace("'", "\\'")
        .replace('"', '\\"')
        .replace("\r", "\\r")
        .replace("\n", "\\n")
        .replace("\t", "\\t")
    )
    display_js = "true" if display else "false"
    code = (
        f"JSON.stringify(globalThis.latexToMathML('{safe_latex}', {display_js}))"
    )
    result = await _ctx.eval_cancelable(code)
    if not isinstance(result, str):
        raise TypeError(f"V8 返回非字符串: {type(result).__name__}")
    try:
        mathml_str = json.loads(result)
    except json.JSONDecodeError as e:
        raise ValueError(f"MathJax 输出不是合法 JSON 字符串: {result!r} ({e})") from e
    if not isinstance(mathml_str, str) or "<math" not in mathml_str:
        raise ValueError(f"MathJax 输出不像 MathML: {mathml_str!r}")
    return mathml_str


def latex_to_mathml(latex: str, display: bool = True) -> str:
    """LaTeX → MathML <math>...</math> 字符串（经 MathJax V8）。"""
    if _ctx is None or _runner is None or _xslt is None:
        init(force=True)
    else:
        init()
    try:
        return _runner.submit(_latex_to_mathml_async(latex, display), timeout=30)
    except Exception as e:
        raise ValueError(f"MathJax 转换失败，LaTeX: {latex!r}: {e}") from e


_OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_OMML_NSMAP = {"m": _OMML_NS}


def mathml_to_omml(mathml_str: str, display: bool = True):
    """MathML 字符串 → OMML lxml 元素。

    display=False 返回 ``<m:oMath>``（行内）；display=True 返回
    ``<m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>``（显示）。
    """
    init()
    mathml_doc = etree.parse(io.BytesIO(mathml_str.encode("utf-8")))
    try:
        result_tree = _xslt(mathml_doc)
    except etree.XSLTParseError as e:
        raise ValueError(f"MML2OMML XSLT 转换失败: {e}") from e
    omml_root = result_tree.getroot()
    _reapply_m_namespace(omml_root)

    if display:
        para = etree.Element("{%s}oMathPara" % _OMML_NS, nsmap=_OMML_NSMAP)
        para.append(omml_root)
        return para
    return omml_root


def _reapply_m_namespace(el) -> None:
    """递归确保树中所有元素都带 OMML 命名空间 URI。"""
    if el.tag is etree.Comment:
        return
    if not el.tag.startswith("{"):
        el.tag = "{%s}%s" % (_OMML_NS, el.tag)
    else:
        ns, _, local = el.tag[1:].partition("}")
        if ns != _OMML_NS:
            el.tag = "{%s}%s" % (_OMML_NS, local)
    for child in el:
        _reapply_m_namespace(child)


def latex_to_omml(latex: str, display: bool = True):
    """完整链路：LaTeX → OMML 元素（m:oMath 或 m:oMathPara）。"""
    mathml_str = latex_to_mathml(latex, display=display)
    return mathml_to_omml(mathml_str, display=display)


def latex_to_omml_xml_str(latex: str, display: bool = True) -> str:
    """便捷接口：OMML 元素序列化为 XML 字符串。"""
    el = latex_to_omml(latex, display=display)
    return etree.tostring(el, pretty_print=True, encoding="unicode")


# --- python-docx 集成 --------------------------------------------------------

def _omml_to_parseable_xml(omml_el) -> str:
    """序列化 OMML 元素，确保根元素声明 xmlns:m（parse_xml 必需）。"""
    xml_str = etree.tostring(omml_el, encoding="unicode")
    if "xmlns:m" not in xml_str.split(">", 1)[0]:
        local_name = omml_el.tag.split("}")[-1]
        xml_str = xml_str.replace(
            local_name,
            '%s xmlns:m="%s"' % (local_name, _OMML_NS),
            1,
        )
    return xml_str


def insert_equation_into_paragraph(
    paragraph: Paragraph,
    latex: str,
    display: bool = True,
) -> None:
    """把公式 OMML 元素追加插入到已有 python-docx 段落。"""
    omml_el = latex_to_omml(latex, display=display)
    xml_str = _omml_to_parseable_xml(omml_el)
    omml_pyxml = parse_xml(xml_str)
    paragraph._p.append(omml_pyxml)


def append_equation_to_document(
    doc: Document,
    latex: str,
    display: bool = True,
) -> Paragraph:
    """在文档末尾追加一个含公式的新段落。"""
    p = doc.add_paragraph()
    insert_equation_into_paragraph(p, latex, display=display)
    return p


# --- 自测：python mj_omml.py "x^2" ------------------------------------------

def _cli() -> int:
    if len(sys.argv) < 2:
        print("用法: python mj_omml.py '<latex>' [--inline]")
        return 2
    latex = sys.argv[1]
    display = "--inline" not in sys.argv[2:]
    try:
        print(latex_to_omml_xml_str(latex, display=display))
    except Exception as e:
        print(f"错误: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(_cli())
