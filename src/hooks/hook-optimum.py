# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 局部 hook：optimum

optimum/onnxruntime/modeling.py 在 **import 期**用 transformers 的
``@add_start_docstrings`` 装饰器，而该装饰器内部会调用
``inspect.getsource(func)``（见 transformers/utils/doc.py 的
``get_docstring_indentation_level``）。冻结态若模块只以 .pyc 形式存在于 PYZ，
没有源码可取，就会抛 ``OSError: could not get source code``，
导致 ``pix2text``（latex_ocr 依赖 optimum 的 ORTModel）整个导入失败。

``pyz+py`` 让 PyInstaller 额外把源码 .py 一并收集，运行时优先从源码加载，
``inspect.getsource`` 即可正常工作。transformers / torchvision 官方 hook
用的是同一手法。
"""

module_collection_mode = "pyz+py"
