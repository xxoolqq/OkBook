# -*- coding: utf-8 -*-
"""批量将目录下的 .doc 文档转换为 .docx 文档（依赖本机安装的 Microsoft Word）。

既可命令行独立使用，也可被 GUI（main.py）作为库调用。
"""
import argparse
from pathlib import Path

import pythoncom
import win32com.client

# Word 另存为格式常量：wdFormatDocumentDefault = 16，即 .docx
WD_FORMAT_DOCX = 16


def list_doc_files(input_dir, recursive: bool = False) -> list:
    """收集目录下所有待转换的 .doc 文件（自动跳过 Word 临时文件 ~$xxx.doc）。"""
    input_dir = Path(input_dir).resolve()
    if not input_dir.is_dir():
        raise NotADirectoryError(f"目录不存在: {input_dir}")
    pattern = "**/*.doc" if recursive else "*.doc"
    return [
        p for p in input_dir.glob(pattern)
        if p.is_file() and p.suffix.lower() == ".doc" and not p.name.startswith("~$")
    ]


def convert_files(doc_files, output_dir, progress=None) -> tuple:
    """批量转换 .doc 文件列表，返回 (成功数, 失败数)。

    :param doc_files: .doc 文件 Path 列表
    :param output_dir: 输出目录，不存在则自动创建
    :param progress: 进度回调 progress(文件名, 是否成功, 消息)，用于 GUI 显示
    """
    # 兼容被 GUI 在子线程中调用：COM 需要先初始化
    pythoncom.CoInitialize()
    output_dir = Path(output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    success = failed = 0
    try:
        for doc_path in doc_files:
            try:
                docx_path = output_dir / (doc_path.stem + ".docx")
                doc = word.Documents.Open(str(doc_path), ReadOnly=True)
                try:
                    doc.SaveAs2(str(docx_path), FileFormat=WD_FORMAT_DOCX)
                    doc.CompatibilityMode = 0
                finally:
                    doc.Close(False)
                if progress:
                    progress(doc_path.name, True, docx_path.name)
                success += 1
            except Exception as e:
                if progress:
                    progress(doc_path.name, False, str(e))
                failed += 1
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
    return success, failed


def batch_convert(input_dir, output_dir=None, recursive: bool = False, progress=None) -> tuple:
    """批量转换 input_dir 下所有 .doc 文件，返回 (成功数, 失败数)。

    :param input_dir: 源目录
    :param output_dir: 输出目录，默认与源目录相同
    :param recursive: 是否递归处理子目录
    :param progress: 进度回调 progress(文件名, 是否成功, 消息)
    """
    doc_files = list_doc_files(input_dir, recursive)
    if not doc_files:
        if progress:
            progress("", False, f"在 {input_dir} 中未找到 .doc 文件")
        return 0, 0
    return convert_files(doc_files, Path(output_dir) if output_dir else Path(input_dir), progress)


def _print_progress(name: str, ok: bool, msg: str) -> None:
    if name:
        print(f"[成功] {name} -> {msg}" if ok else f"[失败] {name}: {msg}")
    else:
        print(msg)


def main():
    parser = argparse.ArgumentParser(description="批量将目录下的 .doc 文档转换为 .docx")
    parser.add_argument("input_dir", help="包含 .doc 文件的目录")
    parser.add_argument("-o", "--output-dir", default=None, help="输出目录（默认与源目录相同）")
    parser.add_argument("-r", "--recursive", action="store_true", help="递归处理子目录")
    args = parser.parse_args()
    success, failed = batch_convert(args.input_dir, args.output_dir, args.recursive, _print_progress)
    print(f"转换完成：成功 {success} 个，失败 {failed} 个")


if __name__ == "__main__":
    main()
