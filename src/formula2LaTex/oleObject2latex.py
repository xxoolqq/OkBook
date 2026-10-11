# -*- coding: utf-8 -*-
"""实现解析MathType 软件产生的oleObject.bin为 Latex公式
调用mtefpy实现
这段代码实现的是传入包含mathtype公式的docx转为latex公式的docx，需要改造
"""

import zipfile
import os
import shutil
from lxml import etree
from mtefpy import mtef

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
}
PACKAGE_REL_NS = {
    "r": "http://schemas.openxmlformats.org/package/2006/relationships"
}


def parse_mtef_ole_bin(ole_bin: bytes) -> tuple[str, str]:
    """
    调用MTEF‑py解析oleObject.bin二进制，返回($$公式$$, 错误信息)
    :param ole_bin: oleObject.bin原始二进制
    :return: (formula_str, err_msg)
    """
    try:
        mtef_obj, err = mtef.MTEF.OpenBytes(ole_bin)
        if err is not None:
            return r"$$[解析失败]$$", f"MTEF.OpenBytes错误:{err}"
        latex_raw = mtef_obj.Translate()
        # 关键：清除首尾所有$符号，避免重复美元符号
        stripped = latex_raw.strip("$").strip()
        formula_out = f"{latex_raw}"
        return formula_out, ""
    except Exception as e:
        return r"$$[异常解析失败]$$", f"Exception:{str(e)}"


def replace_mathtype_with_latex(docx_path: str, out_docx_path: str):
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"文件不存在: {docx_path}")

    tmp_dir = "_tmp_docx_unpack"
    if os.path.exists(tmp_dir):
        shutil.rmtree(tmp_dir)
    os.makedirs(tmp_dir)

    with zipfile.ZipFile(docx_path, 'r') as zf:
        zf.extractall(tmp_dir)

    doc_xml_path = os.path.join(tmp_dir, "word", "document.xml")
    rels_path = os.path.join(tmp_dir, "word", "_rels", "document.xml.rels")

    rels_root = etree.parse(rels_path).getroot()
    rid_to_target = {}
    for rel in rels_root.xpath(".//r:Relationship", namespaces=PACKAGE_REL_NS):
        rid = rel.get("Id")
        target = rel.get("Target")
        rid_to_target[rid] = target

    tree = etree.parse(doc_xml_path)
    doc_root = tree.getroot()

    ole_nodes = doc_root.xpath(".//o:OLEObject", namespaces=NS)
    print(f"一共找到 {len(ole_nodes)} 个 MathType OLE公式")

    for ole_node in ole_nodes:
        rid_ole = ole_node.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if not rid_ole:
            continue

        w_object_elem = ole_node.getparent()
        if w_object_elem.tag != "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}object":
            continue

        print(f"\n====处理 OLE rId={rid_ole}====")
        formula_text = r"$$[无ole二进制]$$"
        err_log = ""

        ole_rel_target = rid_to_target.get(rid_ole)
        if ole_rel_target:
            ole_bin_path = os.path.join(tmp_dir, "word", ole_rel_target)
            ole_bin_path = ole_bin_path.replace("\\", "/")
            try:
                with open(ole_bin_path, "rb") as f:
                    ole_bin = f.read()
                print(f"读取oleObject.bin，字节长度:{len(ole_bin)}")
                formula_text, err_log = parse_mtef_ole_bin(ole_bin)
                if err_log:
                    print(f"解析警告：{err_log}")
            except Exception as e:
                err_log = f"读取ole bin失败:{e}"
                print(err_log)

        print(f"替换文本：{formula_text}")

        # 构造Word文本run节点
        ns_w = NS["w"]
        run_elem = etree.Element(f"{{{ns_w}}}r")
        t_elem = etree.Element(f"{{{ns_w}}}t")
        t_elem.text = formula_text
        run_elem.append(t_elem)

        parent_of_object = w_object_elem.getparent()
        parent_of_object.replace(w_object_elem, run_elem)

    tree.write(doc_xml_path, encoding="utf-8", xml_declaration=True, pretty_print=False)

    def zip_dir(in_dir, out_zip):
        with zipfile.ZipFile(out_zip, "w", zipfile.ZIP_DEFLATED) as zout:
            for root, _, files in os.walk(in_dir):
                for fname in files:
                    full_path = os.path.join(root, fname)
                    arcname = os.path.relpath(full_path, in_dir)
                    zout.write(full_path, arcname)

    zip_dir(tmp_dir, out_docx_path)
    shutil.rmtree(tmp_dir)
    print(f"\n全部处理完成，输出文档 {out_docx_path}")


if __name__ == "__main__":
    INPUT_DOCX = r"input2.docx"
    OUTPUT_DOCX = r"output2_replaced.docx"
    replace_mathtype_with_latex(INPUT_DOCX, OUTPUT_DOCX)
