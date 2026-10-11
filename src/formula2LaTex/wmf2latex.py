"""
本模块用于在检测到mathtype公式时，如果不能直接解析，就找到其对应的
 wmf 图像，转为png，调用ocr识别出latex公式，替换掉mathtype公式。

"""
import zipfile
import os
import shutil
from lxml import etree
from tools.wmf2str import mock_wmf_to_dollar_formula

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
}
PACKAGE_REL_NS = {
    "r": "http://schemas.openxmlformats.org/package/2006/relationships"
}


def replace_mathtype_with_latex(docx_path: str, out_docx_path: str):
    """
    读取docx，找到所有MathType o:OLEObject公式，读取对应wmf，调用wmf2str生成$$xxx$$文本，替换OLE对象，输出新docx
    :param docx_path: 原始docx路径
    :param out_docx_path: 输出修改后的docx路径
    """
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"文件不存在: {docx_path}")

    # 临时目录用于重组docx
    tmp_dir = "_tmp_docx_unpack"
    if os.path.exists(tmp_dir):
        shutil.rmtree(tmp_dir)
    os.makedirs(tmp_dir)

    # 1. 解压整个docx到临时文件夹
    with zipfile.ZipFile(docx_path, 'r') as zf:
        zf.extractall(tmp_dir)

    doc_xml_path = os.path.join(tmp_dir, "word", "document.xml")
    rels_path = os.path.join(tmp_dir, "word", "_rels", "document.xml.rels")

    # 读取关系表
    rels_root = etree.parse(rels_path).getroot()
    rid_to_target = {}
    for rel in rels_root.xpath(".//r:Relationship", namespaces=PACKAGE_REL_NS):
        rid = rel.get("Id")
        target = rel.get("Target")
        rid_to_target[rid] = target

    # 解析document.xml
    tree = etree.parse(doc_xml_path)
    doc_root = tree.getroot()

    ole_nodes = doc_root.xpath(".//o:OLEObject", namespaces=NS)
    print(f"一共找到 {len(ole_nodes)} 个 MathType OLE公式")

    for ole_node in ole_nodes:
        rid_ole = ole_node.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        if not rid_ole:
            continue

        # w:object 是OLE整个外层容器，要替换这个节点
        w_object_elem = ole_node.getparent()
        if w_object_elem.tag != "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}object":
            continue

        print(f"\n处理 OLE rId={rid_ole}")
        wmf_bytes = None

        # 找v:imagedata获取wmf rId
        imagedata_list = w_object_elem.xpath(".//v:imagedata", namespaces=NS)
        if imagedata_list:
            im_node = imagedata_list[0]
            wmf_rid = im_node.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            if wmf_rid and wmf_rid in rid_to_target:
                wmf_rel_target = rid_to_target[wmf_rid]
                wmf_full_zip = os.path.join(tmp_dir, "word", wmf_rel_target)
                wmf_full_zip = wmf_full_zip.replace("\\", "/")
                try:
                    with open(wmf_full_zip, "rb") as f:
                        wmf_bytes = f.read()
                    print(f"成功读取wmf二进制，大小 {len(wmf_bytes)} bytes")
                except Exception as e:
                    print(f"读取wmf失败: {e}")

        # 调用wmf2str生成$$包裹字符串；没有wmf给占位文本
        if wmf_bytes is not None:
            formula_text = mock_wmf_to_dollar_formula(wmf_bytes)
        else:
            formula_text = r"$$[未获取到wmf，无公式]$$"
        print(f"替换文本内容：{formula_text}")

        # ----------构建Word文本节点 <w:r><w:t>$$...$$</w:t></w:r>----------
        ns_w = NS["w"]
        run_elem = etree.Element(f"{{{ns_w}}}r")
        t_elem = etree.Element(f"{{{ns_w}}}t")
        t_elem.text = formula_text
        run_elem.append(t_elem)

        # 将原来的 <w:object> 替换成文本run节点
        parent_of_object = w_object_elem.getparent()
        parent_of_object.replace(w_object_elem, run_elem)

    # 保存修改后的document.xml
    tree.write(doc_xml_path, encoding="utf-8", xml_declaration=True)

    # 重新打包成新docx
    def zip_dir(in_dir, out_zip):
        with zipfile.ZipFile(out_zip, "w", zipfile.ZIP_DEFLATED) as zout:
            for root, _, files in os.walk(in_dir):
                for fname in files:
                    full_path = os.path.join(root, fname)
                    arcname = os.path.relpath(full_path, in_dir)
                    zout.write(full_path, arcname)

    zip_dir(tmp_dir, out_docx_path)

    # 清理临时文件夹
    shutil.rmtree(tmp_dir)
    print(f"\n全部替换完成！输出文档：{out_docx_path}")


if __name__ == "__main__":
    INPUT_DOCX = r"input2.docx"
    OUTPUT_DOCX = r"output_replaced.docx"
    replace_mathtype_with_latex(INPUT_DOCX, OUTPUT_DOCX)
