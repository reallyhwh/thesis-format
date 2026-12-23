# -*- coding: utf-8 -*-
"""局部修复已保存论文 DOCX 的英文摘要信息栏与目录页眉。

本脚本直接处理 OOXML 包并始终输出新文件，因此即使源稿仍由 WPS 打开也不会
重排或覆盖它。仅做以下三项精确修改：

* 将英文题目和 ``Abstract:`` 正文之间的作者信息栏改为模板要求的三行；
* 将目录切为独立“下一页”分节，并设置居中的 ``目 录`` 专用页眉；
* 明确前置罗马页码、目录罗马连续页码、正文阿拉伯页码的分区。

不改中文摘要、英文摘要和关键词的正文文字，不把 Word 内容转换为图片或 PDF。
外部封面合并仍必须使用 ``merge_cover.py`` 和 Windows Microsoft Word。
"""
from __future__ import annotations

import argparse
import copy
import sys
import zipfile
from pathlib import Path

from lxml import etree as ET
from docx_output import new_docx_path, stage_docx


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"w": W_NS, "r": R_NS, "pr": PKG_REL_NS, "ct": CT_NS}


def w(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def _path(value: str) -> Path:
    return Path(value).expanduser().resolve()


def _paragraph_text(paragraph: ET._Element) -> str:
    return "".join(text.text or "" for text in paragraph.iter(w("t"))).strip()


def _normal(text: str) -> str:
    return "".join(text.split())


def _set_or_insert_pg_num_type(sect_pr: ET._Element, fmt: str | None,
                               start: int | None = None) -> None:
    """写入页码格式；None 表示封面无页码设置。"""
    for old in sect_pr.findall(w("pgNumType")):
        sect_pr.remove(old)
    if fmt is None:
        return
    page_number = ET.Element(w("pgNumType"))
    page_number.set(w("fmt"), fmt)
    if start is not None:
        page_number.set(w("start"), str(start))
    children = list(sect_pr)
    margin_index = next((i for i, child in enumerate(children)
                         if child.tag == w("pgMar")), None)
    if margin_index is None:
        raise RuntimeError("发现不含页边距的分节，停止写入页码格式。")
    sect_pr.insert(margin_index + 1, page_number)


def _make_english_info_paragraph(text: str, *, bold: bool,
                                 after: str | None = None) -> ET._Element:
    paragraph = ET.Element(w("p"))
    props = ET.SubElement(paragraph, w("pPr"))
    spacing = ET.SubElement(props, w("spacing"))
    spacing.set(w("line"), "360")
    spacing.set(w("lineRule"), "auto")
    if after is not None:
        spacing.set(w("after"), after)
    ET.SubElement(props, w("jc")).set(w("val"), "center")
    ET.SubElement(props, w("ind")).set(w("firstLine"), "0")

    run = ET.SubElement(paragraph, w("r"))
    rpr = ET.SubElement(run, w("rPr"))
    fonts = ET.SubElement(rpr, w("rFonts"))
    for key in ("ascii", "hAnsi", "eastAsia"):
        fonts.set(w(key), "Times New Roman")
    if bold:
        ET.SubElement(rpr, w("b"))
    ET.SubElement(rpr, w("color")).set(w("val"), "000000")
    ET.SubElement(rpr, w("sz")).set(w("val"), "24")
    ET.SubElement(rpr, w("szCs")).set(w("val"), "24")
    content = ET.SubElement(run, w("t"))
    content.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    content.text = text
    return paragraph


def _make_section_break(section_properties: ET._Element) -> ET._Element:
    """用指定节属性创建下一页分节符所在的空段落。"""
    paragraph = ET.Element(w("p"))
    props = ET.SubElement(paragraph, w("pPr"))
    props.append(section_properties)
    return paragraph


def _toc_header_xml(text: str) -> bytes:
    root = ET.Element(w("hdr"), nsmap={"w": W_NS, "r": R_NS})
    paragraph = ET.SubElement(root, w("p"))
    props = ET.SubElement(paragraph, w("pPr"))
    borders = ET.SubElement(props, w("pBdr"))
    bottom = ET.SubElement(borders, w("bottom"))
    bottom.set(w("val"), "single")
    bottom.set(w("sz"), "4")
    bottom.set(w("space"), "1")
    bottom.set(w("color"), "auto")
    spacing = ET.SubElement(props, w("spacing"))
    spacing.set(w("line"), "240")
    spacing.set(w("lineRule"), "auto")
    ET.SubElement(props, w("jc")).set(w("val"), "center")
    run = ET.SubElement(paragraph, w("r"))
    rpr = ET.SubElement(run, w("rPr"))
    fonts = ET.SubElement(rpr, w("rFonts"))
    for key in ("ascii", "hAnsi", "eastAsia"):
        fonts.set(w(key), "宋体")
    ET.SubElement(rpr, w("color")).set(w("val"), "000000")
    ET.SubElement(rpr, w("sz")).set(w("val"), "21")
    ET.SubElement(rpr, w("szCs")).set(w("val"), "21")
    value = ET.SubElement(run, w("t"))
    value.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    value.text = text
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _next_relationship_id(rels_root: ET._Element) -> str:
    taken = {rel.get("Id") for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")}
    number = 1
    while f"rIdTocHeader{number}" in taken:
        number += 1
    return f"rIdTocHeader{number}"


def _add_toc_header_reference(sect_pr: ET._Element, relationship_id: str) -> None:
    """替换目录节默认页眉，其他页眉/页脚关系维持不变。"""
    for reference in list(sect_pr.findall(w("headerReference"))):
        if reference.get(w("type")) == "default":
            sect_pr.remove(reference)
    new_reference = ET.Element(w("headerReference"))
    new_reference.set(w("type"), "default")
    new_reference.set(f"{{{R_NS}}}id", relationship_id)
    children = list(sect_pr)
    index = next((i for i, child in enumerate(children)
                  if child.tag not in {w("headerReference"), w("footerReference")}),
                 len(children))
    sect_pr.insert(index, new_reference)


def _remove_old_toc_page_break(body: ET._Element, toc_index: int) -> int:
    """删除目录前旧分页段落，返回删除后目录的 child 索引。"""
    if toc_index <= 0:
        raise RuntimeError("目录位于文档开头，无法安全建立分节。")
    previous = list(body)[toc_index - 1]
    if previous.tag == w("p") and previous.xpath('.//w:br[@w:type="page"]', namespaces=NS):
        body.remove(previous)
        return toc_index - 1
    return toc_index


def _locate_index(body: ET._Element, predicate, description: str) -> int:
    for index, child in enumerate(list(body)):
        if child.tag == w("p") and predicate(_paragraph_text(child)):
            return index
    raise RuntimeError(f"未找到{description}；为避免误改已停止。")


def _add_content_type(content_types: ET._Element, part_name: str) -> None:
    for override in content_types.findall(f"{{{CT_NS}}}Override"):
        if override.get("PartName") == part_name:
            return
    override = ET.SubElement(content_types, f"{{{CT_NS}}}Override")
    override.set("PartName", part_name)
    override.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")


def repair(input_path: str, output_path: str, *, name_pinyin: str,
           student_id: str, major_en: str, year: str, school_en: str,
           toc_header: str) -> Path:
    source = _path(input_path)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise FileNotFoundError(f"输入必须是存在的 DOCX：{source}")
    output = new_docx_path(output_path, source)

    with zipfile.ZipFile(source, "r") as source_zip:
        parts = {info.filename: source_zip.read(info.filename) for info in source_zip.infolist()}
        document = ET.fromstring(parts["word/document.xml"])
        body = document.find(w("body"))
        if body is None:
            raise RuntimeError("DOCX 缺少正文 XML，停止修复。")

        # 只定位正文中的 Abstract:，不会把标题文字误当作摘要正文。
        abstract_index = _locate_index(
            body, lambda text: text.startswith("Abstract:"), "英文摘要正文（Abstract:）")
        author_index = next(
            (i for i in range(abstract_index - 1, -1, -1)
             if list(body)[i].tag == w("p") and _paragraph_text(list(body)[i])), None)
        if author_index is None:
            raise RuntimeError("英文摘要标题前未找到作者信息栏；为避免误改已停止。")
        old_author = list(body)[author_index]
        lines = [
            _make_english_info_paragraph(name_pinyin, bold=False),
            _make_english_info_paragraph(
                f"{student_id}, {major_en}, {year}", bold=False),
            _make_english_info_paragraph(school_en, bold=False, after="720"),
        ]
        body.replace(old_author, lines[0])
        body.insert(author_index + 1, lines[1])
        body.insert(author_index + 2, lines[2])

        toc_index = _locate_index(body, lambda text: _normal(text) == "目录", "目录标题“目 录”")
        toc_index = _remove_old_toc_page_break(body, toc_index)

        # 合并封面后的文档节顺序必须是：封面、前置、正文第1章……
        # 复制前置节属性并插入到目录前；原前置节属性随即成为目录节属性。
        old_sections = document.xpath(".//w:sectPr", namespaces=NS)
        if len(old_sections) < 3:
            raise RuntimeError(
                f"只找到 {len(old_sections)} 个分节，预期至少3个（封面/前置/正文）。")
        front_section = old_sections[1]
        body.insert(toc_index, _make_section_break(copy.deepcopy(front_section)))

        rels = ET.fromstring(parts["word/_rels/document.xml.rels"])
        relationship_id = _next_relationship_id(rels)
        relationship = ET.SubElement(rels, f"{{{PKG_REL_NS}}}Relationship")
        relationship.set("Id", relationship_id)
        relationship.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header")
        relationship.set("Target", "header_toc.xml")
        _add_toc_header_reference(front_section, relationship_id)

        # 分节插入后：0封面、1摘要/英文摘要、2目录、3第1章、其余正文。
        sections = document.xpath(".//w:sectPr", namespaces=NS)
        if len(sections) < 4:
            raise RuntimeError("插入目录分节后未形成封面/摘要/目录/正文四个分节。")
        _set_or_insert_pg_num_type(sections[0], None)
        _set_or_insert_pg_num_type(sections[1], "upperRoman", 1)
        _set_or_insert_pg_num_type(sections[2], "upperRoman")
        _set_or_insert_pg_num_type(sections[3], "decimal", 1)
        for section in sections[4:]:
            _set_or_insert_pg_num_type(section, "decimal")

        content_types = ET.fromstring(parts["[Content_Types].xml"])
        _add_content_type(content_types, "/word/header_toc.xml")
        parts["word/document.xml"] = ET.tostring(
            document, xml_declaration=True, encoding="UTF-8", standalone=True)
        parts["word/_rels/document.xml.rels"] = ET.tostring(
            rels, xml_declaration=True, encoding="UTF-8", standalone=True)
        parts["[Content_Types].xml"] = ET.tostring(
            content_types, xml_declaration=True, encoding="UTF-8", standalone=True)
        parts["word/header_toc.xml"] = _toc_header_xml(toc_header)

        with stage_docx(output, source) as temporary:
            with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target_zip:
                for name, data in parts.items():
                    target_zip.writestr(name, data)
    return output


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="修复已保存 DOCX 的英文摘要信息栏和目录页眉（不改摘要正文）")
    parser.add_argument("--input", required=True, help="已经保存、需要修复的 DOCX")
    parser.add_argument("-o", "--output", required=True, help="新的输出 DOCX，不能覆盖输入")
    parser.add_argument("--name-pinyin", required=True, help="姓名拼音，例如 Li Moumou")
    parser.add_argument("--student-id", required=True, help="学号")
    parser.add_argument("--major-en", required=True, help="专业英文，例如 Communication Engineering")
    parser.add_argument("--year", required=True, help="毕业届别年份")
    parser.add_argument("--school-en", required=True,
                        help="院校英文，例如 Information Engineering School, Chengyi College, Jimei University")
    parser.add_argument("--toc-header", default="目 录", help="目录页眉文字，默认“目 录”")
    args = parser.parse_args(argv)
    result = repair(args.input, args.output, name_pinyin=args.name_pinyin,
                    student_id=args.student_id, major_en=args.major_en,
                    year=args.year, school_en=args.school_en,
                    toc_header=args.toc_header)
    print(f"已输出：{result}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        raise SystemExit(1)
