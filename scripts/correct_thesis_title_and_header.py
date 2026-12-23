# -*- coding: utf-8 -*-
"""在不重排正文的前提下，更正论文题目并校准非封面页眉横线位置。

只接受 DOCX，始终输出新副本。中文题目会在封面之后的正文题目页、非封面
页眉和文档元数据中同步更新；可选的英文题目只更新英文摘要题目行。封面节
及封面内容不参与文字替换。页眉下边框是可打印的 0.5 pt 实线，文字到横线
的间距默认设为 1 pt，与最新模板一致。
"""
from __future__ import annotations

import argparse
import os
import tempfile
import zipfile
from pathlib import Path

from lxml import etree as ET
from docx_output import new_docx_path, stage_docx


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DC_NS = "http://purl.org/dc/elements/1.1/"
NS = {"w": W_NS, "r": R_NS, "pr": PKG_REL_NS, "dc": DC_NS}
HEADER_BORDER_SPACE_PT = 1


def w(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def _path(value: str | Path) -> Path:
    return Path(value).expanduser().resolve()


def _paragraph_text(paragraph: ET._Element) -> str:
    return "".join(node.text or "" for node in paragraph.iter(w("t")))


def _replace_text_in_paragraph(paragraph: ET._Element, old: str, new: str) -> int:
    """替换一个段落中的精确题目，保留第一个文字 run 的原有格式。"""
    nodes = list(paragraph.iter(w("t")))
    combined = "".join(node.text or "" for node in nodes)
    count = combined.count(old)
    if not count:
        return 0
    # 题目行和页眉都是单一语义文本。若 Word 将它们拆成多个 run，仍以首个
    # run 保留格式，其他 run 清空，避免跨 run 的半替换损坏题目。
    nodes[0].text = combined.replace(old, new)
    for node in nodes[1:]:
        node.text = ""
    return count


def _body_paragraphs_after_cover(body: ET._Element) -> list[ET._Element]:
    """返回封面分节之后的正文段落；无外部封面时退化为全部正文段落。"""
    children = list(body)
    first_section_end = next(
        (index for index, child in enumerate(children)
         if child.tag == w("p")
         and child.find(f"{w('pPr')}/{w('sectPr')}") is not None),
        None,
    )
    search = children if first_section_end is None else children[first_section_end + 1:]
    return [child for child in search if child.tag == w("p")]


def _header_targets_for_non_cover_sections(document: ET._Element,
                                           rels_root: ET._Element) -> set[str]:
    rel_map = {
        relation.get("Id"): relation.get("Target")
        for relation in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
        if relation.get("Type", "").endswith("/header")
    }
    targets: set[str] = set()
    inherited_default: str | None = None
    for index, section in enumerate(document.xpath(".//w:sectPr", namespaces=NS)):
        header = next((reference for reference in section.findall(w("headerReference"))
                       if reference.get(w("type")) == "default"), None)
        if header is not None:
            inherited_default = rel_map.get(header.get(f"{{{R_NS}}}id"))
        if index and inherited_default and not inherited_default.startswith("../"):
            targets.add("word/" + inherited_default)
    return targets


def _set_header_border(header_xml: bytes, *, border_space: int) -> bytes:
    root = ET.fromstring(header_xml)
    paragraph = next((item for item in root.findall(w("p")) if _paragraph_text(item)), None)
    if paragraph is None:
        return header_xml
    props = paragraph.find(w("pPr"))
    if props is None:
        props = ET.Element(w("pPr"))
        paragraph.insert(0, props)
    for old in props.findall(w("pBdr")):
        props.remove(old)
    borders = ET.Element(w("pBdr"))
    bottom = ET.SubElement(borders, w("bottom"))
    bottom.set(w("val"), "single")
    bottom.set(w("sz"), "4")
    bottom.set(w("space"), str(border_space))
    bottom.set(w("color"), "auto")
    children = list(props)
    insert_at = next(
        (index for index, child in enumerate(children)
         if child.tag in {w("spacing"), w("ind"), w("jc")}),
        len(children),
    )
    props.insert(insert_at, borders)
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _read_parts(source: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(source, "r") as archive:
        if archive.testzip() is not None:
            raise RuntimeError("输入 DOCX 的 ZIP 结构损坏，已停止修改。")
        return {info.filename: archive.read(info.filename) for info in archive.infolist()}


def _write_parts(parts: dict[str, bytes], output: Path) -> None:
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)


def _apply_header_rule_to_parts(parts: dict[str, bytes], document: ET._Element,
                                *, border_space: int) -> set[str]:
    rels_name = "word/_rels/document.xml.rels"
    if rels_name not in parts:
        raise RuntimeError("DOCX 缺少正文页眉关系，已停止修改。")
    rels_root = ET.fromstring(parts[rels_name])
    targets = _header_targets_for_non_cover_sections(document, rels_root)
    if not targets:
        raise RuntimeError("未找到封面之后的活动页眉，已停止修改。")
    for target in targets:
        if target not in parts:
            raise RuntimeError(f"页眉部件缺失：{target}")
        parts[target] = _set_header_border(parts[target], border_space=border_space)
    return targets


def adjust_header_rule(docx_path: str | Path, *, border_space: int = HEADER_BORDER_SPACE_PT) -> set[str]:
    """在已新建的输出 DOCX 上原子校准页眉横线，供封面合并流程调用。"""
    target = _path(docx_path)
    if not target.is_file() or target.suffix.lower() != ".docx":
        raise FileNotFoundError(f"需要存在的 DOCX：{target}")
    if not 1 <= border_space <= 31:
        raise ValueError("页眉横线与文字的间距必须在 1–31 pt 之间。")
    parts = _read_parts(target)
    if "word/document.xml" not in parts:
        raise RuntimeError("DOCX 缺少正文 XML，已停止修改。")
    document = ET.fromstring(parts["word/document.xml"])
    targets = _apply_header_rule_to_parts(parts, document, border_space=border_space)
    with tempfile.TemporaryDirectory(prefix="thesis-header-", dir=target.parent) as directory:
        temporary = Path(directory) / "header.docx"
        _write_parts(parts, temporary)
        os.replace(temporary, target)
    return targets


def correct(input_path: str | Path, output_path: str | Path, *, old_title: str,
            title: str, old_english_title: str | None, english_title: str | None,
            border_space: int) -> tuple[Path, int, int, set[str]]:
    source = _path(input_path)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise FileNotFoundError(f"输入必须是存在的 DOCX：{source}")
    output = new_docx_path(output_path, source)
    if not old_title or not title:
        raise ValueError("--old-title 和 --title 均不能为空。")
    if bool(old_english_title) != bool(english_title):
        raise ValueError("--old-english-title 与 --english-title 必须同时提供或同时省略。")
    if not 1 <= border_space <= 31:
        raise ValueError("页眉横线与文字的间距必须在 1–31 pt 之间。")
    parts = _read_parts(source)
    if "word/document.xml" not in parts:
        raise RuntimeError("DOCX 缺少正文 XML，已停止修改。")
    document = ET.fromstring(parts["word/document.xml"])
    body = document.find(w("body"))
    if body is None:
        raise RuntimeError("DOCX 缺少正文内容，已停止修改。")

    chinese_count = 0
    english_count = 0
    for paragraph in _body_paragraphs_after_cover(body):
        chinese_count += _replace_text_in_paragraph(paragraph, old_title, title)
        if old_english_title and english_title:
            english_count += _replace_text_in_paragraph(
                paragraph, old_english_title, english_title)
    if not chinese_count:
        raise RuntimeError(f"封面之后未找到中文旧题目“{old_title}”，已停止修改。")
    if old_english_title and not english_count:
        raise RuntimeError(f"封面之后未找到英文旧题目“{old_english_title}”，已停止修改。")

    targets = _apply_header_rule_to_parts(parts, document, border_space=border_space)
    for target in targets:
        header = ET.fromstring(parts[target])
        for paragraph in header.findall(w("p")):
            _replace_text_in_paragraph(paragraph, old_title, title)
        parts[target] = ET.tostring(
            header, xml_declaration=True, encoding="UTF-8", standalone=True)

    core_name = "docProps/core.xml"
    if core_name in parts:
        core = ET.fromstring(parts[core_name])
        node = core.find(f"{{{DC_NS}}}title")
        if node is None:
            node = ET.SubElement(core, f"{{{DC_NS}}}title")
        node.text = title
        parts[core_name] = ET.tostring(
            core, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/document.xml"] = ET.tostring(
        document, xml_declaration=True, encoding="UTF-8", standalone=True)
    with stage_docx(output, source) as temporary:
        _write_parts(parts, temporary)
    return output, chinese_count, english_count, targets


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="更正论文题目并校准非封面页眉横线位置（不修改封面）")
    parser.add_argument("--input", required=True, help="需要修复的 DOCX")
    parser.add_argument("-o", "--output", required=True, help="新的输出 DOCX，不能覆盖输入")
    parser.add_argument("--old-title", required=True, help="封面之后正文中现有的中文题目")
    parser.add_argument("--title", required=True, help="新的中文题目")
    parser.add_argument("--old-english-title", default=None, help="现有英文题目；提供时必须同时给 --english-title")
    parser.add_argument("--english-title", default=None, help="新的英文题目；提供时必须同时给 --old-english-title")
    parser.add_argument("--header-border-space", type=int, default=HEADER_BORDER_SPACE_PT,
                        help="页眉文字至横线的间距（pt，默认 1）")
    args = parser.parse_args(argv)
    output, chinese_count, english_count, headers = correct(
        args.input, args.output, old_title=args.old_title, title=args.title,
        old_english_title=args.old_english_title, english_title=args.english_title,
        border_space=args.header_border_space)
    print(f"已更正中文题目位置：{chinese_count} 处")
    if args.old_english_title:
        print(f"已更正英文题目位置：{english_count} 处")
    print(f"已校准非封面页眉：{len(headers)} 个")
    print(f"已输出：{output}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"错误：{exc}")
        raise SystemExit(1)
