# -*- coding: utf-8 -*-
"""规范论文顺序编码引文，并为非封面页眉补充可打印下边框。

本脚本只写入新的 DOCX 输出文件。它会依据正文中参考文献的首次出现顺序，
把引用重新编号为 [1]、[2]……，并同步重排“参考文献”列表。方括号中的
普通数值范围（例如 [0,1]）不会被误当成文献引用。页眉下边框使用 0.5 pt
黑色实线，文字到横线保留 1 pt 留白，封面节不处理。
"""
from __future__ import annotations

import argparse
import copy
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree as ET
from docx_output import new_docx_path, stage_docx


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"w": W_NS, "r": R_NS, "pr": PKG_REL_NS}
REF_TOKEN = re.compile(r"\[([0-9][0-9\s,，、-]*)\]")
REF_ENTRY = re.compile(r"^\[(\d+)\]")


def w(name: str) -> str:
    return f"{{{W_NS}}}{name}"


def _path(value: str) -> Path:
    return Path(value).expanduser().resolve()


def _paragraph_text(paragraph: ET._Element) -> str:
    return "".join(text.text or "" for text in paragraph.iter(w("t"))).strip()


def _normalized(text: str) -> str:
    return "".join(text.split())


def _parse_reference_token(raw: str, valid_ids: set[int]) -> list[int] | None:
    """解析 [1]、[1,2]、[1-3]；含非文献号时返回 None。"""
    text = raw.replace("，", ",").replace("、", ",").replace(" ", "")
    if not text:
        return None
    numbers: list[int] = []
    for part in text.split(","):
        if not part:
            return None
        if "-" in part:
            pieces = part.split("-", 1)
            if len(pieces) != 2 or not all(piece.isdigit() for piece in pieces):
                return None
            start, end = (int(piece) for piece in pieces)
            if start > end:
                return None
            numbers.extend(range(start, end + 1))
        elif part.isdigit():
            numbers.append(int(part))
        else:
            return None
    return numbers if numbers and all(number in valid_ids for number in numbers) else None


def _format_reference_token(numbers: list[int]) -> str:
    """把连续编号压缩为 [3-4]，其余用逗号分隔。"""
    if not numbers:
        raise ValueError("不能格式化空引用编号")
    blocks: list[str] = []
    start = previous = numbers[0]
    for number in numbers[1:]:
        if number == previous + 1:
            previous = number
            continue
        blocks.append(str(start) if start == previous else f"{start}-{previous}")
        start = previous = number
    blocks.append(str(start) if start == previous else f"{start}-{previous}")
    return "[" + ",".join(blocks) + "]"


def _find_reference_heading(body: ET._Element) -> int:
    for index, child in enumerate(list(body)):
        if child.tag == w("p") and _normalized(_paragraph_text(child)) == "参考文献":
            return index
    raise RuntimeError("未找到正文中的“参考文献”标题，停止修改。")


def _reference_paragraphs(body: ET._Element, heading_index: int) -> dict[int, ET._Element]:
    entries: dict[int, ET._Element] = {}
    found_first = False
    for child in list(body)[heading_index + 1:]:
        if child.tag != w("p"):
            continue
        ppr = child.find(w("pPr"))
        if found_first and ppr is not None and ppr.find(w("sectPr")) is not None:
            break
        match = REF_ENTRY.match(_paragraph_text(child))
        if match:
            number = int(match.group(1))
            if number in entries:
                raise RuntimeError(f"参考文献编号 [{number}] 重复，停止修改。")
            entries[number] = child
            found_first = True
    if not entries:
        raise RuntimeError("未找到任何 [数字] 参考文献条目，停止修改。")
    return entries


def _append_text_to_paragraph(body: ET._Element, heading_index: int,
                              marker: str, text: str) -> None:
    """把补充论述追加到指定正文段；找不到时停止，避免放错位置。"""
    for child in list(body)[:heading_index]:
        if child.tag != w("p") or marker not in _paragraph_text(child):
            continue
        runs = child.findall(w("r"))
        run = ET.SubElement(child, w("r"))
        if runs:
            source_rpr = runs[-1].find(w("rPr"))
            if source_rpr is not None:
                run.append(copy.deepcopy(source_rpr))
        value = ET.SubElement(run, w("t"))
        value.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        value.text = text
        return
    raise RuntimeError(f"未找到补充引文定位文字“{marker}”，停止修改。")


def _first_reference_order(body: ET._Element, heading_index: int,
                           valid_ids: set[int]) -> list[int]:
    order: list[int] = []
    seen: set[int] = set()
    for child in list(body)[:heading_index]:
        if child.tag != w("p"):
            continue
        for text_node in child.iter(w("t")):
            for match in REF_TOKEN.finditer(text_node.text or ""):
                numbers = _parse_reference_token(match.group(1), valid_ids)
                if numbers is None:
                    continue
                for number in numbers:
                    if number not in seen:
                        seen.add(number)
                        order.append(number)
    return order


def _renumber_citations(body: ET._Element, heading_index: int,
                        valid_ids: set[int], mapping: dict[int, int]) -> None:
    def replace(match: re.Match[str]) -> str:
        numbers = _parse_reference_token(match.group(1), valid_ids)
        if numbers is None:
            return match.group(0)
        return _format_reference_token([mapping[number] for number in numbers])

    for child in list(body)[:heading_index]:
        if child.tag != w("p"):
            continue
        for text_node in child.iter(w("t")):
            if text_node.text:
                text_node.text = REF_TOKEN.sub(replace, text_node.text)


def _set_reference_number(paragraph: ET._Element, new_number: int) -> None:
    text_nodes = list(paragraph.iter(w("t")))
    if not text_nodes:
        raise RuntimeError("参考文献条目不含可编辑文字，停止修改。")
    original = text_nodes[0].text or ""
    replaced, count = REF_ENTRY.subn(f"[{new_number}]", original, count=1)
    if count != 1:
        raise RuntimeError("无法更新参考文献条目编号，停止修改。")
    text_nodes[0].text = replaced


def _reorder_reference_list(body: ET._Element, heading_index: int,
                            entries: dict[int, ET._Element], order: list[int]) -> None:
    anchor = min(body.index(paragraph) for paragraph in entries.values())
    for paragraph in entries.values():
        body.remove(paragraph)
    for new_number, old_number in enumerate(order, start=1):
        paragraph = entries[old_number]
        _set_reference_number(paragraph, new_number)
        body.insert(anchor + new_number - 1, paragraph)


def _header_targets_for_non_cover_sections(document: ET._Element,
                                           rels_root: ET._Element) -> set[str]:
    rel_map = {
        relation.get("Id"): relation.get("Target")
        for relation in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship")
        if relation.get("Type", "").endswith("/header")
    }
    targets: set[str] = set()
    sections = document.xpath(".//w:sectPr", namespaces=NS)
    for section in sections[1:]:  # 首节是外部封面，绝不套用正文页眉格式。
        header = next((reference for reference in section.findall(w("headerReference"))
                       if reference.get(w("type")) == "default"), None)
        if header is None:
            continue
        target = rel_map.get(header.get(f"{{{R_NS}}}id"))
        if target and not target.startswith("../"):
            targets.add("word/" + target)
    return targets


def _add_header_bottom_border(header_xml: bytes) -> bytes:
    root = ET.fromstring(header_xml)
    target = next((paragraph for paragraph in root.findall(w("p"))
                   if _paragraph_text(paragraph)), None)
    if target is None:
        return header_xml
    props = target.find(w("pPr"))
    if props is None:
        props = ET.Element(w("pPr"))
        target.insert(0, props)
    for old in props.findall(w("pBdr")):
        props.remove(old)
    border_props = ET.Element(w("pBdr"))
    bottom = ET.SubElement(border_props, w("bottom"))
    bottom.set(w("val"), "single")
    bottom.set(w("sz"), "4")      # 0.5 pt：与截图中的细横线一致
    bottom.set(w("space"), "1")  # 与最新模板的页眉段落边框一致
    bottom.set(w("color"), "auto")
    children = list(props)
    before = next((index for index, child in enumerate(children)
                   if child.tag in {w("spacing"), w("ind"), w("jc")}), len(children))
    props.insert(before, border_props)
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def normalize(input_path: str, output_path: str, *, append_after: str | None,
              append_text: str | None, require_all: bool) -> tuple[Path, list[int]]:
    source = _path(input_path)
    if not source.is_file() or source.suffix.lower() != ".docx":
        raise FileNotFoundError(f"输入必须是存在的 DOCX：{source}")
    output = new_docx_path(output_path, source)
    if bool(append_after) != bool(append_text):
        raise ValueError("--append-after 与 --append-text 必须同时提供。")
    with zipfile.ZipFile(source, "r") as source_zip:
        parts = {info.filename: source_zip.read(info.filename) for info in source_zip.infolist()}
    document = ET.fromstring(parts["word/document.xml"])
    body = document.find(w("body"))
    if body is None:
        raise RuntimeError("DOCX 缺少正文 XML，停止修改。")
    heading_index = _find_reference_heading(body)
    entries = _reference_paragraphs(body, heading_index)
    valid_ids = set(entries)
    if append_after and append_text:
        _append_text_to_paragraph(body, heading_index, append_after, append_text)

    order = _first_reference_order(body, heading_index, valid_ids)
    missing = sorted(valid_ids.difference(order))
    if require_all and missing:
        raise RuntimeError(f"仍有未在正文引用的参考文献：{missing}；停止修改。")
    order.extend(number for number in sorted(valid_ids) if number not in order)
    mapping = {old_number: new_number for new_number, old_number in enumerate(order, start=1)}
    _renumber_citations(body, heading_index, valid_ids, mapping)
    _reorder_reference_list(body, heading_index, entries, order)

    rels_root = ET.fromstring(parts["word/_rels/document.xml.rels"])
    for target in _header_targets_for_non_cover_sections(document, rels_root):
        if target in parts:
            parts[target] = _add_header_bottom_border(parts[target])

    parts["word/document.xml"] = ET.tostring(
        document, xml_declaration=True, encoding="UTF-8", standalone=True)
    with stage_docx(output, source) as temporary:
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as target_zip:
            for name, data in parts.items():
                target_zip.writestr(name, data)
    return output, order


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="按首次引用顺序重排参考文献，并给非封面页眉添加细横线")
    parser.add_argument("--input", required=True, help="需要修复的 DOCX")
    parser.add_argument("-o", "--output", required=True, help="新的输出 DOCX，不能覆盖输入")
    parser.add_argument("--append-after", default=None,
                        help="在含此文字的正文段落末尾追加 --append-text")
    parser.add_argument("--append-text", default=None,
                        help="补充的相关研究文字；引用号使用输入稿的旧编号")
    parser.add_argument("--require-all", action="store_true",
                        help="要求每条参考文献均在正文中出现至少一次，否则停止")
    args = parser.parse_args(argv)
    output, order = normalize(args.input, args.output,
                              append_after=args.append_after,
                              append_text=args.append_text,
                              require_all=args.require_all)
    print("首次引用对应的旧编号顺序：" + ", ".join(str(number) for number in order))
    print(f"已输出：{output}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        raise SystemExit(1)
