# -*- coding: utf-8 -*-
"""用 Microsoft Word 将外部 `.doc` 封面合并到正文 DOCX 前面。

封面必须作为可编辑的 Word 内容插入，不能转成图片或 PDF。此脚本只写入新的
输出文件，不修改输入封面和正文；如果 Microsoft Word 不可用，会直接失败。
"""
from __future__ import annotations

import argparse
import gc
import os
import re
import sys
import tempfile
import time
import zipfile
from pathlib import Path
from shutil import copyfile

from correct_thesis_title_and_header import adjust_header_rule
from docx_output import new_docx_path, stage_docx


# Word 常量：避免要求用户另外安装 Office 类型库。
WD_SECTION_BREAK_NEXT_PAGE = 2
WD_HEADER_FOOTER_PRIMARY = 1
WD_FORMAT_DOCUMENT = 12  # wdFormatXMLDocument (.docx)
WD_PAGE_NUMBER_UPPER_ROMAN = 1
WD_PAGE_NUMBER_ARABIC = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_BORDER_BOTTOM = -3
WD_LINE_STYLE_SINGLE = 1
WD_LINE_WIDTH_050PT = 4
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


def _abs(path: str | os.PathLike[str]) -> Path:
    return Path(path).expanduser().resolve()


def _validate_inputs(cover: Path, body: Path) -> None:
    if not cover.is_file():
        raise FileNotFoundError(f"封面文件不存在：{cover}")
    if cover.suffix.lower() not in {".doc", ".docx"}:
        raise ValueError(f"封面必须是 .doc 或 .docx：{cover}")
    if not body.is_file():
        raise FileNotFoundError(f"正文文件不存在：{body}")
    if body.suffix.lower() != ".docx":
        raise ValueError(f"正文必须是 .docx：{body}")


def _unlink_header_footer(section) -> None:
    try:
        section.Headers(WD_HEADER_FOOTER_PRIMARY).LinkToPrevious = False
        section.Footers(WD_HEADER_FOOTER_PRIMARY).LinkToPrevious = False
    except Exception:
        # 不同 Word 版本对 HeaderFooter.LinkToPrevious 的 COM 暴露略有差异。
        pass


def _set_section_page_numbering(section, style: int, start: int | None,
                                restart: bool) -> None:
    """设置一个正文节的页码样式。"""
    _unlink_header_footer(section)
    footer = section.Footers(WD_HEADER_FOOTER_PRIMARY)
    page_numbers = footer.PageNumbers
    page_numbers.RestartNumberingAtSection = restart
    if start is not None:
        page_numbers.StartingNumber = start
    page_numbers.NumberStyle = style


def _set_section_header(section, text: str) -> None:
    """设置正文节的页眉，不触碰封面节。"""
    _unlink_header_footer(section)
    header = section.Headers(WD_HEADER_FOOTER_PRIMARY)
    header.Range.Text = text
    header_range = header.Range
    header_range.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER
    header_range.Font.NameFarEast = "宋体"
    header_range.Font.Name = "宋体"
    header_range.Font.Size = 10.5
    # 与毕业设计成稿一致：正文/前置页眉文字下方保留一条可打印的细横线。
    try:
        border = header_range.ParagraphFormat.Borders.Item(WD_BORDER_BOTTOM)
        border.LineStyle = WD_LINE_STYLE_SINGLE
        border.LineWidth = WD_LINE_WIDTH_050PT
    except Exception:
        # Word COM 版本存在差异；合并流程不会因此破坏封面，后续 OOXML 校验可补线。
        pass


def _front_header_text(body_doc) -> str:
    """从正文首节读取前置页眉，供合并后恢复使用。"""
    if body_doc.Sections.Count < 1:
        return ""
    return _clean_paragraph_text(body_doc.Sections.Item(1).Headers(
        WD_HEADER_FOOTER_PRIMARY).Range.Paragraphs.Item(1))


def _force_page_numbering_xml(path: Path) -> None:
    """在最终新文件中明确写入封面/前置/正文的页码格式。

    Word 的 ``HeaderFooter.PageNumbers`` 集合只管理其自己添加的页码对象；
    输入正文使用 PAGE 域时，集合设置不会稳定写回 ``w:pgNumType``。该函数
    仅修改新输出文件的 section properties，保留所有封面正文内容、关系和媒体。
    """
    sect_re = re.compile(r"<w:sectPr(?:\s[^>]*)?>.*?</w:sectPr>", re.DOTALL)
    pg_num_re = re.compile(r"<w:pgNumType\b[^>]*/>")
    pg_mar_re = re.compile(r"<w:pgMar\b[^>]*/>")

    def with_page_numbering(section_xml: str, fmt: str | None, start: int | None) -> str:
        section_xml = pg_num_re.sub("", section_xml)
        if fmt is None:
            return section_xml
        page_number_xml = f'<w:pgNumType w:fmt="{fmt}"'
        if start is not None:
            page_number_xml += f' w:start="{start}"'
        page_number_xml += "/>"
        margin = pg_mar_re.search(section_xml)
        if margin is None:
            raise RuntimeError("最终 DOCX 的分节缺少页边距，停止写入页码格式。")
        return section_xml[:margin.end()] + page_number_xml + section_xml[margin.end():]

    fd, temporary_name = tempfile.mkstemp(prefix="thesis-page-numbering-", suffix=".docx",
                                            dir=str(path.parent))
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        with zipfile.ZipFile(path, "r") as source_zip:
            xml = source_zip.read("word/document.xml").decode("utf-8")
            matches = list(sect_re.finditer(xml))
            if len(matches) < 2:
                raise RuntimeError("最终 DOCX 缺少封面与正文的分节，停止写入页码格式。")
            fragments: list[str] = []
            cursor = 0
            for index, match in enumerate(matches):
                fragments.append(xml[cursor:match.start()])
                if index == 0:
                    fragments.append(with_page_numbering(match.group(0), None, None))
                elif index == 1:
                    fragments.append(with_page_numbering(match.group(0), "upperRoman", 1))
                else:
                    fragments.append(with_page_numbering(
                        match.group(0), "decimal", 1 if index == 2 else None))
                cursor = match.end()
            fragments.append(xml[cursor:])
            patched_xml = "".join(fragments).encode("utf-8")
            with zipfile.ZipFile(temporary_path, "w", zipfile.ZIP_DEFLATED) as target_zip:
                for info in source_zip.infolist():
                    data = patched_xml if info.filename == "word/document.xml" else source_zip.read(info.filename)
                    target_zip.writestr(info, data)
        # source_zip 已关闭，Windows 才允许原子替换刚才由 Word 创建的输出文件。
        os.replace(temporary_path, path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def _clean_paragraph_text(paragraph) -> str:
    """取得 Word 段落的可见文字，排除段落/单元格结束标记。"""
    return str(paragraph.Range.Text).replace("\r", "").replace("\x07", "").strip()


def _section_index_at(doc, position: int) -> int | None:
    """返回包含指定正文位置的 Word 分节序号。"""
    for index in range(1, doc.Sections.Count + 1):
        section = doc.Sections.Item(index)
        if section.Range.Start <= position < section.Range.End:
            return index
    return None


def _body_heading_positions(doc) -> list[tuple[int, str]]:
    """找出正文各章及后置部分的标题位置。

    Pandoc 后处理稿通常只在“前置部分→正文”处分节；毕业设计模板要求
    每一章独立分节，以便显示各自的章标题页眉。这里仅识别可见的章节/后置
    标题，不触碰封面、摘要、英文摘要和目录。
    """
    chapter = re.compile(r"^第\s*\d+\s*章(?:\s|$)")
    trailing = {"结论", "致谢", "参考文献", "附录"}
    positions: list[tuple[int, str]] = []
    for index in range(1, doc.Paragraphs.Count + 1):
        paragraph = doc.Paragraphs.Item(index)
        text = _clean_paragraph_text(paragraph)
        normalized = re.sub(r"\s+", "", text)
        if chapter.match(text) or normalized in trailing:
            positions.append((paragraph.Range.Start, text))
    return positions


def _ensure_chapter_sections_and_headers(doc) -> None:
    """让正文每章独立成节，并写入对应的页眉。

    这个动作发生在封面合并后，但只从正文第一个章节起操作。封面始终保留
    自己的分节、页边距、页眉和页脚，绝不套用正文格式。
    """
    headings = _body_heading_positions(doc)
    if not headings:
        return

    # 第一个章标题应已由正文的“前置→正文”分节承载。其余标题若仍落在同一
    # 节，则从后向前插入下一页分节符，避免插入位置改变尚未处理的偏移量。
    first_position = headings[0][0]
    for position, _ in reversed(headings[1:]):
        section_index = _section_index_at(doc, position)
        first_section_index = _section_index_at(doc, first_position)
        if section_index is not None and section_index == first_section_index:
            insert_range = doc.Range(position, position)
            insert_range.InsertBreak(WD_SECTION_BREAK_NEXT_PAGE)

    # 重新扫描；若原正文已为每章单独分节，上一步不会改变结构。
    headings = _body_heading_positions(doc)
    for position, header_text in headings:
        section_index = _section_index_at(doc, position)
        if section_index is None or section_index <= 2:
            continue
        _set_section_header(doc.Sections.Item(section_index), header_text)


def _update_fields(doc) -> None:
    """更新页码和目录域；更新失败不影响封面原格式的保留。"""
    try:
        doc.Fields.Update()
    except Exception:
        pass
    try:
        for index in range(1, doc.TablesOfContents.Count + 1):
            doc.TablesOfContents.Item(index).Update()
    except Exception:
        pass


def _merge_with_word(cover_path: Path, body_path: Path, staged_path: Path) -> None:
    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        raise RuntimeError(
            "无法使用 Microsoft Word：当前 Python 环境没有 win32com。"
            "请在安装 Microsoft Word 的 Windows 环境中运行。"
        ) from exc

    # Word 可能复用该路径已经打开的文档。以独立副本打开，避免关闭用户的原稿。
    inputs_dir = staged_path.parent / "inputs"
    inputs_dir.mkdir()
    cover_copy = inputs_dir / f"cover{cover_path.suffix.lower()}"
    body_copy = inputs_dir / "body.docx"
    copyfile(cover_path, cover_copy)
    copyfile(body_path, body_copy)

    word = None
    previous_automation_security = None
    cover_doc = None
    body_doc = None
    end_range = None
    insert_range = None
    try:
        try:
            word = win32com.client.DispatchEx("Word.Application")
        except Exception as exc:
            raise RuntimeError(
                "无法启动 Microsoft Word。封面合并不会降级为图片或 PDF，请确认已安装并可启动 Word。"
            ) from exc
        previous_automation_security = word.AutomationSecurity
        word.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        print("  Word 已就绪", flush=True)

        body_doc = word.Documents.Open(
            str(body_copy), ReadOnly=True, AddToRecentFiles=False,
            ConfirmConversions=False, Visible=False)
        front_header_text = _front_header_text(body_doc)
        # 由 gen_skeleton.py 或同类生成器产出的正文已有“前置 + 每章”分节。
        # 此时重新扫描全文并插入分节既没有收益，又会让 Word 重排整篇文档。
        body_has_chapter_sections = body_doc.Sections.Count > 2
        body_doc.Close(SaveChanges=False)
        body_doc = None

        cover_doc = word.Documents.Open(
            str(cover_copy), ReadOnly=True, AddToRecentFiles=False,
            ConfirmConversions=False, Visible=False)
        print("  已打开外部封面", flush=True)
        # 在封面原有内容之后建立下一页分节关系，不改写源文件。
        end_range = cover_doc.Range(cover_doc.Content.End - 1, cover_doc.Content.End - 1)
        end_range.InsertBreak(WD_SECTION_BREAK_NEXT_PAGE)
        print("  已建立封面与正文分节", flush=True)

        insert_range = cover_doc.Range(cover_doc.Content.End - 1, cover_doc.Content.End - 1)
        # pywin32 对 InsertFile 的可选参数有版本差异；只传文件名最稳妥，
        # Word 默认会以可编辑内容插入，而不是作为链接或图片。
        insert_range.InsertFile(str(body_copy))
        print("  已插入正文内容", flush=True)

        if cover_doc.Sections.Count < 2:
            raise RuntimeError("Word 未建立封面与正文之间的下一页分节，已停止输出。")
        if not body_has_chapter_sections:
            _ensure_chapter_sections_and_headers(cover_doc)
        if front_header_text:
            _set_section_header(cover_doc.Sections.Item(2), front_header_text)
        # InsertFile 会保留正文的段落与页眉文件，但部分 Word 版本不会保留
        # w:pgNumType；这里按“封面 + 正文前置 + 正文主体”重新明确设置。
        _set_section_page_numbering(
            cover_doc.Sections.Item(2), WD_PAGE_NUMBER_UPPER_ROMAN, 1, True)
        for section_index in range(3, cover_doc.Sections.Count + 1):
            _set_section_page_numbering(
                cover_doc.Sections.Item(section_index),
                WD_PAGE_NUMBER_ARABIC, 1 if section_index == 3 else None,
                section_index == 3)
        _update_fields(cover_doc)
        print("  已设置正文罗马页码", flush=True)

        # 源封面仍以只读方式打开，Word 先保存到本次运行的临时文件。
        try:
            cover_doc.SaveAs2(str(staged_path), FileFormat=WD_FORMAT_DOCUMENT)
        except AttributeError:
            cover_doc.SaveAs(str(staged_path), FileFormat=WD_FORMAT_DOCUMENT)
    finally:
        # 先释放 Range 等子对象，避免 Word 在后台保持临时文档的锁。
        end_range = None
        insert_range = None
        if cover_doc is not None:
            try:
                cover_doc.Close(SaveChanges=False)
            except Exception:
                pass
            cover_doc = None
        if body_doc is not None:
            try:
                body_doc.Close(SaveChanges=False)
            except Exception:
                pass
            body_doc = None
        if word is not None:
            if previous_automation_security is not None:
                try:
                    word.AutomationSecurity = previous_automation_security
                except Exception:
                    pass
            # DispatchEx 可能复用用户已打开的 Word，只关闭上面的临时文档。
            word = None
        # 让 pywin32 的临时 COM 代理尽快释放文件句柄。
        gc.collect()


def _finish_staged_docx(staged_path: Path) -> None:
    # 关闭文档后 Word 偶尔还会短暂锁定文件。等待系统释放文件句柄。
    for attempt in range(30):
        try:
            _force_page_numbering_xml(staged_path)
            adjust_header_rule(staged_path)
            return
        except PermissionError as exc:
            if attempt == 29:
                raise RuntimeError("无法完成合并：Word 未释放临时文件。请关闭相关文档后重试。") from exc
            time.sleep(0.2)


def merge_cover(cover: str | os.PathLike[str], body: str | os.PathLike[str],
                output: str | os.PathLike[str]) -> Path:
    """保留封面和正文为可编辑的 Word 内容，保存成一个新的 DOCX。"""
    cover_path = _abs(cover)
    body_path = _abs(body)
    _validate_inputs(cover_path, body_path)
    output_path = new_docx_path(output, cover_path, body_path)
    with stage_docx(output_path, cover_path, body_path) as staged_path:
        _merge_with_word(cover_path, body_path, staged_path)
        _finish_staged_docx(staged_path)
    print("  已保存最终 DOCX", flush=True)
    return output_path


def main(argv=None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except AttributeError:
        pass
    parser = argparse.ArgumentParser(
        description="用 Microsoft Word 将外部可编辑 .doc 封面合并到正文 DOCX 前面")
    parser.add_argument("--cover", required=True, help="外部封面 .doc/.docx 路径")
    parser.add_argument("--body", required=True, help="已完成正文排版的 .docx 路径")
    parser.add_argument("-o", "--output", required=True, help="新的最终 .docx 路径，不覆盖输入")
    args = parser.parse_args(argv)
    try:
        result = merge_cover(args.cover, args.body, args.output)
    except Exception as exc:
        print(f"封面合并失败：{exc}", file=sys.stderr)
        return 1
    print(f"OK -> {result}")
    print("封面来源：外部 Word 文档；正文首节页码：大写罗马数字 I 起始")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
