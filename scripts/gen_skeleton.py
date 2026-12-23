# -*- coding: utf-8 -*-
"""
gen_skeleton.py —— 生成毕业设计论文【正文空白合规骨架】 docx。

依据学校 Word 模板 assets/毕业设计论文格式模版.docx 的实测规范：
  - A4，页边距 上2.5/下2.0/左3.0/右2.0 cm
  - 不自行生成封面；可在正文生成后用 --cover 合并外部 Word 封面
  - 中文题目页 → 中英文摘要+关键词 → 目录（均为罗马数字；目录独立分节）
  - 正文各章：每章独立节(section)，页眉=该章标题，阿拉伯数字连续编码
  - 结论/致谢/参考文献/附录：各自独立节，页眉为对应标题
  - 摘要页眉为“集美大学诚毅学院毕业设计  姓名：论文题目”；目录页眉为“目 录”
  - 章标题 黑体四号居中；节 宋体四号加粗左起；小节 黑体小四左起
  - 正文 宋体小四、1.5倍、首行缩进2字符、两端对齐
  - 参考文献 宋体五号、悬挂缩进

从 Skill 根目录运行：
  python scripts/gen_skeleton.py -o 论文骨架.docx --name 张三 --name-pinyin "Zhang San" \
      --student-id 209941063099 --title "毕业论文排版示例" \
      --english-title "A Thesis Formatting Example" --major 通信工程 \
      --major-en "Communication Engineering" --class-name 通信2392 --year 2027 \
      --mentor 李四 --mentor-title 讲师 --chapters 5

如需封面，先完成正文排版，再从本 Skill 目录执行：
  python scripts/merge_cover.py --cover "assets/毕业论文封面.docx" --body 正文.docx --output 最终稿.docx
依赖：python-docx
"""
import argparse
import sys
import io
import copy
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn

from docx_output import new_docx_path, stage_docx
from docx.oxml import OxmlElement

CN = "宋体"
EN = "Times New Roman"
HEI = "黑体"

SZ_3 = 32   # 三号 16pt
SZ_4 = 28   # 四号 14pt
SZ_XIAOSI = 24  # 小四 12pt
SZ_5 = 21   # 五号 10.5pt

FRONT_HEADER_PREFIX = "集美大学诚毅学院毕业设计"


def _save_body(doc, output, cover=None):
    """保存正文；若提供封面，保存临时正文后交给 Word 合并入口。"""
    if not cover:
        with stage_docx(output) as staged:
            doc.save(str(staged))
        return
    from merge_cover import merge_cover

    destination = new_docx_path(output, cover)
    with TemporaryDirectory(prefix="thesis-body-") as directory:
        temp_body = Path(directory) / "body.docx"
        doc.save(str(temp_body))
        merge_cover(cover, temp_body, destination)


# ---------------------------------------------------------------------------
# 底层 XML 助手
# ---------------------------------------------------------------------------
def _set_run_font(run, cn_font, en_font, sz, bold=None):
    r = run._element
    rPr = r.get_or_add_rPr()
    for f in rPr.findall(qn('w:rFonts')):
        rPr.remove(f)
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), en_font); rf.set(qn('w:hAnsi'), en_font)
    rf.set(qn('w:eastAsia'), cn_font); rf.set(qn('w:cs'), en_font)
    idx = 0
    for i, c in enumerate(rPr):
        if c.tag == qn('w:rStyle'):
            idx = i + 1; break
    rPr.insert(idx, rf)
    for tag in ('w:sz', 'w:szCs', 'w:b', 'w:bCs', 'w:color'):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    for v in ('w:sz', 'w:szCs'):
        e = OxmlElement(v); e.set(qn('w:val'), str(sz)); rPr.append(e)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '000000'); rPr.append(col)
    if bold:
        rPr.append(OxmlElement('w:b'))
        rPr.append(OxmlElement('w:bCs'))


def add_para(doc, text="", cn_font=CN, en_font=EN, sz=SZ_XIAOSI, bold=None,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5, first_line_dxa=None,
             space_before=None, space_after=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.line_spacing = line
    if first_line_dxa is not None:
        p.paragraph_format.first_line_indent = Pt(first_line_dxa / 20.0)
    if space_before is not None:
        p.paragraph_format.space_before = Pt(space_before / 20.0)
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after / 20.0)
    if text:
        run = p.add_run(text)
        _set_run_font(run, cn_font, en_font, sz, bold)
    return p


def fmt_chapter(doc, n, title="（请替换为章标题）"):
    return add_para(doc, f"第{n}章 {title}", HEI, HEI, SZ_4, bold=False,
                    align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
                    first_line_dxa=0, space_before=360, space_after=360)


def fmt_section(doc, num, title="（请替换）"):
    return add_para(doc, f"{num} {title}", CN, EN, SZ_4, bold=True,
                    align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5,
                    first_line_dxa=0, space_before=0, space_after=0)


def fmt_subsection(doc, num, title="（请替换）"):
    return add_para(doc, f"{num} {title}", HEI, HEI, SZ_XIAOSI, bold=False,
                    align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5,
                    first_line_dxa=0, space_before=0, space_after=0)


# ---------------------------------------------------------------------------
# 旧版封面 helper（仅保留导入兼容；build() 不调用）
# ---------------------------------------------------------------------------
# 论文封面现在只允许通过 merge_cover.py 合并外部 Word 文件。
def _set_cell_border(cell, position="bottom", sz=6, color="000000"):
    """给单元格指定边加单线边框（默认底部，模拟下划线）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)
    edge = OxmlElement(f'w:{position}')
    edge.set(qn('w:val'), 'single')
    edge.set(qn('w:sz'), str(sz))
    edge.set(qn('w:space'), '0')
    edge.set(qn('w:color'), color)
    tcBorders.append(edge)


def _fmt_cover_cell(cell, text, sz=SZ_3, bold=False, underline=False):
    """格式化封面表格单元格：居中、指定字体、可选底部下划线。"""
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    _set_run_font(run, CN, EN, sz, bold=bold)
    if underline:
        _set_cell_border(cell, position="bottom", sz=6, color="000000")
    # 垂直居中
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = OxmlElement('w:vAlign')
    vAlign.set(qn('w:val'), 'center')
    tcPr.append(vAlign)


def add_cover_info_table(doc, args):
    """
    生成官方封面风格的信息栏：
      院 系 | 值      专 业 | 值
      年 级 | 值      班 级 | 值
      姓 名 | 值      学 号 | 值
      指导教师 | 值   职 称 | 值
    - 表格本身无格线（去掉默认全边框），只保留值单元格底部下划线（填空横线）。
    """
    rows = [
        ["院　　系", args.dept, "专　　业", args.major],
        ["年　　级", args.grade, "班　　级", args.class_name],
        ["姓　　名", args.name, "学　　号", args.student_id],
        ["指导教师", args.mentor, "职　　称", args.mentor_title],
    ]
    table = doc.add_table(rows=len(rows), cols=4)
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # 列宽：标签列 2.2cm，值列 5.0cm
    widths = [Cm(2.2), Cm(5.0), Cm(2.2), Cm(5.0)]
    for i, w in enumerate(widths):
        table.columns[i].width = w

    # 关键：显式清空表级边框，避免 Word 默认渲染出全格线网格
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'none')
        e.set(qn('w:sz'), '0')
        e.set(qn('w:space'), '0')
        e.set(qn('w:color'), 'auto')
        tblBorders.append(e)
    tblPr.append(tblBorders)

    for row, cells in zip(table.rows, rows):
        for j, txt in enumerate(cells):
            cell = row.cells[j]
            is_value = (j % 2 == 1)
            _fmt_cover_cell(cell, txt, sz=SZ_3, bold=False, underline=is_value)
    return table


# ---------------------------------------------------------------------------
# 节 / 页眉 / 页脚 / 页码
# ---------------------------------------------------------------------------
def set_pgNumType(section, fmt, start=None):
    sectPr = section._sectPr
    el = sectPr.find(qn('w:pgNumType'))
    if el is None:
        el = OxmlElement('w:pgNumType')
        sectPr.append(el)
    el.set(qn('w:fmt'), fmt)
    if start is not None:
        el.set(qn('w:start'), str(start))
    else:
        # 连续编码：add_section 会复制上一节的 pgNumType，必须显式删除继承来的
        # w:start，否则每节都会从 1 重新编号
        if qn('w:start') in el.attrib:
            del el.attrib[qn('w:start')]


def build_centered_para(parent_element, text, sz=SZ_5, cn_font=CN, bold=False):
    """在 parent(<w:hdr>/<w:ftr>) 内追加一个居中段落元素。"""
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    # 毕业设计成稿的页眉文字下方需有可打印的细横线，并按模板留出 1 pt 间距；该函数仅用于页眉。
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '1'); bottom.set(qn('w:color'), 'auto')
    pBdr.append(bottom); pPr.append(pBdr)
    sp = OxmlElement('w:spacing'); sp.set(qn('w:line'), '240'); sp.set(qn('w:lineRule'), 'auto'); pPr.append(sp)
    jc = OxmlElement('w:jc'); jc.set(qn('w:val'), 'center'); pPr.append(jc)
    p.append(pPr)
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts'); rf.set(qn('w:ascii'), cn_font); rf.set(qn('w:hAnsi'), cn_font)
    rf.set(qn('w:eastAsia'), cn_font); rPr.append(rf)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '000000'); rPr.append(col)
    sz_el = OxmlElement('w:sz'); sz_el.set(qn('w:val'), str(sz)); rPr.append(sz_el)
    szc = OxmlElement('w:szCs'); szc.set(qn('w:val'), str(sz)); rPr.append(szc)
    if bold:
        rPr.append(OxmlElement('w:b'))
    r.append(rPr)
    t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = text; r.append(t)
    p.append(r)
    parent_element.append(p)


def set_header_text(section, text):
    section.header.is_linked_to_previous = False
    ftr_el = section.header._element
    for child in list(ftr_el):
        if child.tag == qn('w:p'):
            ftr_el.remove(child)
    build_centered_para(ftr_el, text, sz=SZ_5, cn_font=CN, bold=False)


def set_footer_page(section, show=True):
    section.footer.is_linked_to_previous = False
    ftr_el = section.footer._element
    for child in list(ftr_el):
        if child.tag == qn('w:p'):
            ftr_el.remove(child)
    if not show:
        return
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    sp = OxmlElement('w:spacing'); sp.set(qn('w:line'), '240'); sp.set(qn('w:lineRule'), 'auto'); pPr.append(sp)
    jc = OxmlElement('w:jc'); jc.set(qn('w:val'), 'center'); pPr.append(jc)
    p.append(pPr)
    rPr = OxmlElement('w:rPr')
    rf = OxmlElement('w:rFonts'); rf.set(qn('w:ascii'), CN); rf.set(qn('w:hAnsi'), CN); rf.set(qn('w:eastAsia'), CN); rPr.append(rf)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '000000'); rPr.append(col)
    sz = OxmlElement('w:sz'); sz.set(qn('w:val'), '18'); rPr.append(sz)
    szc = OxmlElement('w:szCs'); szc.set(qn('w:val'), '18'); rPr.append(szc)
    # begin
    r = OxmlElement('w:r'); r.append(copy.deepcopy(rPr))
    fc = OxmlElement('w:fldChar'); fc.set(qn('w:fldCharType'), 'begin'); r.append(fc)
    p.append(r)
    # instrText
    r2 = OxmlElement('w:r'); r2.append(copy.deepcopy(rPr))
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = ' PAGE '; r2.append(it)
    p.append(r2)
    # end
    r3 = OxmlElement('w:r'); r3.append(copy.deepcopy(rPr))
    fc2 = OxmlElement('w:fldChar'); fc2.set(qn('w:fldCharType'), 'end'); r3.append(fc2)
    p.append(r3)
    ftr_el.append(p)


def new_body_section(doc, header_text, fmt, start=None, with_footer=True):
    """在文档末尾插入新的一节（新页），配置页眉/页脚/页码。返回该 section。"""
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    set_header_text(section, header_text)
    set_footer_page(section, show=with_footer)
    set_pgNumType(section, fmt, start)
    return section


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def build(args):
    doc = Document()

    # 全局字体默认
    style = doc.styles['Normal']
    style.font.name = EN
    style.element.rPr.rFonts.set(qn('w:eastAsia'), CN)

    # 页面：第一节为正文前置部分；封面由 merge_cover.py 在正文完成后插入
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0); sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(2.5); sec0.bottom_margin = Cm(2.0)
    sec0.left_margin = Cm(3.0); sec0.right_margin = Cm(2.0)

    set_header_text(sec0, f"{FRONT_HEADER_PREFIX}  {args.name}：{args.title}")
    set_footer_page(sec0, show=True)
    set_pgNumType(sec0, "upperRoman", start=1)

    # ---------- 正文前置题目页：不含封面 ----------
    add_para(doc, args.title or "（论文题目）", HEI, HEI, SZ_3, bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_before=360, space_after=240)
    add_para(doc, args.dept, CN, EN, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_after=120)
    add_para(doc, f"{args.major}  {args.class_name}  {args.name}  {args.student_id}",
             CN, EN, SZ_4, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
             line=1.5, first_line_dxa=0, space_after=360)

    # 中文摘要
    add_para(doc, "摘要", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0, space_after=0)
    add_para(doc, "（在此撰写中文摘要，约300字，概述研究目的、方法、主要结果与结论。）",
             CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)
    add_para(doc, "关键词", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0, space_before=120, space_after=0)
    add_para(doc, "（关键词1；关键词2；关键词3；关键词4；关键词5）",
             CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)

    # 英文摘要：单独起页，避免中英文摘要挤在同一页。
    page_break = doc.add_paragraph()
    br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
    page_break.add_run()._element.append(br)
    english_title = args.english_title or args.title
    add_para(doc, english_title, EN, EN, SZ_4, bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_before=240, space_after=240)
    add_para(doc, args.name_pinyin, EN, EN, SZ_XIAOSI, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0)
    add_para(doc, ", ".join(filter(None, (args.student_id, args.major_en, args.year))), EN, EN, SZ_XIAOSI,
             bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0)
    add_para(doc, args.school_en, EN, EN, SZ_XIAOSI,
             bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_after=720)
    add_para(doc, "Abstract", EN, EN, SZ_4, bold=True,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0, space_before=240, space_after=0)
    add_para(doc, "(Write the English abstract here, corresponding to the Chinese one above.)",
             EN, EN, SZ_5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)
    add_para(doc, "Key words", EN, EN, SZ_4, bold=True,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0, space_before=120, space_after=0)
    add_para(doc, "(keyword1; keyword2; keyword3; keyword4; keyword5)",
             EN, EN, SZ_5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)

    # 目录是单独的下一页分节：页眉必须是“目 录”，页码仍接续罗马数字。
    # 不能只放分页符，否则目录会继承摘要的通用页眉。
    toc_sec = new_body_section(doc, "目 录", fmt="upperRoman", start=None, with_footer=True)
    add_para(doc, "目 录", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_before=360, space_after=360)
    add_para(doc, "（本页为目录占位。在 Word 中用『引用→目录』自动生成；在 WPS 中请右键『更新域』或手动填写页码。下方为示例行，可删除后由工具生成。）",
             CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
             line=1.5, first_line_dxa=0)

    # ---------- 正文各章（每章独立节，阿拉伯连续编码） ----------
    for n in range(1, args.chapters + 1):
        if n == 1:
            # 第一个正文节接在前置节之后，阿拉伯从 1 开始
            body_sec = new_body_section(doc, f"第{n}章 （请替换章标题）",
                                        fmt="decimal", start=1, with_footer=True)
        else:
            # 后续章：不重设 start（连续编码），不写 pgNumType
            body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
            set_header_text(body_sec, f"第{n}章 （请替换章标题）")
            set_footer_page(body_sec, show=True)
            set_pgNumType(body_sec, "decimal")  # 不传 start → 连续
        fmt_chapter(doc, n)
        fmt_section(doc, f"{n}.1", "（请替换节标题）")
        fmt_subsection(doc, f"{n}.1.1", "（请替换小节标题）")
        add_para(doc, "（本节正文内容。宋体小四、1.5倍行距、首行缩进2字符、两端对齐。）",
                 CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                 line=1.5, first_line_dxa=480)

    # ---------- 后置：结论 / 致谢 / 参考文献 / 附录 ----------
    for title in ["结 论", "致 谢", "参考文献", "附 录"]:
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        set_header_text(sec, title)
        set_footer_page(sec, show=True)
        set_pgNumType(sec, "decimal")
        add_para(doc, title, HEI, HEI, SZ_4, bold=False,
                 align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
                 space_before=360, space_after=360)
        if title == "参考文献":
            for i in range(1, 4):
                add_para(doc, f"[{i}] （作者. 题名[文献类型]. 刊名/出版地, 年份.）",
                         CN, EN, SZ_5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line=1.5, first_line_dxa=-357)
        else:
            add_para(doc, "（本节内容请在此撰写。）", CN, EN, SZ_XIAOSI, bold=False,
                     align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5, first_line_dxa=480)

    return doc


def main(argv=None):
    p = argparse.ArgumentParser(description="生成集美大学诚毅学院毕业设计论文正文空白合规骨架")
    p.add_argument("-o", "--output", default="论文骨架.docx")
    p.add_argument("--name", default="（姓名）")
    p.add_argument("--student-id", default="（学号）")
    p.add_argument("--title", default="（论文题目）")
    p.add_argument("--english-title", default="", help="英文论文题目；省略时先用中文题目占位")
    p.add_argument("--major", default="电子信息工程")
    p.add_argument("--major-en", default="Electronic Information Engineering")
    p.add_argument("--class-name", default="（班级）")
    p.add_argument("--name-pinyin", default="(Name Pinyin)")
    p.add_argument("--year", default="", help="届别年份，例如 2027")
    p.add_argument("--school-en", default="Information Engineering School, Chengyi College, Jimei University")
    p.add_argument("--mentor", default="（指导教师）")
    p.add_argument("--mentor-title", default="（职称）")
    p.add_argument("--dept", default="信息工程系")
    p.add_argument("--grade", default="", help="年级，按个人信息填写")
    p.add_argument("--logo", default=None,
                   help="兼容旧调用；正文生成不再读取 Logo，也不会自行生成封面")
    p.add_argument("--cover", default=None,
                   help="外部封面 .doc/.docx；正文生成后用 Microsoft Word 合并到最前面")
    p.add_argument("--chapters", type=int, default=5)
    args = p.parse_args(argv)

    try:
        destination = new_docx_path(args.output, args.cover)
        doc = build(args)
        _save_body(doc, destination, args.cover)
    except (FileExistsError, ValueError) as exc:
        p.error(str(exc))
    print("OK ->", args.output)
    print(f"章节数={args.chapters} | 输出=正文排版稿" + ("+外部 Word 封面" if args.cover else "（未合并封面）") +
          " | 前置页码=罗马 | 正文每章独立节+阿拉伯连续页码")


if __name__ == '__main__':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()
