# -*- coding: utf-8 -*-
"""
format_docx.py —— 对【正文 DOCX】套用毕业设计论文排版规范（标题感知版）。

本脚本只处理正文输入。封面必须在本脚本完成后，通过 merge_cover.py 使用
Microsoft Word 插入；不要把已合并封面的最终稿再次送入本脚本。

与旧版的区别：旧版对所有段落无差别套用「宋体/小四/1.5倍」，会把黑体章标题
错误地改成宋体。本版按段落"角色"分类套用规范，不会破坏标题：

  角色            判定方式                                  字体/字号/对齐
  ──────────────  ──────────────────────────────────────  ─────────────────────
  章标题          样式 Heading1 / 文本以"第N章"开头          黑体 四号 居中
  节标题          样式 Heading2 / 文本以"N.N "开头          宋体 四号 加粗 左对齐
  小节标题        样式 Heading3 / 文本以"N.N.N "开头        黑体 小四 左对齐
  图题            文本以"图N"开头                           宋体 小四 居中 单倍行距
  表题            文本以"表N"开头                           宋体 小四 居中 1.5倍行距
  参考文献条目    文本以"[数字]"开头                         宋体 五号 两端对齐 悬挂缩进
  前置标题        文本恰为 结论/致谢/参考文献/目录/Abstract… 黑体 四号 居中
  摘要/关键词(合并段) 以"摘要"/"关键词"开头(带内容)          宋体 小四 两端对齐 首行不缩进
  正文(默认)                                               宋体 小四 两端对齐 1.5倍 首行缩进2字符

另套用：A4 纸张、页边距(上2.5/下2.0/左3.0/右2.0cm)、文字黑色、
中文宋体/英文数字 Times New Roman、最新模板 0.5 pt 全网格表。

从 Skill 根目录运行：
  python scripts/format_docx.py input.docx                # 输出 input-排版.docx
  python scripts/format_docx.py input.docx -o out.docx     # 输出到新文件
  python scripts/format_docx.py input.docx --preserve-table-borders # 保留原表格边框

依赖：python-docx
"""
import argparse
import sys
import io
from pathlib import Path

from docx import Document
from docx.shared import Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from docx_output import new_docx_path, stage_docx

CN = "宋体"
EN = "Times New Roman"
HEI = "黑体"

# 字号（半磅，sz 值）
SZ_4HAO = 32   # 三号  16pt
SZ_4 = 28      # 四号  14pt
SZ_XIAOSI = 24 # 小四  12pt
SZ_5 = 21      # 五号  10.5pt

FIRST_LINE_BODY = 480       # 首行缩进 2 字符 ≈ 0.847cm
HANGING_REF = -357          # 参考文献悬挂缩进 ≈ 0.63cm


# ----------------------------------------------------------------------------
# run 级字体工具
# ----------------------------------------------------------------------------
def _set_run_fonts(run, cn_font, en_font, sz, bold=None):
    """给单个 run 设 rFonts + 字号 + 黑体色；bold 为 True/False/None(不动)。"""
    r = run._element
    rPr = r.get_or_add_rPr()
    for f in rPr.findall(qn('w:rFonts')):
        rPr.remove(f)
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), en_font)
    rf.set(qn('w:hAnsi'), en_font)
    rf.set(qn('w:eastAsia'), cn_font)
    rf.set(qn('w:cs'), en_font)
    # rFonts 必须位于 rStyle 之后
    idx = 0
    for i, c in enumerate(rPr):
        if c.tag == qn('w:rStyle'):
            idx = i + 1
            break
    rPr.insert(idx, rf)
    # 清除旧字号/bold/颜色后重写
    for tag in ('w:sz', 'w:szCs', 'w:b', 'w:bCs', 'w:color', 'w:i', 'w:iCs'):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    OxmlElement  # noqa
    ET_sz = OxmlElement('w:sz'); ET_sz.set(qn('w:val'), str(sz)); rPr.append(ET_sz)
    ET_szc = OxmlElement('w:szCs'); ET_szc.set(qn('w:val'), str(sz)); rPr.append(ET_szc)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '000000'); rPr.append(col)
    if bold is True:
        b = OxmlElement('w:b'); rPr.append(b)
        bcs = OxmlElement('w:bCs'); rPr.append(bcs)
    elif bold is False:
        pass  # 明确不加粗


def _set_docdefaults(doc):
    styles_el = doc.styles.element
    dd = styles_el.find(qn('w:docDefaults'))
    if dd is None:
        dd = OxmlElement('w:docDefaults')
        styles_el.insert(0, dd)
    rpr_def = dd.find(qn('w:rPrDefault'))
    if rpr_def is None:
        rpr_def = OxmlElement('w:rPrDefault')
        dd.append(rpr_def)
    rpr = rpr_def.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        rpr_def.append(rpr)
    for f in rpr.findall(qn('w:rFonts')):
        rpr.remove(f)
    rf = OxmlElement('w:rFonts')
    rf.set(qn('w:ascii'), EN); rf.set(qn('w:hAnsi'), EN)
    rf.set(qn('w:eastAsia'), CN); rf.set(qn('w:cs'), EN)
    rpr.insert(0, rf)
    for c in rpr.findall(qn('w:color')):
        rpr.remove(c)
    col = OxmlElement('w:color'); col.set(qn('w:val'), '000000'); rpr.append(col)


# ----------------------------------------------------------------------------
# 段落级工具
# ----------------------------------------------------------------------------
def _set_ind(para, first_line_dxa):
    """设置首行缩进(firstLine, 可负=悬挂)。传 None 则清除缩进。"""
    pPr = para._p.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = OxmlElement('w:ind')
        pPr.append(ind)
    if first_line_dxa is None:
        pPr.remove(ind)
        return
    ind.set(qn('w:firstLine'), str(first_line_dxa))


def _set_align(para, align):
    para.paragraph_format.alignment = align


def _set_line(para, multiple):
    para.paragraph_format.line_spacing = multiple


def _set_space(para, before=None, after=None):
    pf = para.paragraph_format
    if before is not None:
        pf.space_before = Pt_from_dxa(before)
    if after is not None:
        pf.space_after = Pt_from_dxa(after)


def Pt_from_dxa(dxa):
    # 1pt = 20 DXA
    from docx.shared import Pt
    return Pt(dxa / 20.0)


def _runs_fonts(para, cn_font, en_font, sz, bold=None):
    for run in para.runs:
        _set_run_fonts(run, cn_font, en_font, sz, bold)


def _reject_merged_cover(doc):
    """防止正文格式化脚本误改已经合并的外部封面。"""
    if len(doc.sections) < 2:
        return
    first_header = "".join(p.text for p in doc.sections[0].header.paragraphs).strip()
    first_footer = "".join(p.text for p in doc.sections[0].footer.paragraphs).strip()
    second_header = "".join(p.text for p in doc.sections[1].header.paragraphs).strip()
    if not first_header and not first_footer and second_header:
        raise ValueError(
            "检测到外部封面已合并：format_docx.py 只处理正文，"
            "请先对正文 DOCX 排版，再用 merge_cover.py 合并封面。"
        )


# ----------------------------------------------------------------------------
# 角色判定
# ----------------------------------------------------------------------------
import re

RE_CHAPTER = re.compile(r'^第[一二三四五六七八九十百零\d]+章')
RE_SECTION = re.compile(r'^\d+\.\d+(?!\.)\s')          # 1.1 空格
RE_SUBSECTION = re.compile(r'^\d+\.\d+\.\d+\s')         # 1.1.1 空格
RE_FIG = re.compile(r'^图\s*\d')
RE_TAB = re.compile(r'^表\s*\d')
RE_REF = re.compile(r'^\[\d+\]')
RE_ABSTRACT_LABEL = re.compile(r'^(摘要|关键字|关键词)')

# 前置独立标题（去掉内部空格后匹配，兼容"结 论"/"致 谢"等带空格写法）
NORM_TITLES = {'结论', '致谢', '参考文献', '目录', '附录',
               'Abstract', 'Key words'}


def classify(para):
    """返回 (role, style_name)。style_name 用于需要设置标题样式时参考。"""
    text = para.text.strip()
    style_name = para.style.name if para.style else ''

    # 1) 已有 Word 标题样式优先
    if style_name in ('Heading 1', '标题 1'):
        return 'chapter', style_name
    if style_name in ('Heading 2', '标题 2'):
        return 'section', style_name
    if style_name in ('Heading 3', '标题 3'):
        return 'subsection', style_name

    if not text:
        return 'empty', style_name

    # 2) 文本模式
    if RE_CHAPTER.match(text):
        return 'chapter', style_name
    if RE_SUBSECTION.match(text):
        return 'subsection', style_name
    if RE_SECTION.match(text):
        return 'section', style_name
    if RE_FIG.match(text):
        return 'figure_caption', style_name
    if RE_TAB.match(text):
        return 'table_caption', style_name
    if RE_REF.match(text):
        return 'reference', style_name
    norm = re.sub(r'\s+', '', text)
    if norm in NORM_TITLES:
        return 'front_title', style_name
    if RE_ABSTRACT_LABEL.match(text):
        # 摘要/关键词：若只是标签本身(stripped 长度<=3)当独立标题；带内容则合并段
        if len(text) <= 3:
            return 'front_title', style_name
        return 'abstract_label', style_name
    return 'body', style_name


def apply_role(para, role):
    if role == 'chapter':
        _runs_fonts(para, HEI, HEI, SZ_4, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.CENTER)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=360, after=360)
    elif role == 'section':
        _runs_fonts(para, CN, EN, SZ_4, bold=True)
        _set_align(para, WD_ALIGN_PARAGRAPH.LEFT)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=0, after=0)
    elif role == 'subsection':
        _runs_fonts(para, HEI, HEI, SZ_XIAOSI, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.LEFT)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=0, after=0)
    elif role == 'figure_caption':
        _runs_fonts(para, CN, EN, SZ_XIAOSI, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.CENTER)
        _set_line(para, 1.0)
        _set_ind(para, 0)
        _set_space(para, before=0, after=0)
    elif role == 'table_caption':
        _runs_fonts(para, CN, EN, SZ_XIAOSI, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.CENTER)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=0, after=0)
    elif role == 'reference':
        _runs_fonts(para, CN, EN, SZ_5, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.JUSTIFY)
        _set_line(para, 1.5)
        _set_ind(para, HANGING_REF)
        _set_space(para, before=0, after=0)
    elif role == 'front_title':
        _runs_fonts(para, HEI, HEI, SZ_4, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.CENTER)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=360, after=360)
    elif role == 'abstract_label':
        # 合并段：把开头 label（摘要/关键词/关键字）拆为黑体四号加粗，
        # 其余内容保持宋体小四；首行不缩进、两端对齐、1.5倍行距。
        full = para.text
        m = re.match(r'^(摘要|关键字|关键词)([\s：:]?)', full)
        label = m.group(1) if m else full[:2]
        sep = m.group(2) if m else ''
        rest = full[len(label) + len(sep):]
        # 清除旧 runs 后重建
        for r in list(para.runs):
            r._element.getparent().remove(r._element)
        rl = para.add_run(label + sep)
        _set_run_fonts(rl, HEI, HEI, SZ_4, bold=True)
        if rest:
            rc = para.add_run(rest)
            _set_run_fonts(rc, CN, EN, SZ_XIAOSI, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.JUSTIFY)
        _set_line(para, 1.5)
        _set_ind(para, 0)
        _set_space(para, before=0, after=0)
    else:  # body
        _runs_fonts(para, CN, EN, SZ_XIAOSI, bold=False)
        _set_align(para, WD_ALIGN_PARAGRAPH.JUSTIFY)
        _set_line(para, 1.5)
        _set_ind(para, FIRST_LINE_BODY)
        _set_space(para, before=0, after=0)


# ----------------------------------------------------------------------------
# 最新模板网格表
# ----------------------------------------------------------------------------
def _template_grid_table(table):
    """按最新模板设置 0.5 pt 全网格边框，并清理冲突的单元格边框。"""
    tbl = table._tbl
    tblPr = tbl.tblPr
    for old in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(old)
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        item = OxmlElement('w:' + edge)
        item.set(qn('w:val'), 'single')
        item.set(qn('w:sz'), '4')
        item.set(qn('w:space'), '0')
        item.set(qn('w:color'), '000000')
        borders.append(item)
    tblPr.append(borders)
    jc = tblPr.find(qn('w:jc'))
    if jc is None:
        jc = OxmlElement('w:jc')
        tblPr.append(jc)
    jc.set(qn('w:val'), 'center')
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(qn('w:tcBorders')):
                tcPr.remove(old)


# ----------------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------------
def format_docx(src, dst=None, format_tables=True):
    source = Path(src).expanduser()
    dst = new_docx_path(dst or source.with_name(f"{source.stem}-排版.docx"), source)
    doc = Document(str(source))
    _reject_merged_cover(doc)
    _set_docdefaults(doc)

    # 页面 A4 + 页边距
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.0)

    stats = {}
    for para in doc.paragraphs:
        role, _ = classify(para)
        apply_role(para, role)
        stats[role] = stats.get(role, 0) + 1

    if format_tables:
        for table in doc.tables:
            _template_grid_table(table)
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _runs_fonts(p, CN, EN, SZ_5, bold=False)
                        _set_line(p, 1.2)
                        _set_ind(p, 0)

    with stage_docx(dst, source) as staged:
        doc.save(str(staged))
    return dst, stats


def main(argv=None):
    parser = argparse.ArgumentParser(description="对正文 docx 套用毕业设计论文排版规范（标题感知）")
    parser.add_argument("input", help="输入 docx 路径")
    parser.add_argument("-o", "--output", help="新文件路径，默认在原稿旁生成 <文件名>-排版.docx")
    parser.add_argument("--preserve-table-borders", action="store_true",
                        help="保留输入文档原有表格边框")
    parser.add_argument("--no-three-line", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args(argv)

    try:
        out, stats = format_docx(
            args.input, args.output,
            format_tables=not (args.preserve_table_borders or args.no_three_line))
    except (FileExistsError, ValueError) as exc:
        parser.error(str(exc))
    print("OK ->", out)
    print("角色统计:", {k: v for k, v in sorted(stats.items())})


if __name__ == '__main__':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()
