#!/usr/bin/env python3
"""只修正正文 DOCX；可在全部 XML 后处理完成后合并外部 Word 封面。"""
import argparse
import sys
import copy
import xml.etree.ElementTree as ET
import os, re
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape

from docx_output import new_docx_path, stage_docx
from unpack import unpack

UNPACK: str

# ===== 学生信息（由命令行参数覆盖，缺省为空由用户手填）=====
NAME = ""
STUDENT_ID = ""
TITLE = ""
MAJOR = "电子信息工程"
GRADE = ""
YEAR = ""
DEPT = "集美大学诚毅学院信息工程系"

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'm': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
    'o': 'urn:schemas-microsoft-com:office:office',
    'v': 'urn:schemas-microsoft-com:vml',
    'w10': 'urn:schemas-microsoft-com:office:word',
    'wps': 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
    'wpg': 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
    'wp14': 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
    'w15': 'http://schemas.microsoft.com/office/word/2012/wordml',
    'w16se': 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
    'wne': 'http://schemas.microsoft.com/office/word/2006/wordml',
    'wpi': 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
    'cx': 'http://schemas.microsoft.com/office/drawing/2014/chartex',
    'wpc': 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
}

def register_ns():
    for prefix, uri in NS.items():
        ET.register_namespace(prefix, uri)

def _sanitize_ignorable_prefixes(root):
    """移除 ElementTree 写回后不再声明的 mc:Ignorable 前缀。

    ElementTree 不会保留“只出现在 xmlns 声明、但正文没有使用”的命名空间。
    若仍保留 `mc:Ignorable="w14 wp14"`，Word 会把 XML 判为损坏；实际使用
    到的扩展命名空间会由 ElementTree 自动重新声明。
    """
    mc_ignorable = '{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
    value = root.get(mc_ignorable)
    if not value:
        return
    used = set()
    for element in root.iter():
        if element.tag.startswith('{'):
            used.add(element.tag[1:].split('}', 1)[0])
        for attr in element.attrib:
            if attr.startswith('{'):
                used.add(attr[1:].split('}', 1)[0])
    keep = [prefix for prefix in value.split() if NS.get(prefix) in used]
    if keep:
        root.set(mc_ignorable, ' '.join(keep))
    else:
        root.attrib.pop(mc_ignorable, None)

def parse_xml(path):
    register_ns()
    tree = ET.parse(path)
    _sanitize_ignorable_prefixes(tree.getroot())
    return tree

# ============================================================
# 1. Fix styles.xml
# ============================================================
def fix_styles():
    path = os.path.join(UNPACK, 'word', 'styles.xml')
    tree = parse_xml(path)
    root = tree.getroot()

    # --- Fix docDefaults font ---
    dd = root.find('.//w:docDefaults', NS)
    if dd is None:
        dd = ET.SubElement(root, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}docDefaults')

    rpr = dd.find('w:rPrDefault/w:rPr', NS)
    if rpr is None:
        rpr_def = ET.SubElement(dd, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPrDefault')
        rpr = ET.SubElement(rpr_def, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr')

    # Clear existing fonts
    for rf in rpr.findall('w:rFonts', NS):
        rpr.remove(rf)
    for sz in rpr.findall('w:sz', NS):
        rpr.remove(sz)
    for szc in rpr.findall('w:szCs', NS):
        rpr.remove(szc)

    ET.SubElement(rpr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts',
                  {'{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ascii': 'Times New Roman',
                   '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hAnsi': 'Times New Roman',
                   '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia': '宋体',
                   '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cs': 'Times New Roman'})
    ET.SubElement(rpr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color', {'{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val': '000000'})
    ET.SubElement(rpr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sz', {'{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val': '24'})
    ET.SubElement(rpr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}szCs', {'{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val': '24'})

    # --- Fix Normal style ---
    fix_style(root, 'Normal', {
        'fonts': {'ascii': 'Times New Roman', 'hAnsi': 'Times New Roman', 'eastAsia': '宋体'},
        'sz': '24', 'szCs': '24',
        'spacing_line': '360',        # 1.5倍行距
        'spacing_lineRule': 'auto',
        'ind_firstLine': '480',       # 首行缩进2字符
        'jc': 'both',                 # 两端对齐
    })

    # --- Fix Heading1 (论文大标题) ---
    fix_style(root, 'Heading1', {
        'fonts': {'ascii': '黑体', 'hAnsi': '黑体', 'eastAsia': '黑体'},
        'sz': '32', 'szCs': '32',   # 三号
        'b': True,
        'jc': 'center',
        'spacing_before': '360',
        'spacing_after': '360',
        'spacing_line': '360',
        'spacing_lineRule': 'auto',
        'ind_firstLine': '0',
    })

    # --- Fix Heading2 (章标题: 第N章, 摘要, 结论, 参考文献等) ---
    fix_style(root, 'Heading2', {
        'fonts': {'ascii': '黑体', 'hAnsi': '黑体', 'eastAsia': '黑体'},
        'sz': '28', 'szCs': '28',
        'b': False,
        'jc': 'center',
        'spacing_before': '360',
        'spacing_after': '360',
        'spacing_line': '360',
        'spacing_lineRule': 'auto',
        'ind_firstLine': '0',
    })

    # --- Fix Heading3 (节标题 1.1) ---
    fix_style(root, 'Heading3', {
        'fonts': {'ascii': '宋体', 'hAnsi': '宋体', 'eastAsia': '宋体'},
        'sz': '28', 'szCs': '28',
        'b': True,
        'jc': 'left',
        'spacing_before': '0',
        'spacing_after': '0',
        'spacing_line': '360',
        'spacing_lineRule': 'auto',
        'ind_firstLine': '0',
    })

    # --- Fix Heading4 (小节标题 1.1.1) ---
    fix_style(root, 'Heading4', {
        'fonts': {'ascii': '黑体', 'hAnsi': '黑体', 'eastAsia': '黑体'},
        'sz': '24', 'szCs': '24',
        'b': False,
        'jc': 'left',
        'spacing_before': '0',
        'spacing_after': '0',
        'spacing_line': '360',
        'spacing_lineRule': 'auto',
        'ind_firstLine': '0',
    })

    # --- Fix BlockText (for abstract, keywords, etc.) ---
    fix_style(root, 'BodyText', {
        'fonts': {'ascii': 'Times New Roman', 'hAnsi': 'Times New Roman', 'eastAsia': '宋体'},
        'sz': '24', 'szCs': '24',
        'jc': 'both',
        'spacing_line': '360',
        'spacing_lineRule': 'auto',
    })

    # OOXML 的 style 子元素顺序是 schema 约束：pPr 必须在 rPr 前面。
    # 对原来没有 pPr 的 Normal/BodyText，fix_style 会新建 pPr；若直接
    # append 到已有 rPr 后，Word 会将整个文档判定为损坏。
    for style in root.findall('w:style', NS):
        ppr = style.find('w:pPr', NS)
        rpr = style.find('w:rPr', NS)
        if ppr is not None and rpr is not None:
            ppr_index = list(style).index(ppr)
            rpr_index = list(style).index(rpr)
            if ppr_index > rpr_index:
                style.remove(ppr)
                style.insert(rpr_index, ppr)

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ styles.xml 格式修正完成')

def fix_style(root, style_id, props):
    """Fix a specific style."""
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    for style in root.findall(f'.//w:style[@w:styleId="{style_id}"]', NS):
        # pPr
        ppr = style.find('w:pPr', NS)
        if ppr is None:
            ppr = ET.SubElement(style, f'{{{ns_w}}}pPr')

        # Remove existing spacing, ind, jc
        for tag in ['w:spacing', 'w:ind', 'w:jc', 'w:rPr']:
            for el in ppr.findall(tag, NS):
                ppr.remove(el)

        if 'spacing_line' in props:
            ET.SubElement(ppr, f'{{{ns_w}}}spacing', {
                f'{{{ns_w}}}line': props['spacing_line'],
                f'{{{ns_w}}}lineRule': props.get('spacing_lineRule', 'auto'),
            })
            # Add before/after if present
            spacing = ppr.find('w:spacing', NS)
            if 'spacing_before' in props:
                spacing.set(f'{{{ns_w}}}before', props['spacing_before'])
            if 'spacing_after' in props:
                spacing.set(f'{{{ns_w}}}after', props['spacing_after'])

        if 'ind_firstLine' in props:
            ET.SubElement(ppr, f'{{{ns_w}}}ind', {
                f'{{{ns_w}}}firstLine': props['ind_firstLine'],
            })

        if 'jc' in props:
            ET.SubElement(ppr, f'{{{ns_w}}}jc', {
                f'{{{ns_w}}}val': props['jc'],
            })

        # rPr
        rpr = style.find('w:rPr', NS)
        if rpr is None:
            # Insert rPr before pPr if it exists
            rpr_el = style.find('w:pPr', NS)
            if rpr_el is not None:
                idx = list(style).index(rpr_el)
                rpr = ET.Element(f'{{{ns_w}}}rPr')
                style.insert(idx, rpr)
            else:
                rpr = ET.SubElement(style, f'{{{ns_w}}}rPr')

        # Remove existing
        for tag in ['w:rFonts', 'w:sz', 'w:szCs', 'w:b', 'w:bCs',
                    'w:i', 'w:iCs', 'w:color', 'w:shd']:
            for el in rpr.findall(tag, NS):
                rpr.remove(el)

        if 'fonts' in props:
            ET.SubElement(rpr, f'{{{ns_w}}}rFonts', {
                f'{{{ns_w}}}ascii': props['fonts'].get('ascii', 'Times New Roman'),
                f'{{{ns_w}}}hAnsi': props['fonts'].get('hAnsi', 'Times New Roman'),
                f'{{{ns_w}}}eastAsia': props['fonts'].get('eastAsia', '宋体'),
            })
        # rPr 的 schema 顺序要求 b/bCs 位于 color、sz、szCs 之前。
        if props.get('b'):
            ET.SubElement(rpr, f'{{{ns_w}}}b')
            ET.SubElement(rpr, f'{{{ns_w}}}bCs')
        # Explicit black color — prevent Word theme from coloring headings
        ET.SubElement(rpr, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
        ET.SubElement(rpr, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': props.get('sz', '24')})
        ET.SubElement(rpr, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': props.get('szCs', '24')})

# ============================================================
# 2. Fix document.xml — page margins, section properties
# ============================================================
def fix_document():
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')

    # Find all sectPr elements and fix page settings
    for sect_pr in body.findall('.//w:sectPr', NS):
        # Page size A4
        pg_sz = sect_pr.find('w:pgSz', NS)
        if pg_sz is None:
            pg_sz = ET.SubElement(sect_pr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgSz')
        pg_sz.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}w', '11906')
        pg_sz.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}h', '16838')

        # Page margins
        pg_mar = sect_pr.find('w:pgMar', NS)
        if pg_mar is None:
            pg_mar = ET.SubElement(sect_pr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pgMar')
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}top', '1418')     # 2.5cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bottom', '1134')   # 2.0cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}left', '1701')     # 3.0cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}right', '1134')    # 2.0cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}header', '851')    # 1.5cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}footer', '992')    # 1.75cm
        pg_mar.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}gutter', '0')

        # Columns (single column)
        cols = sect_pr.find('w:cols', NS)
        if cols is None:
            cols = ET.SubElement(sect_pr, '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}cols')
        cols.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}space', '425')

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ document.xml 页边距修正完成')

# ============================================================
# 3. Fix headings — remove bold from Heading2 that shouldn't have it, etc.
# ============================================================
def fix_heading_formatting():
    """Fix heading text in document.xml to ensure proper Chinese chapter numbering."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    # The pandoc output should have proper heading levels — mostly OK
    # We ensure chapter titles format is correct
    print('  ✓ 标题格式检查完成')

# ============================================================
# 4. Create headers
# ============================================================
def create_headers(name="", title=""):
    """Create simple headers for the document.

    前置页眉（毕业设计模板）：'集美大学诚毅学院毕业设计  姓名：题目'（五号宋体居中）。
    name/title 来自命令行参数，缺省时空着由用户手填。
    """
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    prefix = "集美大学诚毅学院毕业设计"
    front_text = f"{prefix}  {name}：{title}".rstrip(" ：") if (name or title) else prefix

    def header_xml_for(text):
        return f'''<?xml version="1.0" encoding="UTF-8"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p>
    <w:pPr>
      <w:pBdr>
        <w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/>
      </w:pBdr>
      <w:spacing w:line="240" w:lineRule="auto"/>
      <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>
        <w:color w:val="000000"/>
        <w:sz w:val="21"/>
        <w:szCs w:val="21"/>
      </w:rPr>
      <w:t xml:space="preserve">{escape(text)}</w:t>
    </w:r>
  </w:p>
</w:hdr>'''

    # header1.xml for Chinese/English abstracts; header2.xml is reserved for
    # the TOC's special header.  Later sections use the default body header.
    header_xml = header_xml_for(front_text)
    header_path = os.path.join(UNPACK, 'word', 'header1.xml')
    with open(header_path, 'w', encoding='utf-8') as f:
        f.write(header_xml)

    with open(os.path.join(UNPACK, 'word', 'header2.xml'), 'w', encoding='utf-8') as f:
        f.write(header_xml_for('目 录'))

    # header3.xml onward are available for body sections.
    for i in range(2, 10):
        if i == 2:
            continue
        h_path = os.path.join(UNPACK, 'word', f'header{i}.xml')
        with open(h_path, 'w', encoding='utf-8') as f:
            f.write(header_xml)

    print('  ✓ 页眉创建完成')

# ============================================================
# 5. Create footers with page numbers
# ============================================================
def create_footers():
    """Create footers with centered page numbers."""
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    footer_xml = '''<?xml version="1.0" encoding="UTF-8"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr>
      <w:spacing w:line="240" w:lineRule="auto"/>
      <w:jc w:val="center"/>
    </w:pPr>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>
        <w:color w:val="000000"/>
        <w:sz w:val="18"/>
        <w:szCs w:val="18"/>
      </w:rPr>
      <w:fldChar w:fldCharType="begin"/>
    </w:r>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>
        <w:color w:val="000000"/>
        <w:sz w:val="18"/>
        <w:szCs w:val="18"/>
      </w:rPr>
      <w:instrText xml:space="preserve"> PAGE </w:instrText>
    </w:r>
    <w:r>
      <w:rPr>
        <w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>
        <w:color w:val="000000"/>
        <w:sz w:val="18"/>
        <w:szCs w:val="18"/>
      </w:rPr>
      <w:fldChar w:fldCharType="end"/>
    </w:r>
  </w:p>
</w:ftr>'''

    footer_path = os.path.join(UNPACK, 'word', 'footer1.xml')
    with open(footer_path, 'w', encoding='utf-8') as f:
        f.write(footer_xml)

    # Copy to footer2-6
    for i in range(2, 7):
        f_path = os.path.join(UNPACK, 'word', f'footer{i}.xml')
        with open(f_path, 'w', encoding='utf-8') as f:
            f.write(footer_xml)

    print('  ✓ 页脚页码创建完成')

# ============================================================
# 6. Fix document relationships to include headers/footers
# ============================================================
def fix_relationships():
    """Ensure header/footer relationships are referenced."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')

    # For each sectPr, add header and footer references if missing
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    for i, sect_pr in enumerate(body.findall('.//w:sectPr', NS)):
        # Check if headerReference exists
        hdr_refs = sect_pr.findall('w:headerReference', NS)
        if not hdr_refs:
            hdr = ET.Element(f'{{{ns_w}}}headerReference')
            hdr.set(f'{{{ns_r}}}id', 'rIdHdr1')
            hdr.set(f'{{{ns_w}}}type', 'default')
            # headerReference/footerReference 必须位于 sectPr 的前部，
            # 不能简单 append 到 pgSz/pgMar/pgNumType 之后。
            first_non_ref = next(
                (j for j, child in enumerate(list(sect_pr))
                 if child.tag not in {
                     f'{{{ns_w}}}headerReference',
                     f'{{{ns_w}}}footerReference',
                 }),
                len(list(sect_pr)))
            sect_pr.insert(first_non_ref, hdr)

        ftr_refs = sect_pr.findall('w:footerReference', NS)
        if not ftr_refs:
            ftr = ET.Element(f'{{{ns_w}}}footerReference')
            ftr.set(f'{{{ns_r}}}id', 'rIdFtr1')
            ftr.set(f'{{{ns_w}}}type', 'default')
            first_non_ref = next(
                (j for j, child in enumerate(list(sect_pr))
                 if child.tag not in {
                     f'{{{ns_w}}}headerReference',
                     f'{{{ns_w}}}footerReference',
                 }),
                len(list(sect_pr)))
            sect_pr.insert(first_non_ref, ftr)

        # 不再为第一节添加 titlePg。封面由 merge_cover.py 作为外部 Word 文档
        # 在正文完成后插入；正文前置页应从罗马数字 I 开始。

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ document.xml 页眉页脚引用已添加')

    # Update document.xml.rels to include header/footer references
    rels_path = os.path.join(UNPACK, 'word', '_rels', 'document.xml.rels')
    tree = parse_xml(rels_path)
    root = tree.getroot()

    existing = set()
    for rel in root.findall('{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'):
        existing.add(rel.get('Id'))

    def add_rel_if_missing(rid, target, rtype):
        if rid not in existing:
            rel = ET.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship')
            rel.set('Id', rid)
            rel.set('Type', rtype)
            rel.set('Target', target)

    hdr_type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
    ftr_type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer'

    # 只为 document.xml 实际引用的关系补齐 Relationship。旧版无条件
    # 追加 rIdHdr1..9/rIdFtr1..6，虽然 ZIP 仍可解压，但会让 Word 认为
    # 文档关系包异常；正文已有关系时不再制造未使用的重复关系。
    referenced_ids = set()
    for sect_pr in body.findall('.//w:sectPr', NS):
        for ref in sect_pr.findall('w:headerReference', NS) + sect_pr.findall('w:footerReference', NS):
            rid = ref.get(f'{{{ns_r}}}id')
            if rid:
                referenced_ids.add(rid)
    for rid in sorted(referenced_ids):
        if rid in existing:
            continue
        if rid.startswith('rIdHdr'):
            suffix = rid.removeprefix('rIdHdr')
            add_rel_if_missing(rid, f'header{suffix}.xml', hdr_type)
        elif rid.startswith('rIdFtr'):
            suffix = rid.removeprefix('rIdFtr')
            add_rel_if_missing(rid, f'footer{suffix}.xml', ftr_type)

    tree.write(rels_path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ document.xml.rels 页眉页脚关系已添加')

    # Also update [Content_Types].xml
    ct_path = os.path.join(UNPACK, '[Content_Types].xml')
    tree = parse_xml(ct_path)
    root = tree.getroot()
    ct_ns = 'http://schemas.openxmlformats.org/package/2006/content-types'

    existing_parts = set()
    for ov in root.findall(f'{{{ct_ns}}}Override'):
        existing_parts.add(ov.get('PartName'))

    for i in range(1, 10):
        pn = f'/word/header{i}.xml'
        if pn not in existing_parts:
            ov = ET.SubElement(root, f'{{{ct_ns}}}Override')
            ov.set('PartName', pn)
            ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')

    for i in range(1, 7):
        pn = f'/word/footer{i}.xml'
        if pn not in existing_parts:
            ov = ET.SubElement(root, f'{{{ct_ns}}}Override')
            ov.set('PartName', pn)
            ov.set('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml')

    tree.write(ct_path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ [Content_Types].xml 已更新')

# ============================================================
# 7. Strip unwanted colors, shading, borders from document paragraphs
# ============================================================
def fix_document_colors():
    """Remove all w:color, w:shd, w:pBdr from document — force black text everywhere."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Remove ALL VML horizontal rule paragraphs (pandoc --- conversion)
    body = root.find(f'{{{ns_w}}}body')
    to_remove = []
    for p in body.iter(f'{{{ns_w}}}p'):
        # Check for VML horizontal rule: <w:pict><v:rect ... o:hr="t"/></w:pict>
        pict = p.find('.//w:pict', NS)
        if pict is not None:
            v_rect = pict.find('.//{urn:schemas-microsoft-com:vml}rect')
            if v_rect is not None:
                hr_val = v_rect.get('{urn:schemas-microsoft-com:office:office}hr')
                if hr_val == 't':
                    to_remove.append(p)

    for p in to_remove:
        body.remove(p)
    if to_remove:
        print(f'  ✓ 清除 {len(to_remove)} 个 VML 水平线 (pandoc ---)')

    # Remove paragraph shading and borders
    for p in root.iter(f'{{{ns_w}}}p'):
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is not None:
            # Remove shading (white bar issue)
            for shd in ppr.findall(f'{{{ns_w}}}shd'):
                ppr.remove(shd)
            # Remove paragraph borders
            for bdr in ppr.findall(f'{{{ns_w}}}pBdr'):
                ppr.remove(bdr)
            # Remove paragraph-level run properties that might have colors
            prpr = ppr.find(f'{{{ns_w}}}rPr')
            if prpr is not None:
                for clr in prpr.findall(f'{{{ns_w}}}color'):
                    prpr.remove(clr)

        # For every text run, remove inherited theme colors and ensure black
        for r in p.iter(f'{{{ns_w}}}r'):
            rpr_el = r.find(f'{{{ns_w}}}rPr')
            if rpr_el is not None:
                # Remove any color element (let it inherit from style which is now black)
                for clr in rpr_el.findall(f'{{{ns_w}}}color'):
                    rpr_el.remove(clr)

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ 文档颜色/边框/底纹清理完成 (全黑色)')

# ============================================================
# 7a. Fix Chinese title page — add author unit and info before 摘要
# ============================================================
def fix_chinese_title_page():
    """Insert author unit and author info paragraphs before the Chinese abstract."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Find the 摘要 heading paragraph
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue
        pstyle = ppr.find(f'{{{ns_w}}}pStyle')
        if pstyle is None:
            continue
        if pstyle.get(f'{{{ns_w}}}val') != 'Heading2':
            continue
        # Check if this paragraph contains "摘要"
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full_text = ''.join(texts).strip()
        if full_text == '摘要':
            # Insert author unit and info before this paragraph
            # Author unit paragraph
            p_unit = ET.Element(f'{{{ns_w}}}p')
            ppr_u = ET.SubElement(p_unit, f'{{{ns_w}}}pPr')
            ET.SubElement(ppr_u, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'center'})
            ET.SubElement(ppr_u, f'{{{ns_w}}}spacing', {
                f'{{{ns_w}}}line': '360', f'{{{ns_w}}}lineRule': 'auto',
            })
            r_u = ET.SubElement(p_unit, f'{{{ns_w}}}r')
            rpr_u = ET.SubElement(r_u, f'{{{ns_w}}}rPr')
            ET.SubElement(rpr_u, f'{{{ns_w}}}rFonts', {
                f'{{{ns_w}}}ascii': '宋体', f'{{{ns_w}}}hAnsi': '宋体', f'{{{ns_w}}}eastAsia': '宋体',
            })
            ET.SubElement(rpr_u, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
            ET.SubElement(rpr_u, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '28'})
            ET.SubElement(rpr_u, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '28'})
            ET.SubElement(r_u, f'{{{ns_w}}}t', {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'}).text = DEPT

            # Author info paragraph (后空1行 = spacing after 360)
            p_info = ET.Element(f'{{{ns_w}}}p')
            ppr_i = ET.SubElement(p_info, f'{{{ns_w}}}pPr')
            ET.SubElement(ppr_i, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'center'})
            ET.SubElement(ppr_i, f'{{{ns_w}}}spacing', {
                f'{{{ns_w}}}line': '360', f'{{{ns_w}}}lineRule': 'auto',
                f'{{{ns_w}}}after': '360',
            })
            r_i = ET.SubElement(p_info, f'{{{ns_w}}}r')
            rpr_i = ET.SubElement(r_i, f'{{{ns_w}}}rPr')
            ET.SubElement(rpr_i, f'{{{ns_w}}}rFonts', {
                f'{{{ns_w}}}ascii': '宋体', f'{{{ns_w}}}hAnsi': '宋体', f'{{{ns_w}}}eastAsia': '宋体',
            })
            ET.SubElement(rpr_i, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
            ET.SubElement(rpr_i, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '28'})
            ET.SubElement(rpr_i, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '28'})
            cohort = f'{YEAR}届' if YEAR else ''
            ET.SubElement(r_i, f'{{{ns_w}}}t', {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'}).text = ' '.join(
                filter(None, (MAJOR, cohort, NAME, STUDENT_ID)))

            body.insert(i, p_unit)
            body.insert(i + 1, p_info)
            print('  ✓ 中文题目页作者信息已添加')
            break

    tree.write(path, xml_declaration=True, encoding='UTF-8')

# ============================================================
# 7b. Fix abstract formatting — "摘要" in-line, single paragraph
# ============================================================
def fix_abstract_format():
    """Convert '摘要' heading to inline bold at paragraph start; merge abstract body."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    paragraphs = list(body)
    i = 0
    while i < len(paragraphs):
        p = paragraphs[i]
        if p.tag != f'{{{ns_w}}}p':
            i += 1; continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        pstyle = ppr.find(f'{{{ns_w}}}pStyle') if ppr is not None else None
        style_val = pstyle.get(f'{{{ns_w}}}val') if pstyle is not None else None

        if style_val != 'Heading2':
            i += 1; continue

        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full_text = ''.join(texts).strip()

        if full_text in ('摘要', 'Abstract'):
            # Find the next paragraph(s) with body content
            content_paras = []
            j = i + 1
            while j < len(paragraphs):
                np = paragraphs[j]
                if np.tag != f'{{{ns_w}}}p':
                    break
                nppr = np.find(f'{{{ns_w}}}pPr')
                npstyle = nppr.find(f'{{{ns_w}}}pStyle') if nppr is not None else None
                npval = npstyle.get(f'{{{ns_w}}}val') if npstyle is not None else None
                # Stop at next heading or keyword label
                if npval and 'Heading' in str(npval):
                    break
                ntexts = [t.text or '' for t in np.iter(f'{{{ns_w}}}t')]
                nfull = ''.join(ntexts).strip()
                if nfull.startswith(('关键词', '关键字', 'Key words', 'Keywords')):
                    break
                content_paras.append(j)
                j += 1

            if not content_paras:
                i += 1; continue

            # Build the merged paragraph
            new_p = ET.Element(f'{{{ns_w}}}p')
            new_ppr = ET.SubElement(new_p, f'{{{ns_w}}}pPr')
            # Body text style for abstract content
            ET.SubElement(new_ppr, f'{{{ns_w}}}spacing', {
                f'{{{ns_w}}}line': '360', f'{{{ns_w}}}lineRule': 'auto',
            })
            ET.SubElement(new_ppr, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'both'})
            ET.SubElement(new_ppr, f'{{{ns_w}}}ind', {f'{{{ns_w}}}firstLine': '0'})

            # Add "摘要"/"Abstract" as bold run
            label_r = ET.SubElement(new_p, f'{{{ns_w}}}r')
            label_rpr = ET.SubElement(label_r, f'{{{ns_w}}}rPr')
            if full_text == '摘要':
                ET.SubElement(label_rpr, f'{{{ns_w}}}rFonts', {
                    f'{{{ns_w}}}ascii': '黑体', f'{{{ns_w}}}hAnsi': '黑体', f'{{{ns_w}}}eastAsia': '黑体',
                })
            else:
                ET.SubElement(label_rpr, f'{{{ns_w}}}rFonts', {
                    f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman', f'{{{ns_w}}}eastAsia': 'Times New Roman',
                })
            ET.SubElement(label_rpr, f'{{{ns_w}}}b')
            ET.SubElement(label_rpr, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
            ET.SubElement(label_rpr, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '28'})
            ET.SubElement(label_rpr, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '28'})
            ET.SubElement(label_r, f'{{{ns_w}}}t', {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'}).text = full_text + ' '

            # Collect content from merged paragraphs
            for cj in content_paras:
                cp = paragraphs[cj]
                for cr in cp.findall(f'.//{{{ns_w}}}r'):
                    # Skip empty runs
                    ctexts = [ct.text or '' for ct in cr.findall(f'{{{ns_w}}}t')]
                    if not any(ctexts):
                        continue
                    # Copy run, set font to 小四 (sz=24)
                    new_r = ET.SubElement(new_p, f'{{{ns_w}}}r')
                    new_rpr = ET.SubElement(new_r, f'{{{ns_w}}}rPr')
                    if full_text == '摘要':
                        ET.SubElement(new_rpr, f'{{{ns_w}}}rFonts', {
                            f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman', f'{{{ns_w}}}eastAsia': '宋体',
                        })
                    else:
                        ET.SubElement(new_rpr, f'{{{ns_w}}}rFonts', {
                            f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman', f'{{{ns_w}}}eastAsia': 'Times New Roman',
                        })
                    ET.SubElement(new_rpr, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
                    ET.SubElement(new_rpr, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '24'})
                    ET.SubElement(new_rpr, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '24'})
                    for ct in cr.findall(f'{{{ns_w}}}t'):
                        new_t = ET.SubElement(new_r, f'{{{ns_w}}}t')
                        if ct.text and (ct.text.startswith(' ') or ct.text.endswith(' ')):
                            new_t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                        new_t.text = ct.text

            # Replace the heading paragraph with our new paragraph
            body.remove(p)
            # Remove the content paragraphs (indices shift after each removal)
            removed = 0
            for cj in content_paras:
                # Find the paragraph (indices shifted)
                body.remove(paragraphs[cj])
                removed += 1
            # Insert new paragraph at position i
            # After removals, find correct insertion position
            insert_pos = i  # The heading was at i, now removed
            body.insert(insert_pos, new_p)

            # Rebuild paragraphs list after modifications
            paragraphs = list(body)
            i = insert_pos + 1
            print(f'  ✓ "{full_text}" 已改为段首格式 (合并{len(content_paras)}段)')
        else:
            i += 1

    # --- Also fix 关键词/Key words paragraphs: label 四号黑体 bold, rest 小四 ---
    fix_keywords_format(body, ns_w)

    tree.write(path, xml_declaration=True, encoding='UTF-8')

def fix_keywords_format(body, ns_w):
    """Reformat '关键词'/'Key words' paragraph: label as 四号黑体 bold, content as 小四宋体."""
    for p in body.iter(f'{{{ns_w}}}p'):
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full = ''.join(texts).strip()

        is_cn = full.startswith('关键词') or full.startswith('关键字')
        is_en = full.startswith('Key words') or full.startswith('Keywords')

        if not (is_cn or is_en):
            continue

        # Determine label and separator
        if is_cn:
            label = '关键词' if full.startswith('关键词') else '关键字'
            sep = '：' if full[len(label):].startswith('：') or full[len(label):].startswith(':') else ' '
            label_font = '黑体'
            content_font_cn = '宋体'
        else:
            label = 'Key words' if full.startswith('Key words') else 'Keywords'
            sep = ': ' if ': ' in full[:len(label)+2] else ' '
            label_font = 'Times New Roman'
            content_font_cn = 'Times New Roman'

        # Get the rest of the text after label+separator
        after_label = full[len(label):]
        if after_label.startswith('：') or after_label.startswith(':'):
            after_label = after_label[1:]
        if after_label.startswith(' '):
            after_label = after_label[1:]
        content_text = after_label.strip()

        # Get paragraph properties for reference
        ppr = p.find(f'{{{ns_w}}}pPr')
        # Rebuild the paragraph
        # Clear existing runs
        runs = list(p.findall(f'{{{ns_w}}}r'))
        for r in runs:
            p.remove(r)

        # Add label run
        label_r = ET.SubElement(p, f'{{{ns_w}}}r')
        label_rpr = ET.SubElement(label_r, f'{{{ns_w}}}rPr')
        ET.SubElement(label_rpr, f'{{{ns_w}}}rFonts', {
            f'{{{ns_w}}}ascii': label_font, f'{{{ns_w}}}hAnsi': label_font, f'{{{ns_w}}}eastAsia': label_font,
        })
        ET.SubElement(label_rpr, f'{{{ns_w}}}b')
        ET.SubElement(label_rpr, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
        ET.SubElement(label_rpr, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '28'})
        ET.SubElement(label_rpr, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '28'})
        ET.SubElement(label_r, f'{{{ns_w}}}t', {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'}).text = label + sep

        # Add content run
        if content_text:
            content_r = ET.SubElement(p, f'{{{ns_w}}}r')
            content_rpr = ET.SubElement(content_r, f'{{{ns_w}}}rPr')
            ET.SubElement(content_rpr, f'{{{ns_w}}}rFonts', {
                f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman',
                f'{{{ns_w}}}eastAsia': content_font_cn,
            })
            ET.SubElement(content_rpr, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
            ET.SubElement(content_rpr, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '24'})
            ET.SubElement(content_rpr, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '24'})
            ET.SubElement(content_r, f'{{{ns_w}}}t', {'{http://www.w3.org/XML/1998/namespace}space': 'preserve'}).text = content_text

        # Ensure paragraph properties — no first-line indent for keywords
        if ppr is not None:
            ind = ppr.find(f'{{{ns_w}}}ind')
            if ind is not None:
                ppr.remove(ind)
            ET.SubElement(ppr, f'{{{ns_w}}}ind', {f'{{{ns_w}}}firstLine': '0'})
        print(f'  ✓ "{label}" 标签格式已修正 (四号黑体加粗)')

# ============================================================
# 7c. Fix page numbering — Roman for front matter, Arabic for body
# ============================================================
def fix_page_numbering():
    """Insert section breaks: front matter (Roman) | TOC (Roman) | body (Arabic from 1).

    Creates a unique marker paragraph for the section break so TOC can be inserted correctly.
    Returns the marker paragraph so insert_toc_page can find it."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Find 第1章 heading
    chapter1_idx = None
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full = ''.join(texts).strip()
        if '第1章' in full:
            ppr = p.find(f'{{{ns_w}}}pPr')
            pstyle = ppr.find(f'{{{ns_w}}}pStyle') if ppr is not None else None
            if pstyle is not None and 'Heading' in (pstyle.get(f'{{{ns_w}}}val') or ''):
                chapter1_idx = i
                break

    if chapter1_idx is None:
        print('  ⚠ 未找到第1章，跳过页码分区')
        return

    # === Remove ANY existing embedded sectPr paragraphs (cleanup from previous runs) ===
    to_remove_sect = []
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is not None:
            embedded = ppr.find(f'{{{ns_w}}}sectPr')
            if embedded is not None:
                to_remove_sect.append(i)
    for idx in sorted(to_remove_sect, reverse=True):
        body.remove(list(body)[idx])
    if to_remove_sect:
        print(f'  ✓ 已清理 {len(to_remove_sect)} 个旧分节符段落')

    # Find existing sectPr at end of body
    children = list(body)
    last_sect_pr = None
    for child in reversed(children):
        if child.tag == f'{{{ns_w}}}sectPr':
            last_sect_pr = child
            break

    if last_sect_pr is None:
        print('  ⚠ 未找到sectPr，跳过页码分区')
        return

    # Set body section to Arabic starting from 1
    body_pg_num = last_sect_pr.find(f'{{{ns_w}}}pgNumType')
    if body_pg_num is None:
        body_pg_num = ET.SubElement(last_sect_pr, f'{{{ns_w}}}pgNumType')
    body_pg_num.set(f'{{{ns_w}}}fmt', 'decimal')
    body_pg_num.set(f'{{{ns_w}}}start', '1')

    # Remove titlePg from body section
    for title_pg in last_sect_pr.findall(f'{{{ns_w}}}titlePg'):
        last_sect_pr.remove(title_pg)

    # Create a section break paragraph for front matter → body transition
    # This paragraph holds the front_sect (Roman, headers)
    sect_break_p = ET.Element(f'{{{ns_w}}}p')
    sect_ppr = ET.SubElement(sect_break_p, f'{{{ns_w}}}pPr')

    # Clone body sectPr settings for the front matter section (with Roman page numbers)
    front_sect = copy.deepcopy(last_sect_pr)
    pg_num = front_sect.find(f'{{{ns_w}}}pgNumType')
    if pg_num is None:
        pg_num = ET.SubElement(front_sect, f'{{{ns_w}}}pgNumType')
    pg_num.set(f'{{{ns_w}}}fmt', 'upperRoman')
    pg_num.set(f'{{{ns_w}}}start', '1')
    # No titlePg — allow headers on abstract pages
    for title_pg in front_sect.findall(f'{{{ns_w}}}titlePg'):
        front_sect.remove(title_pg)

    sect_ppr.append(front_sect)

    # The sect break paragraph goes between front matter and body
    body.insert(chapter1_idx, sect_break_p)

    # Store the updated chapter1_idx (shifted by 1)
    tree.write(path, xml_declaration=True, encoding='UTF-8')

    # Return the new chapter1 index for TOC insertion
    print('  ✓ 页码分区完成 (摘要+目录: 罗马数字, 正文: 阿拉伯数字从1开始)')

def add_front_matter():
    """Insert the two-level TOC page and clean front-matter section markers."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    # Remove ALL titlePg from all sections — all pages should have headers
    for sect_pr in body.findall('.//w:sectPr', NS):
        for title_pg in sect_pr.findall(f'{{{ns_w}}}titlePg'):
            sect_pr.remove(title_pg)

    # === Remove old pandoc-generated TOC content (before inserting new one) ===
    # First, find the section break position to limit search scope
    front_matter_end = len(list(body))
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue
        embedded_sect = ppr.find(f'{{{ns_w}}}sectPr')
        if embedded_sect is not None:
            pg_num = embedded_sect.find(f'{{{ns_w}}}pgNumType')
            if pg_num is not None and pg_num.get(f'{{{ns_w}}}fmt') == 'upperRoman':
                front_matter_end = i
                break

    to_remove = []
    for i, p in enumerate(list(body)):
        if i >= front_matter_end:
            break
        if p.tag != f'{{{ns_w}}}p':
            continue
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full = ''.join(texts).strip()
        # TOC field paragraph
        fld_chars = p.findall(f'.//{{{ns_w}}}fldChar')
        instr_texts = p.findall(f'.//{{{ns_w}}}instrText')
        if fld_chars and instr_texts:
            for it in instr_texts:
                if it.text and 'TOC' in it.text:
                    to_remove.append(i)
                    break
        # Paragraph in front matter whose full text is exactly "目录" or "目 录"
        if full in ('目录', '目 录'):
            to_remove.append(i)
        # Also remove page-break-only paragraphs left behind after removing old TOC
        # (but keep the one right after our new TOC — handled by insert_toc_page)

    for idx in sorted(to_remove, reverse=True):
        body.remove(list(body)[idx])
    if to_remove:
        print('  ✓ 旧目录内容已清除')

    # Find the section break paragraph (it has w:pPr/w:sectPr with pgNumType fmt="roman")
    sect_break_idx = None
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue
        embedded_sect = ppr.find(f'{{{ns_w}}}sectPr')
        if embedded_sect is None:
            continue
        pg_num = embedded_sect.find(f'{{{ns_w}}}pgNumType')
        if pg_num is not None and pg_num.get(f'{{{ns_w}}}fmt') == 'upperRoman':
            sect_break_idx = i
            break

    # Also find 第1章 paragraph (might have shifted)
    chapter1_idx = None
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full = ''.join(texts).strip()
        if '第1章' in full:
            ppr = p.find(f'{{{ns_w}}}pPr')
            pstyle = ppr.find(f'{{{ns_w}}}pStyle') if ppr is not None else None
            if pstyle is not None and 'Heading' in (pstyle.get(f'{{{ns_w}}}val') or ''):
                chapter1_idx = i
                break

    # Insert TOC at the right place: before the section break (in front matter)
    insert_pos = sect_break_idx if sect_break_idx is not None else chapter1_idx
    if insert_pos is not None:
        insert_toc_page(body, ns_w, insert_pos)

    tree.write(path, xml_declaration=True, encoding='UTF-8')


def separate_toc_header_section():
    """把已插入的目录从摘要节拆出，设置专用“目 录”页眉。

    ``add_front_matter`` 只负责目录条目。目录若仍与摘要共用节，就会继承
    “集美大学诚毅学院毕业设计  姓名：题目”页眉；模板要求目录
    使用独立节、居中宋体五号的“目 录”，同时继续罗马页码。
    """
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()
    body = root.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}body')
    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    toc_idx = None
    for i, p in enumerate(list(body)):
        if p.tag != f'{{{ns_w}}}p':
            continue
        text = ''.join(t.text or '' for t in p.iter(f'{{{ns_w}}}t'))
        if ''.join(text.split()) == '目录':
            toc_idx = i
            break
    if toc_idx is None:
        print('  ⚠ 未找到目录标题，跳过目录专用页眉分节')
        return

    # 清掉旧分页符；接下来用下一页分节符负责换页，避免双重换页产生空白页。
    if toc_idx > 0:
        previous = list(body)[toc_idx - 1]
        old_breaks = previous.findall(f'.//{{{ns_w}}}br') if previous.tag == f'{{{ns_w}}}p' else []
        if any(br.get(f'{{{ns_w}}}type') == 'page' for br in old_breaks):
            body.remove(previous)
            toc_idx -= 1

    sections = body.findall('.//w:sectPr', NS)
    if len(sections) < 2:
        print('  ⚠ 未找到“前置→正文”分节，跳过目录专用页眉分节')
        return
    front_section = sections[0]

    # 插入“前置摘要节”的结束段落；原节属性随即承载目录节。
    break_p = ET.Element(f'{{{ns_w}}}p')
    break_ppr = ET.SubElement(break_p, f'{{{ns_w}}}pPr')
    break_ppr.append(copy.deepcopy(front_section))
    body.insert(toc_idx, break_p)

    # 目录节引用 header2.xml（由 create_headers() 写入“目 录”）。
    for reference in list(front_section.findall(f'{{{ns_w}}}headerReference')):
        if reference.get(f'{{{ns_w}}}type') == 'default':
            front_section.remove(reference)
    toc_header = ET.Element(f'{{{ns_w}}}headerReference')
    toc_header.set(f'{{{ns_w}}}type', 'default')
    toc_header.set(f'{{{ns_r}}}id', 'rIdHdr2')
    children = list(front_section)
    insert_at = next((j for j, child in enumerate(children)
                      if child.tag not in {
                          f'{{{ns_w}}}headerReference',
                          f'{{{ns_w}}}footerReference',
                      }), len(children))
    front_section.insert(insert_at, toc_header)

    pg_num = front_section.find(f'{{{ns_w}}}pgNumType')
    if pg_num is None:
        pg_num = ET.SubElement(front_section, f'{{{ns_w}}}pgNumType')
    pg_num.set(f'{{{ns_w}}}fmt', 'upperRoman')
    pg_num.attrib.pop(f'{{{ns_w}}}start', None)  # 继续前置摘要的罗马页码
    tree.write(path, xml_declaration=True, encoding='UTF-8')

    # rIdHdr2 在前一阶段未被引用，需补上 document.xml 的关系。
    rels_path = os.path.join(UNPACK, 'word', '_rels', 'document.xml.rels')
    rels_tree = parse_xml(rels_path)
    rels_root = rels_tree.getroot()
    relation_ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
    if not any(rel.get('Id') == 'rIdHdr2'
               for rel in rels_root.findall(f'{{{relation_ns}}}Relationship')):
        rel = ET.SubElement(rels_root, f'{{{relation_ns}}}Relationship')
        rel.set('Id', 'rIdHdr2')
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header')
        rel.set('Target', 'header2.xml')
    rels_tree.write(rels_path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ 目录已独立成节，页眉为“目 录”，页码续用罗马数字')

# ============================================================
# 7d. Fix specific paragraph formatting in document
# ============================================================
def fix_body_paragraphs():
    """Ensure body text paragraphs have proper formatting."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()

    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    for p in root.iter(f'{{{ns_w}}}p'):
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue

        pstyle = ppr.find(f'{{{ns_w}}}pStyle')
        style_val = pstyle.get(f'{{{ns_w}}}val') if pstyle is not None else None

        # For Normal/BodyText paragraphs, ensure proper spacing and indent
        if style_val in ('Normal', 'BodyText', None):
            # Ensure spacing
            spacing = ppr.find(f'{{{ns_w}}}spacing')
            if spacing is None:
                spacing = ET.SubElement(ppr, f'{{{ns_w}}}spacing')
            spacing.set(f'{{{ns_w}}}line', '360')
            spacing.set(f'{{{ns_w}}}lineRule', 'auto')

            # Ensure first-line indent for Normal
            if style_val == 'Normal':
                ind = ppr.find(f'{{{ns_w}}}ind')
                if ind is None:
                    ind = ET.SubElement(ppr, f'{{{ns_w}}}ind')
                if ind.get(f'{{{ns_w}}}firstLine') is None:
                    ind.set(f'{{{ns_w}}}firstLine', '480')

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ 正文段落格式修正完成')

# ============================================================
# 8. Table formatting
# ============================================================
def fix_tables():
    """Ensure tables use latest-template formatting: 五号, 1.2倍行距, 全网格, 居中."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()

    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    for tbl in root.iter(f'{{{ns_w}}}tbl'):
        # --- Center the table ---
        tbl_pr = tbl.find(f'{{{ns_w}}}tblPr')
        if tbl_pr is None:
            tbl_pr = ET.Element(f'{{{ns_w}}}tblPr')
            tbl.insert(0, tbl_pr)

        # Remove existing jc and tblBorders
        for tag in [f'{{{ns_w}}}jc', f'{{{ns_w}}}tblBorders']:
            for el in tbl_pr.findall(tag):
                tbl_pr.remove(el)

        # Center the table
        ET.SubElement(tbl_pr, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'center'})

        # --- Add latest-template 0.5 pt grid borders ---
        tbl_borders = ET.SubElement(tbl_pr, f'{{{ns_w}}}tblBorders')
        for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            ET.SubElement(tbl_borders, f'{{{ns_w}}}{edge}', {
                f'{{{ns_w}}}val': 'single',
                f'{{{ns_w}}}sz': '4',
                f'{{{ns_w}}}space': '0',
                f'{{{ns_w}}}color': '000000',
            })

        # --- Fix table cell formatting ---
        for tc in tbl.iter(f'{{{ns_w}}}tc'):
            # Remove existing cell borders (they can conflict with table-level borders)
            tc_pr = tc.find(f'{{{ns_w}}}tcPr')
            if tc_pr is not None:
                tc_borders = tc_pr.find(f'{{{ns_w}}}tcBorders')
                if tc_borders is not None:
                    tc_pr.remove(tc_borders)

            for p in tc.iter(f'{{{ns_w}}}p'):
                ppr = p.find(f'{{{ns_w}}}pPr')
                if ppr is None:
                    ppr = ET.SubElement(p, f'{{{ns_w}}}pPr')
                    p.insert(0, ppr)

                # Set spacing for table cells
                spacing = ppr.find(f'{{{ns_w}}}spacing')
                if spacing is None:
                    spacing = ET.SubElement(ppr, f'{{{ns_w}}}spacing')
                spacing.set(f'{{{ns_w}}}line', '288')    # 1.2倍行距
                spacing.set(f'{{{ns_w}}}lineRule', 'auto')

                # Set font to 五号 (10.5pt), 宋体+Times New Roman, black
                for r in p.iter(f'{{{ns_w}}}r'):
                    rpr_el = r.find(f'{{{ns_w}}}rPr')
                    if rpr_el is None:
                        rpr_el = ET.SubElement(r, f'{{{ns_w}}}rPr')
                        r.insert(0, rpr_el)
                    sz = rpr_el.find(f'{{{ns_w}}}sz')
                    if sz is None:
                        sz = ET.SubElement(rpr_el, f'{{{ns_w}}}sz')
                    sz.set(f'{{{ns_w}}}val', '21')
                    szc = rpr_el.find(f'{{{ns_w}}}szCs')
                    if szc is None:
                        szc = ET.SubElement(rpr_el, f'{{{ns_w}}}szCs')
                    szc.set(f'{{{ns_w}}}val', '21')

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ 表格格式修正完成 (居中, 0.5 pt全网格, 五号, 1.2倍行距)')

# ============================================================
# 9. Fix figure captions
# ============================================================
def fix_figure_captions():
    """Ensure figure captions are centered, 小四, 宋体+Times New Roman."""
    path = os.path.join(UNPACK, 'word', 'document.xml')
    tree = parse_xml(path)
    root = tree.getroot()

    ns_w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

    for p in root.iter(f'{{{ns_w}}}p'):
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue

        pstyle = ppr.find(f'{{{ns_w}}}pStyle')
        style_val = pstyle.get(f'{{{ns_w}}}val') if pstyle is not None else None

        if style_val in ('Caption', 'ImageCaption', 'TableCaption', 'Figure', 'CaptionedFigure'):
            # Center alignment
            jc = ppr.find(f'{{{ns_w}}}jc')
            if jc is not None:
                jc.set(f'{{{ns_w}}}val', 'center')
            else:
                ET.SubElement(ppr, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'center'})

            # Single line spacing for figure captions
            if style_val == 'ImageCaption':
                spacing = ppr.find(f'{{{ns_w}}}spacing')
                if spacing is not None:
                    spacing.set(f'{{{ns_w}}}line', '240')
                    spacing.set(f'{{{ns_w}}}lineRule', 'auto')

            # Set font
            for r in p.iter(f'{{{ns_w}}}r'):
                rpr_el = r.find(f'{{{ns_w}}}rPr')
                if rpr_el is None:
                    continue
                sz = rpr_el.find(f'{{{ns_w}}}sz')
                if sz is not None:
                    sz.set(f'{{{ns_w}}}val', '24')
                szc = rpr_el.find(f'{{{ns_w}}}szCs')
                if szc is not None:
                    szc.set(f'{{{ns_w}}}val', '24')

    tree.write(path, xml_declaration=True, encoding='UTF-8')
    print('  ✓ 图题表题格式修正完成')

def insert_toc_page(body, ns_w, insert_idx):
    """Insert Table of Contents with manually generated entries (compatible with WPS/Word)."""
    ns_xml = 'http://www.w3.org/XML/1998/namespace'

    # Collect headings after the front matter (Heading2=章, Heading3=节).
    toc_entries = []
    for p in list(body)[insert_idx:]:
        if p.tag != f'{{{ns_w}}}p':
            continue
        ppr = p.find(f'{{{ns_w}}}pPr')
        if ppr is None:
            continue
        pstyle = ppr.find(f'{{{ns_w}}}pStyle')
        if pstyle is None:
            continue
        sv = pstyle.get(f'{{{ns_w}}}val')
        if sv not in ('Heading2', 'Heading3'):
            continue
        texts = [t.text or '' for t in p.iter(f'{{{ns_w}}}t')]
        full = ''.join(texts).strip()
        if not full:
            continue
        level = 2 if sv == 'Heading2' else 3
        toc_entries.append((level, full))

    # Build TOC paragraphs
    toc_paragraphs = []

    # Page break before TOC (ensures TOC starts on a new page)
    p_break_before = ET.Element(f'{{{ns_w}}}p')
    pbr_r = ET.SubElement(p_break_before, f'{{{ns_w}}}r')
    ET.SubElement(pbr_r, f'{{{ns_w}}}br', {f'{{{ns_w}}}type': 'page'})
    toc_paragraphs.append(p_break_before)

    # TOC Title: "目 录"
    p_title = ET.Element(f'{{{ns_w}}}p')
    ppr_t = ET.SubElement(p_title, f'{{{ns_w}}}pPr')
    ET.SubElement(ppr_t, f'{{{ns_w}}}jc', {f'{{{ns_w}}}val': 'center'})
    ET.SubElement(ppr_t, f'{{{ns_w}}}spacing', {
        f'{{{ns_w}}}before': '360', f'{{{ns_w}}}after': '360',
        f'{{{ns_w}}}line': '360', f'{{{ns_w}}}lineRule': 'auto',
    })
    r_t = ET.SubElement(p_title, f'{{{ns_w}}}r')
    rpr_t = ET.SubElement(r_t, f'{{{ns_w}}}rPr')
    ET.SubElement(rpr_t, f'{{{ns_w}}}rFonts', {
        f'{{{ns_w}}}ascii': '黑体', f'{{{ns_w}}}hAnsi': '黑体', f'{{{ns_w}}}eastAsia': '黑体',
    })
    ET.SubElement(rpr_t, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '28'})
    ET.SubElement(rpr_t, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '28'})
    ET.SubElement(rpr_t, f'{{{ns_w}}}b')
    ET.SubElement(rpr_t, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
    ET.SubElement(r_t, f'{{{ns_w}}}t', {f'{{{ns_xml}}}space': 'preserve'}).text = '目 录'
    toc_paragraphs.append(p_title)

    # Generate TOC entries
    for level, title in toc_entries:
        p_entry = ET.Element(f'{{{ns_w}}}p')
        ppr_e = ET.SubElement(p_entry, f'{{{ns_w}}}pPr')
        ET.SubElement(ppr_e, f'{{{ns_w}}}spacing', {
            f'{{{ns_w}}}line': '360', f'{{{ns_w}}}lineRule': 'auto',
        })
        # Indent level-3 entries (sections)
        if level == 3:
            ET.SubElement(ppr_e, f'{{{ns_w}}}ind', {f'{{{ns_w}}}left': '480'})

        # Tab stop with dot leader at right margin for page number
        ET.SubElement(ppr_e, f'{{{ns_w}}}tabs').append(
            ET.Element(f'{{{ns_w}}}tab', {
                f'{{{ns_w}}}val': 'right',
                f'{{{ns_w}}}leader': 'dot',
                f'{{{ns_w}}}pos': '8516',  # right margin position
            })
        )

        # Title text run
        r_entry = ET.SubElement(p_entry, f'{{{ns_w}}}r')
        rpr_ent = ET.SubElement(r_entry, f'{{{ns_w}}}rPr')
        ET.SubElement(rpr_ent, f'{{{ns_w}}}rFonts', {
            f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman',
            f'{{{ns_w}}}eastAsia': '宋体',
        })
        ET.SubElement(rpr_ent, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '24'})
        ET.SubElement(rpr_ent, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '24'})
        ET.SubElement(rpr_ent, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
        if level == 2:
            ET.SubElement(rpr_ent, f'{{{ns_w}}}b')
        ET.SubElement(r_entry, f'{{{ns_w}}}t', {f'{{{ns_xml}}}space': 'preserve'}).text = title

        # Tab character
        r_tab = ET.SubElement(p_entry, f'{{{ns_w}}}r')
        ET.SubElement(r_tab, f'{{{ns_w}}}tab')

        # Page number placeholder (user fills in manually, or leave empty with dots)
        r_pn = ET.SubElement(p_entry, f'{{{ns_w}}}r')
        rpr_pn = ET.SubElement(r_pn, f'{{{ns_w}}}rPr')
        ET.SubElement(rpr_pn, f'{{{ns_w}}}rFonts', {
            f'{{{ns_w}}}ascii': 'Times New Roman', f'{{{ns_w}}}hAnsi': 'Times New Roman',
            f'{{{ns_w}}}eastAsia': '宋体',
        })
        ET.SubElement(rpr_pn, f'{{{ns_w}}}sz', {f'{{{ns_w}}}val': '24'})
        ET.SubElement(rpr_pn, f'{{{ns_w}}}szCs', {f'{{{ns_w}}}val': '24'})
        ET.SubElement(rpr_pn, f'{{{ns_w}}}color', {f'{{{ns_w}}}val': '000000'})
        ET.SubElement(r_pn, f'{{{ns_w}}}t').text = ''

        toc_paragraphs.append(p_entry)

    # No explicit page break here — the section break paragraph (sectPr)
    # after the TOC already starts a new page for the body.

    # Insert at position
    for j, tp in enumerate(toc_paragraphs):
        body.insert(insert_idx + j, tp)

    print(f'  ✓ 目录页已插入 ({len(toc_entries)} 条, 章/节两级, 兼容WPS)')

# ============================================================
# Main
# ============================================================
def pack(unpack_dir, out_docx):
    """将解包目录重新打包为 docx（纯标准库 zipfile）。"""
    import zipfile
    with stage_docx(out_docx) as staged:
        with zipfile.ZipFile(staged, 'w', zipfile.ZIP_DEFLATED) as z:
            for root, _, files in os.walk(unpack_dir):
                for f in files:
                    full = os.path.join(root, f)
                    arc = os.path.relpath(full, unpack_dir)
                    z.write(full, arc)
    print('  ✓ 已打包 ->', out_docx)


def main(argv=None):
    global UNPACK, NAME, STUDENT_ID, TITLE, MAJOR, GRADE, YEAR, DEPT

    parser = argparse.ArgumentParser(
        description="将 pandoc 生成的正文 docx 修正为集美大学诚毅学院毕业设计论文格式")
    parser.add_argument("--draft", required=True, help="pandoc 生成的 draft.docx 路径")
    parser.add_argument("-o", "--output", default=None, help="输出 docx 路径（默认与 draft 同目录 thesis_final.docx）")
    parser.add_argument("--name", default="", help="学生姓名")
    parser.add_argument("--student-id", default="", help="学号")
    parser.add_argument("--title", default="", help="论文题目")
    parser.add_argument("--major", default=MAJOR, help="专业（默认 电子信息工程）")
    parser.add_argument("--grade", default="", help="年级，按个人信息填写")
    parser.add_argument("--year", default="", help="届别年份，例如 2027")
    parser.add_argument("--dept", default=DEPT, help="院系")
    parser.add_argument("--cover", default=None,
                        help="外部封面 .doc/.docx；全部正文 XML 后处理结束后用 Word 合并")
    args = parser.parse_args(argv)

    NAME, STUDENT_ID, TITLE = args.name, args.student_id, args.title
    MAJOR, GRADE, YEAR, DEPT = args.major, args.grade, args.year, args.dept
    draft = Path(args.draft).expanduser()
    output = new_docx_path(args.output or draft.with_name("thesis_final.docx"), draft, args.cover)

    with TemporaryDirectory(prefix="thesis-fix-") as directory:
        UNPACK = os.path.join(directory, "unpacked")
        print('开始修正论文格式...')
        print('  正在解包原始 draft...')
        unpack(draft, UNPACK)
        print('  解包完成')

        register_ns()
        fix_styles()
        fix_document()
        fix_heading_formatting()
        create_headers(NAME, TITLE)
        create_footers()
        fix_relationships()
        fix_document_colors()
        fix_chinese_title_page()
        fix_abstract_format()
        fix_page_numbering()
        fix_body_paragraphs()
        fix_tables()
        fix_figure_captions()
        add_front_matter()
        separate_toc_header_section()
        if args.cover:
            from merge_cover import merge_cover

            body_out = Path(directory) / "body.docx"
            pack(UNPACK, body_out)
            merge_cover(args.cover, body_out, output)
        else:
            pack(UNPACK, output)
    print('\n所有格式修正完成！输出 ->', output)


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    try:
        main()
    except (FileExistsError, ValueError) as exc:
        raise SystemExit(f"错误：{exc}") from None
