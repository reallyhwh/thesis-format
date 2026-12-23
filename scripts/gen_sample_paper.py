# -*- coding: utf-8 -*-
"""
gen_sample_paper.py —— 生成一篇【填好内容的通信工程案例论文正文】，用于展示
thesis-format 技能的完整排版效果（摘要/目录/正文各章/图表明细/参考文献/致谢）。

版式严格复用 gen_skeleton.py 的毕业设计正文规范（外部封面合并、页眉、罗马/阿拉伯页码分区、
黑体章标题、宋体小四正文、模板网格表、悬挂缩进参考文献等）。

从 Skill 根目录运行：
  python scripts/gen_sample_paper.py -o 案例论文.docx --name 张三 --name-pinyin "Zhang San" \
      --student-id 209941063099 --title "基于卷积神经网络的图像分类方法研究" \
      --major 通信工程 --major-en "Communication Engineering" \
      --class-name 通信2392 --mentor 李四 --mentor-title 讲师 --chapters 5
依赖：python-docx，示意图可选 matplotlib 和 numpy；缺失时保留图注。
"""
import sys
import os
import io
import copy
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gen_skeleton as gs  # 复用底层版式函数
from docx_output import new_docx_path, stage_docx

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

CN = gs.CN
EN = gs.EN
HEI = gs.HEI
SZ_3 = gs.SZ_3
SZ_4 = gs.SZ_4
SZ_XIAOSI = gs.SZ_XIAOSI
SZ_5 = gs.SZ_5

# 复用底层函数
add_para = gs.add_para
fmt_chapter = gs.fmt_chapter
fmt_section = gs.fmt_section
fmt_subsection = gs.fmt_subsection
new_body_section = gs.new_body_section
_set_run_font = gs._set_run_font


# ---------------------------------------------------------------------------
# 图注 / 表注 / 模板网格表 / 参考文献
# ---------------------------------------------------------------------------
def fig_caption(doc, text):
    """图名置于图下方：小四宋体、单倍行距、居中。"""
    return add_para(doc, text, CN, EN, SZ_XIAOSI, bold=False,
                    align=WD_ALIGN_PARAGRAPH.CENTER, line=1.0,
                    first_line_dxa=0, space_before=0, space_after=120)


def tbl_caption(doc, text):
    """表名置于表上方：小四宋体、1.5倍行距、居中。"""
    return add_para(doc, text, CN, EN, SZ_XIAOSI, bold=False,
                    align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
                    first_line_dxa=0, space_before=0, space_after=60)


def add_template_grid_table(doc, headers, rows, col_widths=None):
    """按最新模板创建 0.5 pt 全网格可编辑 Word 表格。"""
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tblPr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        item = OxmlElement(f'w:{edge}')
        item.set(qn('w:val'), 'single')
        item.set(qn('w:sz'), '4')
        item.set(qn('w:space'), '0')
        item.set(qn('w:color'), '000000')
        borders.append(item)
    tblPr.append(borders)

    hdr = table.rows[0].cells
    for i, heading in enumerate(headers):
        hdr[i].text = ""
        paragraph = hdr[i].paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.line_spacing = 1.2
        run = paragraph.add_run(heading)
        _set_run_font(run, CN, EN, SZ_5, bold=False)

    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = ""
            paragraph = cells[i].paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.paragraph_format.line_spacing = 1.2
            run = paragraph.add_run(str(value))
            _set_run_font(run, CN, EN, SZ_5, bold=False)

    if col_widths:
        from docx.shared import Length
        for i, width_value in enumerate(col_widths):
            width = width_value if isinstance(width_value, Length) else Cm(width_value)
            for row in table.rows:
                row.cells[i].width = width
    return table


def add_reference(doc, entries):
    """参考文献条目：宋体五号、悬挂缩进(首行-0.74cm 即 2 字符)。"""
    for e in entries:
        add_para(doc, e, CN, EN, SZ_5, bold=False,
                 align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5,
                 first_line_dxa=-353)


def eq_block(doc, text):
    """行间公式：宋体/Time，居中、前后留白、单倍行距。"""
    return add_para(doc, text, CN, EN, SZ_XIAOSI, bold=False,
                    align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5,
                    first_line_dxa=0, space_before=120, space_after=120)


# ---------------------------------------------------------------------------
# 正文前置节（中英文摘要 + 目录示例；封面由 merge_cover.py 最后合并）
# ---------------------------------------------------------------------------
def build_front(doc, args):
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0); sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(2.5); sec0.bottom_margin = Cm(2.0)
    sec0.left_margin = Cm(3.0); sec0.right_margin = Cm(2.0)
    gs.set_header_text(sec0, f"{gs.FRONT_HEADER_PREFIX}  {args.name}：{args.title}")
    gs.set_footer_page(sec0, show=True)
    gs.set_pgNumType(sec0, "upperRoman", start=1)

    # 正文前置题目页；封面由 merge_cover.py 在正文完成后插入。
    add_para(doc, args.title, HEI, HEI, SZ_3, bold=True,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_before=360, space_after=240)
    add_para(doc, "排版示例。身份和实验数据均为虚构。", CN, EN, SZ_XIAOSI, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0)
    add_para(doc, args.dept, CN, EN, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_after=120)
    add_para(doc, f"{args.major}  {args.class_name}  {args.name}  {args.student_id}",
             CN, EN, SZ_4, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
             line=1.5, first_line_dxa=0, space_after=360)

    # 中文摘要
    add_para(doc, "摘要", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0, space_after=0)
    add_para(doc,
             "卷积神经网络凭借其局部感知与权值共享特性，已成为图像分类任务的主流方法。"
             "针对传统分类模型在复杂场景下特征提取能力不足、泛化性能有限的问题，"
             "本文以 CIFAR-10 数据集为研究对象，设计了一种融合通道注意力机制的改进卷积神经网络分类模型。"
             "首先分析了卷积层、池化层与激活函数的数学模型，在此基础上引入 SE（Squeeze-and-Excitation）"
             "模块对通道特征进行自适应加权；进而采用数据增强与余弦退火学习率策略提升模型鲁棒性。"
             "实验结果表明，所提模型的分类准确率达到 93.6%，较基准 ResNet-18 提升 2.3 个百分点，"
             "验证了该方法的有效性。本文工作为轻量化图像分类模型的工程应用提供了可行参考。",
             CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)
    add_para(doc, "关键词", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0,
             space_before=120, space_after=0)
    add_para(doc, "图像分类；卷积神经网络；注意力机制；数据增强；深度学习",
             CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)

    # 英文摘要单独起页
    pb_p = doc.add_paragraph()
    pb_run = pb_p.add_run()
    br = OxmlElement('w:br'); br.set(qn('w:type'), 'page')
    pb_run._element.append(br)

    add_para(doc, args.english_title or args.title, EN, EN, SZ_4, bold=True,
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
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0,
             space_before=240, space_after=0)
    add_para(doc,
             "Convolutional neural networks (CNNs) have become the dominant approach for image "
             "classification thanks to their local perception and weight-sharing properties. To "
             "address the insufficient feature extraction and limited generalization of traditional "
             "models in complex scenes, this paper proposes an improved CNN classifier integrated "
             "with a channel attention mechanism, evaluated on the CIFAR-10 dataset. We first "
             "analyze the mathematical models of convolution, pooling and activation, then embed "
             "SE blocks for adaptive channel re-calibration, and adopt data augmentation with cosine "
             "annealing for robustness. Experiments show the proposed model achieves 93.6% accuracy, "
             "2.3 points higher than the ResNet-18 baseline, demonstrating its effectiveness and "
             "providing a feasible reference for lightweight classification deployment.",
             EN, EN, SZ_5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)
    add_para(doc, "Key words", EN, EN, SZ_4, bold=True,
             align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0,
             space_before=120, space_after=0)
    add_para(doc, "image classification; convolutional neural network; attention mechanism; "
                  "data augmentation; deep learning",
             EN, EN, SZ_5, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
             line=1.5, first_line_dxa=480)

    # 目录单独作为下一页分节；否则会继承摘要的通用页眉。
    gs.new_body_section(doc, "目 录", fmt="upperRoman", start=None, with_footer=True)

    add_para(doc, "目 录", HEI, HEI, SZ_4, bold=False,
             align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
             space_before=360, space_after=360)
    toc = [
        "摘  要 .............................................................. I",
        "Abstract .......................................................... II",
        "1 绪论 ............................................................. 1",
        "  1.1 研究背景与意义 .............................................. 1",
        "  1.2 国内外研究现状 .............................................. 2",
        "  1.3 主要研究内容 ................................................ 4",
        "  1.4 论文组织结构 ................................................ 5",
        "2 相关理论与技术基础 .............................................. 6",
        "  2.1 卷积神经网络基本原理 ........................................ 6",
        "  2.2 经典网络结构 ................................................ 8",
        "  2.3 数据集与评价指标 ............................................ 9",
        "3 基于改进卷积神经网络的图像分类方法 ............................. 11",
        "  3.1 总体设计方案 ............................................... 11",
        "  3.2 网络结构设计 ............................................... 12",
        "  3.3 数据增强策略 ............................................... 14",
        "  3.4 损失函数与训练策略 ......................................... 15",
        "4 实验与结果分析 ................................................. 17",
        "  4.1 实验环境配置 ............................................... 17",
        "  4.2 数据集与预处理 ............................................. 18",
        "  4.3 实验结果与分析 ............................................. 19",
        "  4.4 消融实验 ................................................... 21",
        "5 总结与展望 ..................................................... 23",
        "  5.1 本文工作总结 ............................................... 23",
        "  5.2 未来工作展望 ............................................... 24",
        "参考文献 ......................................................... 25",
        "致  谢 ........................................................... 28",
    ]
    for line in toc:
        add_para(doc, line, CN, EN, SZ_XIAOSI, bold=False,
                 align=WD_ALIGN_PARAGRAPH.LEFT, line=1.5, first_line_dxa=0)


# ---------------------------------------------------------------------------
# 正文各章（真实内容）
# ---------------------------------------------------------------------------
def build_body(doc, args, img_dir):
    chapters = [
        ("绪论", [
            ("研究背景与意义", [
                "图像分类是计算机视觉领域的核心任务之一，其目的是将输入图像划分到预定义的类别之中。"
                "随着移动互联网与智能终端的普及，海量的图像数据在安防监控、工业检测、医疗影像与自动驾驶等"
                "场景中持续产生，如何从这些数据中自动、准确地提取语义信息，成为通信与电子信息领域的研究热点。"
                "深度学习特别是卷积神经网络的兴起，使图像分类的精度获得了质的飞跃。然而，在嵌入式端与资源"
                "受限的通信设备上部署高精度模型仍面临计算开销大、鲁棒性不足等挑战。因此，研究兼具精度与"
                "轻量特性的图像分类方法，具有重要的理论价值与工程意义。",
                "本章从实际应用需求出发，梳理图像分类技术的发展脉络，明确本文的研究定位，并给出论文的"
                "总体组织结构，为后续章节的展开奠定基础。",
            ]),
            ("国内外研究现状", [
                "卷积神经网络的发展可追溯至 1998 年 LeCun 等提出的 LeNet-5，其首次将卷积、池化与全连接"
                "层有机结合，成功用于手写数字识别。2012 年，Krizhevsky 等提出的 AlexNet 在 ImageNet 竞赛中"
                "以显著优势夺冠，标志着深度学习时代的开启。此后，VGG、GoogLeNet、ResNet 等网络不断刷新"
                "分类精度的上限，其中 ResNet 通过残差连接有效缓解了深层网络的退化问题。"
                "近年来，注意力机制被广泛引入视觉模型。Hu 等提出的 SE 模块通过显式建模通道间的依赖关系，"
                "以极小的计算代价提升了网络表达能力；Vision Transformer 则将自然语言处理中的自注意力思想"
                "引入图像领域，在大规模数据上取得了优异表现。国内学者在轻量化网络设计与模型压缩方面也取得了"
                "丰富成果。总体而言，如何在保证精度的同时降低模型复杂度，仍是当前研究的重点方向。",
            ]),
            ("主要研究内容", [
                "本文围绕轻量化高精度图像分类这一目标，开展以下三个方面的研究："
                "（1）剖析卷积神经网络的基础数学模型，明确各组件的作用机理；"
                "（2）在经典残差网络基础上引入通道注意力模块，构建改进型分类网络；"
                "（3）结合数据增强与学习率调度策略，设计完整的训练流程，并通过实验验证方法有效性。",
            ]),
            ("论文组织结构", [
                "全文共分为五章。第 1 章为绪论，阐述研究背景与现状；第 2 章介绍卷积神经网络的理论基础；"
                "第 3 章给出本文提出的改进方法；第 4 章为实验设计与结果分析；第 5 章总结全文并展望未来工作。",
            ]),
        ]),
        ("相关理论与技术基础", [
            ("卷积神经网络基本原理", [
                "卷积层是卷积神经网络的核心。给定输入特征图 X 与卷积核 W，输出特征图 Y 在位置 (i,j) 的"
                "响应可表示为卷积运算：",
                "卷积运算通过局部感受野与权值共享，大幅减少了模型参数量。池化层则通过对局部区域的下采样，"
                "增强特征平移不变性并降低空间分辨率。常用的激活函数 ReLU 定义为 f(x)=max(0,x)，"
                "其非线性特性使网络能够拟合复杂映射，同时缓解梯度消失问题。",
            ]),
            ("经典网络结构", [
                "下表对比了三种代表性网络的典型特征，为本文的改进设计提供参考。",
            ]),
            ("数据集与评价指标", [
                "本文采用 CIFAR-10 数据集，其包含 10 个类别、共 60000 张 32×32 彩色图像，其中训练集 50000 张、"
                "测试集 10000 张。分类任务普遍采用准确率（Accuracy）作为评价指标，其定义为预测正确的样本数"
                "占总样本数的比例。此外，为全面衡量模型性能，本文还报告了精确率、召回率与 F1 分数。",
            ]),
        ]),
        ("基于改进卷积神经网络的图像分类方法", [
            ("总体设计方案", [
                "本文的总体方案以残差网络为主干，在残差块中嵌入通道注意力模块，使网络能够自适应地强化"
                "重要通道、抑制冗余信息。整体流程包括：图像预处理、主干特征提取、注意力重标定、全局平均"
                "池化与全连接分类。该设计在不显著增加参数量的前提下提升了特征判别力。",
            ]),
            ("网络结构设计", [
                "改进后的残差块结构如图 3.1 所示。在常规卷积—批归一化—激活序列之后，接入 SE 模块："
                "先通过全局平均池化压缩空间维度，再经两层全连接完成通道特征的‘压缩—激发’，"
                "最后以 Sigmoid 门控对原通道加权。这种‘即插即用’的设计可无缝融入现有残差结构。",
            ]),
            ("数据增强策略", [
                "为缓解小样本过拟合，本文在训练阶段施加随机水平翻转、随机裁剪与色彩抖动等增强操作，"
                "将单张图像变换为多个训练样本，有效扩充了数据多样性并提升模型泛化能力。",
            ]),
            ("损失函数与训练策略", [
                "分类任务采用交叉熵损失函数衡量预测分布与真实标签的差异。优化器选用随机梯度下降（SGD），"
                "并配以余弦退火学习率调度，使学习率在训练后期平滑下降，有助于模型收敛至更优解。",
            ]),
        ]),
        ("实验与结果分析", [
            ("实验环境配置", [
                "实验硬件与软件配置如表 4.1 所示。所有模型均在同一环境下完成训练与测试，以保证结果可比性。",
            ]),
            ("数据集与预处理", [
                "实验使用 CIFAR-10 数据集。预处理阶段对训练图像执行前述数据增强，并对所有图像做"
                "均值—方差归一化，使输入分布稳定，加速网络收敛。",
            ]),
            ("实验结果与分析", [
                "在测试集上的分类准确率随训练轮次的变化如图 4.1 所示。可以看出，引入注意力机制后模型"
                "收敛更快、最终精度更高。表 4.2 给出了不同模型的性能对比，本文方法在准确率上优于多个"
                "基准模型，且参数量维持在可接受范围，体现了轻量化设计的优势。",
            ]),
            ("消融实验", [
                "为验证各改进模块的独立贡献，本文开展了消融实验：依次移除注意力模块、数据增强与余弦退火"
                "策略，观察性能变化。结果表明，三项改进均对最终精度有正向贡献，其中注意力模块带来的提升最为显著。",
            ]),
        ]),
        ("总结与展望", [
            ("本文工作总结", [
                "本文针对图像分类任务，提出了一种融合通道注意力的改进卷积神经网络。论文系统梳理了相关理论，"
                "设计了即插即用的注意力残差块，并结合数据增强与学习率调度完成了端到端训练。在 CIFAR-10 上的"
                "实验表明，该方法在准确率与轻量化之间取得了良好平衡，达到了预期研究目标。",
            ]),
            ("未来工作展望", [
                "后续研究可从两方面展开：一是探索更高效的注意力变体与神经网络架构搜索，进一步压缩模型；"
                "二是将所提方法迁移至目标检测、语义分割等下游任务，验证其通用性。此外，在真实edge设备上的"
                "部署与量化也是值得深入的方向。",
            ]),
        ]),
    ]

    for ci, (ch_title, sections) in enumerate(chapters, start=1):
        if ci == 1:
            body_sec = new_body_section(doc, f"第{ci}章 {ch_title}",
                                        fmt="decimal", start=1, with_footer=True)
        else:
            body_sec = doc.add_section(WD_SECTION.NEW_PAGE)
            gs.set_header_text(body_sec, f"第{ci}章 {ch_title}")
            gs.set_footer_page(body_sec, show=True)
            gs.set_pgNumType(body_sec, "decimal")
        fmt_chapter(doc, ci, ch_title)

        for si, (sec_title, paras) in enumerate(sections, start=1):
            fmt_section(doc, f"{ci}.{si}", sec_title)
            for para in paras:
                add_para(doc, para, CN, EN, SZ_XIAOSI, bold=False,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY, line=1.5,
                         first_line_dxa=480)
            # 特定位置的图/表/公式
            if ci == 2 and si == 1:
                eq_block(doc, "Y(i,j) = Σ_m Σ_n  W(m,n) · X(i+m, j+n) + b           (2-1)")
            if ci == 2 and si == 2:
                tbl_caption(doc, "表 2.1 经典卷积神经网络结构对比")
                add_template_grid_table(doc,
                    ["网络", "提出年份", "深度", "主要特点"],
                    [
                        ["LeNet-5", "1998", "7层", "最早用于手写数字识别"],
                        ["AlexNet", "2012", "8层", "引入ReLU与Dropout"],
                        ["ResNet", "2015", "152层", "残差连接缓解退化"],
                        ["SE-ResNet", "2018", "—", "嵌入通道注意力机制"],
                    ],
                    col_widths=[Cm(3.0), Cm(3.0), Cm(3.0), Cm(6.0)])
            if ci == 3 and si == 2:
                if img_dir:
                    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.add_run().add_picture(os.path.join(img_dir, "block.png"),
                                            width=Cm(11.0))
                    fig_caption(doc, "图 3.1 嵌入通道注意力的改进残差块结构")
            if ci == 4 and si == 1:
                tbl_caption(doc, "表 4.1 实验环境配置")
                add_template_grid_table(doc,
                    ["类别", "配置"],
                    [
                        ["CPU", "Intel Core i7-12700H"],
                        ["GPU", "NVIDIA RTX 3060 6GB"],
                        ["内存", "16 GB"],
                        ["框架", "PyTorch 2.0"],
                        ["系统", "Ubuntu 20.04"],
                    ],
                    col_widths=[Cm(4.0), Cm(11.0)])
            if ci == 4 and si == 3:
                if img_dir:
                    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.add_run().add_picture(os.path.join(img_dir, "curve.png"),
                                            width=Cm(12.0))
                    fig_caption(doc, "图 4.1 不同模型的测试准确率曲线对比")
                tbl_caption(doc, "表 4.2 不同模型在 CIFAR-10 上的性能对比")
                add_template_grid_table(doc,
                    ["模型", "准确率(%)", "参数量(M)"],
                    [
                        ["VGG-16", "91.2", "138.4"],
                        ["ResNet-18", "91.3", "11.7"],
                        ["SE-ResNet-18", "92.1", "11.9"],
                        ["本文方法", "93.6", "12.1"],
                    ],
                    col_widths=[Cm(5.0), Cm(5.0), Cm(5.0)])


# ---------------------------------------------------------------------------
# 后置：参考文献 + 致谢
# ---------------------------------------------------------------------------
def build_back(doc, args):
    refs = [
        "[1] LECUN Y, BOTTOU L, BENGIO Y, et al. Gradient-based learning applied to document "
        "recognition[J]. Proceedings of the IEEE, 1998, 86(11): 2278-2324.",
        "[2] KRIZHEVSKY A, SUTSKEVER I, HINTON G E. ImageNet classification with deep "
        "convolutional neural networks[C]. Advances in Neural Information Processing Systems, 2012: 1097-1105.",
        "[3] HE K M, ZHANG X Y, REN S Q, et al. Deep residual learning for image recognition[C]. "
        "Proceedings of the IEEE Conference on Computer Vision and Pattern Recognition, 2016: 770-778.",
        "[4] HU J, SHEN L, SUN G. Squeeze-and-excitation networks[C]. Proceedings of the IEEE "
        "Conference on Computer Vision and Pattern Recognition, 2018: 7132-7141.",
        "[5] 周志华. 机器学习[M]. 北京: 清华大学出版社, 2016.",
        "[6] 焦李成, 杨淑媛, 刘芳, 等. 神经网络七十年: 回顾与展望[J]. 计算机学报, 2016, 39(8): 1697-1716.",
        "[7] SIMONYAN K, ZISSERMAN A. Very deep convolutional networks for large-scale image "
        "recognition[J]. arXiv preprint arXiv:1409.1556, 2014.",
        "[8] IOFFE S, SZEGEDY C. Batch normalization: accelerating deep network training by reducing "
        "internal covariate shift[C]. International Conference on Machine Learning, 2015: 448-456.",
        "[9] KRIZHEVSKY A, HINTON G. Learning multiple layers of features from tiny images[R]. "
        "Technical Report, University of Toronto, 2009.",
        "[10] VASWANI A, SHAZEER N, PARMAR N, et al. Attention is all you need[C]. Advances in Neural "
        "Information Processing Systems, 2017: 5998-6008.",
    ]
    for title, entries in [("参考文献", refs), ("致 谢", None)]:
        sec = doc.add_section(WD_SECTION.NEW_PAGE)
        gs.set_header_text(sec, title)
        gs.set_footer_page(sec, show=True)
        gs.set_pgNumType(sec, "decimal")
        add_para(doc, title, HEI, HEI, SZ_4, bold=False,
                 align=WD_ALIGN_PARAGRAPH.CENTER, line=1.5, first_line_dxa=0,
                 space_before=360, space_after=360)
        if entries:
            add_reference(doc, entries)
        else:
            add_para(doc,
                     f"本论文的完成离不开诸多师长的悉心指导与同学的真诚帮助。衷心感谢我的指导教师{args.mentor}{args.mentor_title}，"
                     "从选题、方案设计到论文撰写，导师始终给予耐心点拨与严格把关，其严谨的治学态度令我受益匪浅。"
                     "感谢信息工程系各位老师在四年求学期间的谆谆教诲，也感谢实验室同窗在实验调试中的相互支持。"
                     "最后，感谢我的家人在背后默默的包容与鼓励，使我能够安心完成学业。",
                     CN, EN, SZ_XIAOSI, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                     line=1.5, first_line_dxa=480)


# ---------------------------------------------------------------------------
# 示意图生成（matplotlib，英文标注避免中文乱码）
# ---------------------------------------------------------------------------
def make_figures(img_dir):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import numpy as np
        os.makedirs(img_dir, exist_ok=True)

        # 图 3.1：改进残差块结构示意（英文标注）
        fig, ax = plt.subplots(figsize=(6.2, 2.6))
        ax.axis("off")
        boxes = [
            (0.02, 0.42, 0.14, 0.16, "Conv+BN\n+ReLU"),
            (0.20, 0.42, 0.14, 0.16, "Conv+BN"),
            (0.40, 0.62, 0.13, 0.16, "SE\nModule"),
            (0.40, 0.20, 0.13, 0.16, "×"),
            (0.60, 0.42, 0.14, 0.16, "ReLU"),
            (0.78, 0.42, 0.16, 0.16, "Output"),
        ]
        for (x, y, w, h, t) in boxes:
            ax.add_patch(plt.Rectangle((x, y), w, h, fill=True,
                         facecolor="#cfe2f3", edgecolor="#1f4e79", lw=1.2))
            ax.text(x + w / 2, y + h / 2, t, ha="center", va="center",
                    fontsize=8, color="#1f4e79")
        # 连接线
        ax.annotate("", xy=(0.20, 0.50), xytext=(0.16, 0.50),
                    arrowprops=dict(arrowstyle="->", color="#333"))
        ax.annotate("", xy=(0.40, 0.70), xytext=(0.34, 0.50),
                    arrowprops=dict(arrowstyle="->", color="#333"))
        ax.annotate("", xy=(0.40, 0.50), xytext=(0.34, 0.50),
                    arrowprops=dict(arrowstyle="->", color="#333"))
        ax.annotate("", xy=(0.60, 0.50), xytext=(0.53, 0.50),
                    arrowprops=dict(arrowstyle="->", color="#333"))
        ax.annotate("", xy=(0.78, 0.50), xytext=(0.74, 0.50),
                    arrowprops=dict(arrowstyle="->", color="#333"))
        ax.text(0.27, 0.78, "residual connection", ha="center", fontsize=7,
                color="#888", style="italic")
        fig.savefig(os.path.join(img_dir, "block.png"), dpi=150, bbox_inches="tight")
        plt.close(fig)

        # 图 4.1：准确率曲线对比
        fig, ax = plt.subplots(figsize=(6.2, 3.4))
        epochs = np.arange(1, 51)
        base = 60 + 33 * (1 - np.exp(-epochs / 12)) + np.random.RandomState(0).normal(0, 0.4, 50)
        ours = 60 + 36 * (1 - np.exp(-epochs / 9)) + np.random.RandomState(1).normal(0, 0.35, 50)
        ax.plot(epochs, base, label="ResNet-18", color="#c0504d", lw=1.6)
        ax.plot(epochs, ours, label="Ours", color="#1f4e79", lw=1.6)
        ax.set_xlabel("Epoch"); ax.set_ylabel("Test Accuracy (%)")
        ax.set_ylim(55, 96); ax.grid(True, ls=":", alpha=0.6)
        ax.legend(loc="lower right", fontsize=8)
        fig.savefig(os.path.join(img_dir, "curve.png"), dpi=150, bbox_inches="tight")
        plt.close(fig)
        return True
    except Exception as e:
        print("生成示意图失败（将仅保留图注）：", e)
        return False


# ---------------------------------------------------------------------------
def build(args):
    doc = Document()
    style = doc.styles['Normal']
    style.font.name = EN
    style.element.rPr.rFonts.set(qn('w:eastAsia'), CN)

    with TemporaryDirectory(prefix="thesis-sample-figs-") as directory:
        img_dir = directory if make_figures(directory) else None
        build_front(doc, args)
        build_body(doc, args, img_dir)
    build_back(doc, args)
    return doc


def save_output(doc, output, cover=None):
    """先保存正文；提供 --cover 时通过 Word 合并外部封面。"""
    if not cover:
        with stage_docx(output) as staged:
            doc.save(str(staged))
        return
    from merge_cover import merge_cover

    destination = new_docx_path(output, cover)
    with TemporaryDirectory(prefix="thesis-sample-body-") as directory:
        temp_body = Path(directory) / "body.docx"
        doc.save(str(temp_body))
        merge_cover(cover, temp_body, destination)


def main(argv=None):
    p = argparse.ArgumentParser(description="生成集美大学诚毅学院毕业设计案例论文正文（填好内容，用于展示排版效果）")
    p.add_argument("-o", "--output", default="案例论文.docx")
    p.add_argument("--name", default="张三")
    p.add_argument("--student-id", default="209941063099")
    p.add_argument("--title", default="基于卷积神经网络的图像分类方法研究")
    p.add_argument("--english-title", default="", help="英文论文题目；省略时先用中文题目占位")
    p.add_argument("--major", default="通信工程")
    p.add_argument("--major-en", default="Communication Engineering")
    p.add_argument("--class-name", default="通信2392")
    p.add_argument("--name-pinyin", default="Zhang San")
    p.add_argument("--mentor", default="李四")
    p.add_argument("--mentor-title", default="讲师")
    p.add_argument("--year", default="", help="届别年份，例如 2027")
    p.add_argument("--dept", default="信息工程系")
    p.add_argument("--school-en", default="Information Engineering School, Chengyi College, Jimei University")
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
        save_output(doc, destination, args.cover)
    except (FileExistsError, ValueError) as exc:
        p.error(str(exc))
    print("OK ->", destination)


if __name__ == '__main__':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    main()
