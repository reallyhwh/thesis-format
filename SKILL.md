---
name: thesis-format
description: "按集美大学诚毅学院信息工程系共用模板生成毕业论文 Word 正文、对已有 DOCX 排版、局部修复，或在 Windows 桌面 Word 中合并学院封面。Use when the student asks for this department's thesis skeleton, Word formatting, cover merge, or thesis-format checks."
---

# 集美大学诚毅学院信息工程系毕业论文排版

排版规则以 [学院正文模板](assets/毕业设计论文格式模版.docx) 为依据。按 [排版细则](references/formatting.md) 核对格式。若用户提供导师或学院的明确补充要求，只按该任务确认的范围应用。

## 使用前准备

脚本和素材以本文件所在的 Skill 目录为准。工作目录可以是论文项目，调用时使用脚本、封面和输入的实际路径。软件、依赖安装和示例见 [README](README.md)。自动合并封面依赖 Windows 桌面版 Word、`pywin32` 和 `lxml`。

生成骨架时收集中英文论文题目、姓名及拼音、学号、中英文专业、班级、届别、导师姓名和职称。示例请用虚构信息。输入和输出分开，输出应为一个尚不存在的文件。成稿上已有人工修改时，优先选与问题对应的局部修复入口。

## 选择脚本

| 任务 | 脚本和要点 |
| --- | --- |
| 生成空白正文骨架 | [scripts/gen_skeleton.py](scripts/gen_skeleton.py)，输出正文 Word，目录为占位 |
| 给已有正文排版 | [scripts/format_docx.py](scripts/format_docx.py)，默认在原文件旁边另存为 `原名-排版.docx`，需要保留表格边框时传 `--preserve-table-borders` |
| 给排好的正文合并封面 | [scripts/merge_cover.py](scripts/merge_cover.py)，传入可编辑的封面、正文和新输出。可使用 [学院空白封面](assets/毕业论文封面.docx) 的填写副本 |
| Markdown 转 Word | 先用 Pandoc 转为草稿，再运行 [scripts/fix_thesis_format.py](scripts/fix_thesis_format.py)。成稿目录使用静态条目，最终需要核对或补齐页码 |
| 修正文档前置部分 | [scripts/repair_thesis_front_matter.py](scripts/repair_thesis_front_matter.py)，调整英文作者信息栏和目录节 |
| 修正现有题目与页眉 | [scripts/correct_thesis_title_and_header.py](scripts/correct_thesis_title_and_header.py)，接收旧题目、新题目和新副本路径 |
| 校正文献首次引用顺序 | [scripts/normalize_references_and_header_rule.py](scripts/normalize_references_and_header_rule.py)。先核对真实引用。需要检查文后条目是否全部引用时传 `--require-all` |
| 生成虚构的排版案例 | [scripts/gen_sample_paper.py](scripts/gen_sample_paper.py)，可选 Matplotlib 与 NumPy 用来生成插图 |

生成或重排正文后，再合并封面。对合并后的文件进行局部修改时，保留封面的独立分节和原布局。

## 交付前核对

- 摘要和目录用连续的罗马页码，正文从 1 开始，封面不编页码。
- 目录只显示章和节两级，检查目录页眉和最终页码。
- 检查实际分页、标题层级、可编辑图表和公式、参考文献顺序。用 Word 查看成稿中的空白页、图片和表题的位置。
- 有需要人工完成的部分时，告诉用户具体页项和操作，例如要更新目录或替换封面个人栏。
