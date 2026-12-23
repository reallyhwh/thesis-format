# 集美大学诚毅学院信息工程系毕业论文排版

用来生成 Word 正文骨架、整理已有正文、合并封面，以及把 Markdown 转成 Word。

## 准备工作

| 要做的事 | 软件和材料 |
| --- | --- |
| 生成、重排正文或局部修复 | Python，安装 `requirements.txt`。准备论文基本信息或可编辑的 `.docx` 正文 |
| 自动合并封面 | Windows 桌面版 Microsoft Word，安装 `requirements-word.txt`。准备封面副本和已排好的正文 `.docx` |
| Markdown 转成 Word | 另外安装 [Pandoc](https://pandoc.org/installing.html)，确认 `pandoc --version` 能运行。准备 `.md` 和对应的插图 |
| 生成带示意图的案例论文 | 另外安装 `requirements-figures.txt` |

排版前确认检查成稿的电脑能使用宋体、黑体和 Times New Roman。自动合并封面需要 Windows 桌面版 Word。其他环境可以先生成正文，再使用当地可用的编辑器手动合并和核对页码。

从仓库目录打开 PowerShell。下面的命令把依赖装在这个项目自己的 Python 环境里。

```powershell
python -m venv .venv
$python = ".\.venv\Scripts\python.exe"
& $python -m pip install -r requirements.txt
```

本地验证环境为 Windows、Python 3.14.3 和 Pandoc 3.9.0.2。若 Python 包镜像连接失败，可以给安装命令加上 `--index-url https://pypi.org/simple`。只使用 Word 正文功能时，可以先跳过可选依赖。

按需要安装可选依赖：

```powershell
& $python -m pip install -r requirements-word.txt
& $python -m pip install -r requirements-figures.txt
```

## 生成一份正文

下面所有人员信息和学号均为虚构。填写自己资料时，替换中英文题目、姓名及拼音、学号、中英文专业名、班级、届别、导师和职称。

```powershell
& $python scripts/gen_skeleton.py --output "output/示例正文.docx" --title "虚构链路观测的排版示例" --english-title "A Formatting Example for a Simulated Link" --name "张三" --name-pinyin "Zhang San" --student-id "209941063099" --major "通信工程" --major-en "Communication Engineering" --class-name "通信2392" --year "2027" --mentor "李四" --mentor-title "讲师" --chapters 3
```

已有正文时，下面的命令会在原文件旁边另存为 `论文-排版.docx`。可用 `--output` 指定一个尚不存在的输出文件。含封面的成稿适合用对应的局部修复脚本处理，避免把正文样式应用到封面。

```powershell
& $python scripts/format_docx.py "论文.docx"
```

## 给正文合并封面

可以先用随附的学院封面空白模板跑通示例。写自己的论文时，在 Word 里另存一份封面并填好个人栏，再把 `--cover` 改成该副本的路径。

合并读取磁盘上已保存的版本。建议先保存并关闭待合并的封面和正文。当前已验证单次合并，有其他文档在 Word 中打开时的并行使用仍需验证。

```powershell
& $python scripts/merge_cover.py --cover "assets/毕业论文封面.docx" --body "output/示例正文.docx" --output "output/示例成稿.docx"
```

用 Word 打开成稿，核对封面单独占一页、摘要从罗马数字 I 起编、正文从阿拉伯数字 1 起编。正文骨架带目录占位，Pandoc 流程生成的目录条目需要你核对或补齐页码。最后检查图表、公式和参考文献随分页变化的位置。

## 从 Markdown 试一遍

[虚构论文示例](examples/示例论文.md) 包含中英文摘要、章节、表格和公式。下面生成两份新的 Word 文件。

```powershell
New-Item -ItemType Directory -Path output -Force | Out-Null
pandoc "examples/示例论文.md" --from=markdown+tex_math_dollars -o "output/示例草稿.docx"
& $python scripts/fix_thesis_format.py --draft "output/示例草稿.docx" --output "output/Markdown示例正文.docx" --name "张三" --student-id "209941063099" --title "虚构链路 A & B 的排版示例" --major "通信工程" --year "2027"
```

也可以用 `& $python scripts/gen_sample_paper.py -o "output/案例论文.docx"` 一键生成内置案例。需要生成示意图时先安装对应的可选依赖。

## 在 Codex 中使用

把完整的 `thesis-format` 文件夹放进论文项目的 `.agents/skills/` 下。打开论文项目后，输入 `$thesis-format`，说明要生成骨架、重排正文、局部修复还是合并封面，并告诉 Codex 输入文件和要另存的路径。Python 脚本也可以在终端直接运行。

## 模板和规则

- [学院正文模板](assets/毕业设计论文格式模版.docx) 是供比对排版规则的去标识版本。脚本按内置规则生成正文。
- [学院空白封面](assets/毕业论文封面.docx) 由学院旧版 `.doc` 封面清理填写内容后另存为 `.docx`，保留可编辑的学院封面布局。
- [排版细则](references/formatting.md) 包含标题、字体、图表、参考文献和分页要求。额外的文献数量或年限要求按老师给的要求核对。
- 个人论文、填写后的封面和生成稿请留在本地工作目录。
