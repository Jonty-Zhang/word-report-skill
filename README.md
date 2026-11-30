# word-report

写课程类 Word 交付物（结课论文、小论文、实验报告、课程汇报稿、读书报告、小组项目报告等）时用的 skill。目标是让 agent 写出来的文档像一个认真的学生自己写的，交上去不用再改一遍。

## 它管什么

- **字号**：全文任何位置不小于 10 pt，表格、图题、代码、页码都算。
- **页码**：一律加，页脚居中；`finalize` 自动加，检查脚本没找到页码会报错。
- **全文标题**：文档最前面一律有标题（黑体小二居中），可带副标题和姓名、学号等信息行。
- **公式**：一律用 LaTeX 写，经 pandoc 转成 Word 可编辑公式；单独成行的带编号，正文里夹的式子用 `[[math:…]]`。检查脚本会抓手打的式子和 LaTeX 残留。
- **图片**：按类型给宽度区间，上限 15 cm 宽、18 cm 高，保持比例，清晰度不低于 150 dpi。
- **自己画的图**：像人做的期刊插图，不像 AI 模板。四边坐标框、刻度朝内，曲线带不同符号，框图直角细黑线；配色由用户在黑白灰、灰色加一种主色、低饱和彩色里选；不用深蓝，柱子用柔和的淡色；不用彩色字、圆角框、阴影和彩色箭头注释。`figure_style.py` 一行设好样式。
- **缺点表述**：只在一处集中写，2–4 句，具体、向前看；其他章节不加让步尾巴。
- **禁用表述**："按照用户要求""课堂要求""以下是""更好的做法是…但为了简便…"这类元话语和自贬一律不出现。
- **自称与语气**：论文用"本文/笔者"，汇报稿用"我/我们"，实验报告少自称，全文一套。
- **表格**：一律三线表，没有例外，禁止双线表（顶底线 1.5 磅、栏目线 0.75 磅，全部单实线，无竖线无底纹）；检查脚本能识别双线线型、单元格间距、带条件格式的内置样式等各种“双线”来源。列宽按内容自动分配，支持二级表头、合计线、表注。
- **大纲**：标题都带大纲级别，Word 导航窗格里能看到完整层级。
- **题注与交叉引用**：图表编号用题注，正文引用用交叉引用，增删图表后按 F9 全部重排；论文和长文档按章编号（图 3.16）。
- **参考文献**：按 GB/T 7714—2025 著录（`gbt7714()` 生成条目，检查脚本识别 2015 旧写法）；正文引用是指向文献序号的交叉引用（上标，[1,3]、[2-4]），文献表按首次引用排序，悬挂缩进 2 字符、序号顶格。
- **排版**：无模板时按 `references/format-spec.md`（A4、2.5 cm、宋体五号、1.5 倍行距、标题层级……），有模板严格按模板。
- **去 AI 味**：`references/wording.md` 里有面向学术文体的 humanizer 清单。

## 文件

```
SKILL.md                     主流程、硬规则速查、交付前检查
references/format-spec.md    排版规范全文（含图片尺寸表）
references/figure-style.md   自己画的统计图、框图怎么画（配色、样式、依据）
references/wording.md        禁用表述、缺点写法、去 AI 味
references/report-types.md   各文体的自称、语气、结构
scripts/check_docx.py        成品检查：字号、三线表、大纲、题注与引用、参考文献、图片、禁用短语、缺点分布、自称、空段、页面
scripts/fit_images.py        修正 docx 里超尺寸 / 变形的图片
scripts/figure_style.py      matplotlib 作图样式：统计图、框图、流程图
scripts/pagination.py        估算分页，处理图表换页留下的空白
scripts/docx_helpers.py      python-docx 建文档的小工具（字体、带大纲的标题、三线表、插图、题注与交叉引用、文献引用与参考文献表、代码块）
scripts/selftest.py          自测
```

## 安装

```bash
git clone https://github.com/Jonty-Zhang/word-report-skill.git
ln -s "$(pwd)/word-report-skill" ~/.agents/skills/word-report
ln -s ../../.agents/skills/word-report ~/.claude/skills/word-report
```

依赖：Python 3 + `python-docx` + `Pillow`，写公式要 [pandoc](https://pandoc.org)；自己画图时还要 `matplotlib`、`numpy` 和一种宋体字体。

## 用法

对 agent：写报告时会自动触发；也可以直接说"用 word-report 写……"。

手动检查一份文档：

```bash
python3 scripts/check_docx.py 报告.docx
python3 scripts/fit_images.py 报告.docx --inplace
```

自测：

```bash
python3 scripts/selftest.py
```
