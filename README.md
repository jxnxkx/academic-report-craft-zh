# Academic Report Craft

中文 | [English](README_EN.md)

这是一组写中文学术报告用的 Agent Skills，适用于 Claude Code 和 Codex，可以用来写开题报告、学位论文、项目报告、竞赛报告，以及软件著作权（软著）登记用的说明书。

这是我写开题报告和学位论文时整理的写作与排版习惯，算是一份学习成果，会随使用持续更新。

它们来自真实的写作过程：一份竞赛项目报告的逐句修改、几份开题报告的写作、排版和改图。每条规则都写了理由，规则来由见 [设计依据](skills/chinese-engineering-report-style/references/design-rationale.md)。

## 包含的 Skill

| Skill | 管什么 | 典型用法 |
| --- | --- | --- |
| [chinese-engineering-report-style](skills/chinese-engineering-report-style/SKILL.md) | 写什么、怎么写：段落任务、术语统一、方法与实验的叙述边界、图表引用、公式排法、符号正斜体、GB/T 7714 简化著录 | “按这个风格逐句润色第三节”“把实验描述改得像人话” |
| [software-copyright-docs](skills/software-copyright-docs/SKILL.md) | 软著材料：概要设计说明书和使用说明书的写法、图表与页面空白、源程序材料、申请表和提交流程，附只读检查脚本 | “这份说明书不说人话，对着源码改一遍”“图前面空了一大片，调一下” |
| [typora-markdown-conventions](skills/typora-markdown-conventions/SKILL.md) | Markdown 在 Typora 和导出的 PDF 中的写法：数学用 `$…$`，代码标识用反引号，附检查脚本 | 写给导师看、要打印的讨论稿 |
| [academic-figure-review](skills/academic-figure-review/SKILL.md) | 审查科研图的计算关系、示例、图文证据和对齐 | “两路输入会被误读吗？”“这几个例子足以说明筛选机制吗？” |
| [word-office-automation](skills/word-office-automation/SKILL.md) | 用 PowerShell 驱动 Word：按句替换而保留上下标、Word 公式和行内变量转 MathType、行距、导出 PDF 逐页核对；把程序生成的图重排为宋体加 Times New Roman | “全文公式改成 MathType”“图里的字一看就是 AI 生成的，改掉” |
| [visio-automation](skills/visio-automation/SKILL.md) | 用 Visio COM 画图、改图和核对，成品是可编辑的 `.vsdx`。**画新图**：流程图、技术路线图和论文方法框架图，也可以由 Mermaid、draw.io 或截图重建。**改旧图**：先备份，只改指定的地方，保留手调过的位置。**核对**：连线是否符合方法和公式，同类图形的对齐、间距、字体和线宽是否一致 | “把我手调过的图理直，别重画”“这条线该从哪个分支引出？”“这一排框的间距一样吗？” |

前四个可跨平台使用。审图可以直接提供截图、PDF 或图形描述。操作 Word 和 Visio 文档需要 Windows 及对应的桌面应用，转换 MathType 公式时才需要 MathType。

## 按问题查找

- “这几个创新点分别做了什么实验？查到的文献该放在哪一句？”见[问题、方法和证据的对应关系](skills/chinese-engineering-report-style/references/argument-consistency.md)。
- “我还要在这个文档里写，为什么一回车间距就变了？”见[手稿的续写与检查](skills/word-office-automation/references/editable-drafts.md)。
- “这两条线分别画到哪里？”见[从方法到图中的连线](skills/visio-automation/references/figure-semantics.md)。要核对端点、字号和颜色，可用[快照检查](skills/visio-automation/references/geometry-audit.md)。

- “图是我手工调过的，怎么只改几处？”见[在现有图上修改](skills/visio-automation/references/incremental-maintenance.md)。画新的方法框架图时，见[论文框架图的版式](skills/visio-automation/references/academic-framework-figures.md)。
- “软著要交哪些材料？申请表每一栏写多少字？”见[登记材料与填报](skills/software-copyright-docs/references/filing.md)。
- “说明书的定义里堆了一串参数，怎么改？”见[说明书写法](skills/software-copyright-docs/references/manual-writing.md)。

## 一些默认规则

- 引用图写“如图 8 所示”，不在句中夹“（图 8）”；引用号紧跟它的出处。
- 数值范围写“至”，表格外不用破折号连接概念。
- 引出独立公式的句子以冒号结束；两行公式尽量拆开，递进关系的两式之间用“其中”说明推导。
- 变量斜体；数字、单位、缩写、说明性下标正体；拉丁和希腊字母用 Times New Roman。
- 续写手稿沿用现有格式。含行内公式的排版稿若模板允许，可用 20 磅固定行距，需检查上下标有无截断。
- 程序画的图交付前改为宋体加 Times New Roman、小五号，数据不动。
- 探索性的工程细节（文件名、排障过程）不进正文。

前后对照的例子见 [examples/before-after.md](examples/before-after.md)。

审图示例见[汇合歧义与筛选反例](skills/academic-figure-review/references/reading-tests.md)。只想量 Visio 中几组框的中心和净空时，见[只读测量](skills/visio-automation/references/visual-alignment.md)。

## 安装

**Claude Code（插件方式）：**

```text
/plugin marketplace add jxnxkx/academic-report-craft-zh
/plugin install academic-report-craft-zh
```

**手动复制：**把 `skills/` 下需要的文件夹复制到：

- Claude Code：`~/.claude/skills/`（全局）或项目内的 `.claude/skills/`
- Codex：`~/.codex/skills/`

visio-automation 的说明里，脚本路径沿用上游写法 `$env:USERPROFILE\.codex\skills\visio-automation\scripts\…`。装在 Claude Code 下时，把 `.codex\skills` 换成 `.claude\skills`。

## 使用前提

- word-office-automation：Windows PowerShell 5.1、Microsoft Word、MathType（转换公式时）、Python 3.11 以上（`matplotlib`、`numpy`、`Pillow`）、poppler（核对 PDF 时）。
- visio-automation：Microsoft Visio（桌面版）。核对已保存的快照时只需要 PowerShell。
- typora-markdown-conventions 的检查脚本：Python 3。
- software-copyright-docs 的检查脚本：Python 3.9 以上，检查 PDF 时需要 PyMuPDF。

## 检查脚本

在仓库根目录用 PowerShell 运行。第一条运行 Markdown 和说明书检查脚本的测试，第二条检查 Visio 快照，均可离线运行。最后一条在 Windows 桌面版 Visio 中新建临时图，验证对齐与间距。

```powershell
python -m unittest discover -s tests -p "test_*.py"
& ./tests/test_figure_geometry.ps1
# 仅在已安装桌面版 Visio 的 Windows 上运行
& ./tests/visio-alignment.ps1
```

## 致谢与许可

- visio-automation 改编自 [renzo1031/visio-automation-skill](https://github.com/renzo1031/visio-automation-skill)（MIT）。改动内容见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)，原许可证见 `skills/visio-automation/LICENSE-upstream.txt`。
- software-copyright-docs 的登记要求依据[中国版权保护中心](https://www.ccopyright.com.cn/)的公开说明，办理经验整理自 lf619 在 LINUX DO 发表的[软著申请指北](https://linux.do/t/topic/2756623)。逐项来源见[登记材料与填报](skills/software-copyright-docs/references/filing.md#来源)。
- 本仓库以 [MIT 许可证](LICENSE) 发布。

这些规则反映的是一种写作和排版偏好，不是学校或标准的强制要求。所在单位的模板和导师的要求优先。
