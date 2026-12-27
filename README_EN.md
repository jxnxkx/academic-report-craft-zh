# Academic Report Craft

[中文](README.md) | English

Agent Skills for writing Chinese academic documents with Claude Code or Codex: thesis proposals (开题报告), theses, project reports, competition reports, and software manuals for Chinese software copyright registration (软著).

This is a personal collection of writing and formatting habits gathered while working on a thesis proposal and thesis. It is a learning project and will keep changing.

The rules were distilled from real work: a sentence-by-sentence revision of a submitted competition report, and the writing, formatting and figure work for several thesis proposals. Each rule states its reason; see the [design rationale](skills/chinese-engineering-report-style/references/design-rationale.md) (in Chinese).

## Skills

| Skill | Scope |
| --- | --- |
| [chinese-engineering-report-style](skills/chinese-engineering-report-style/SKILL.md) | What to write and how: paragraph tasks, consistent terms, boundaries between method and results, figure references, equation layout, italic/upright symbols, simplified GB/T 7714 references |
| [software-copyright-docs](skills/software-copyright-docs/SKILL.md) | Materials for software copyright registration in China: design and user manuals in plain Chinese, figure numbering and page gaps, source code deposits and the application form, with a read-only audit script |
| [typora-markdown-conventions](skills/typora-markdown-conventions/SKILL.md) | Markdown semantics for Typora and exported PDF (math vs. code markup), with an audit script |
| [academic-figure-review](skills/academic-figure-review/SKILL.md) | Check diagrams for ambiguous computations, misleading examples, data fidelity and visual alignment. See [worked examples](skills/academic-figure-review/references/reading-tests.md). |
| [word-office-automation](skills/word-office-automation/SKILL.md) | Driving Word from PowerShell: sentence-level replacement that keeps super/subscripts, converting Word equations and inline variables to MathType, line spacing, PDF checks, and re-typesetting program-generated figures in SimSun + Times New Roman |
| [visio-automation](skills/visio-automation/SKILL.md) | Draw, edit and check editable Visio diagrams through COM. **Draw** flowcharts, roadmaps and method figures, or rebuild them from Mermaid, draw.io or a screenshot. **Edit** an existing drawing with a backup, changing only what was asked and keeping manual placement. **Check** connections against the method, and [alignment and gaps](skills/visio-automation/references/visual-alignment.md), fonts and line weights without changing the file |

The first four work across platforms. Figure review can start from screenshots, PDFs or a description. Editing live Word and Visio documents requires Windows and the corresponding desktop applications. MathType is only needed for MathType conversions.

- [Check what the evidence supports](skills/chinese-engineering-report-style/references/argument-consistency.md) for each contribution, including citation placement in an outline.
- [Check editable Word drafts](skills/word-office-automation/references/editable-drafts.md) for spacing and style changes after pressing Enter.
- [Edit an existing drawing](skills/visio-automation/references/incremental-maintenance.md) without losing manual changes, or start from the [layout standard for method figures](skills/visio-automation/references/academic-framework-figures.md).
- [Trace a diagram to its inputs](skills/visio-automation/references/figure-semantics.md) and [inspect a snapshot](skills/visio-automation/references/geometry-audit.md) for style differences and connector offsets.

- [Prepare a registration](skills/software-copyright-docs/references/filing.md): required files, form fields, steps and deadlines, with dated sources.

## Install

Claude Code plugin:

```text
/plugin marketplace add jxnxkx/academic-report-craft-zh
/plugin install academic-report-craft-zh
```

Or copy folders from `skills/` into `~/.claude/skills/` (Claude Code) or `~/.codex/skills/` (Codex). visio-automation keeps the upstream script path `$env:USERPROFILE\.codex\skills\visio-automation\scripts\…`; under Claude Code, replace `.codex\skills` with `.claude\skills`.

## Script checks

Run from the repository root in PowerShell with Python 3. The Markdown, manual audit and snapshot tests work offline. Auditing a PDF needs PyMuPDF. The alignment test creates and closes a temporary drawing in desktop Visio.

```powershell
python -m unittest discover -s tests -p "test_*.py"
& ./tests/test_figure_geometry.ps1
# Windows with desktop Visio only
& ./tests/visio-alignment.ps1
```

## Credits and license

- visio-automation is adapted from [renzo1031/visio-automation-skill](https://github.com/renzo1031/visio-automation-skill) (MIT). Changes are listed in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md); the original license is kept at `skills/visio-automation/LICENSE-upstream.txt`.
- The registration requirements in software-copyright-docs follow the public guides of the [Copyright Protection Center of China](https://www.ccopyright.com.cn/). Practical notes are summarized from a [tutorial by lf619](https://linux.do/t/topic/2756623) on LINUX DO.
- Released under the [MIT License](LICENSE).

These are writing and formatting preferences, not institutional or national requirements. A school template or supervisor's instructions take precedence.
