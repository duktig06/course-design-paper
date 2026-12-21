<div align="center">

<img src="examples/logo.svg" width="88" height="88" alt="课设与论文助手">
<h1>course-design-paper</h1>

**课设与论文助手** 面向写中文课设、实验报告和学位论文的学生。<br>
把 Markdown 初稿排成可编辑的 Word，交稿前逐项核对引文、实验数据和格式。

[![持续集成](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg)](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml)
[![最新发行版](https://img.shields.io/github/v/release/duktig06/course-design-paper)](https://github.com/duktig06/course-design-paper/releases/latest)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-164365)](references/runtime.md)
[![MIT 许可证](https://img.shields.io/badge/license-MIT-237852)](LICENSE)

[**快速开始**](#快速开始) · [网页 AI 试用](web-ai-prompt.md) · [使用指南](user-guide.md) · [参与贡献](CONTRIBUTING.md)

<img src="examples/demo.gif" width="860" alt="13 秒演示。构建示例，查看 Word 中的三线表，再核对 10 项通过和 1 项待确认的验收结果。">

[放大动图](examples/demo.gif)　[样例数据](examples/complete.json)　[Word 正文](examples/preview.png)　[验收报告](examples/compliance-report.md)

</div>

**两种去重方法都留下两条记录，为什么结果不同？** Word 表 1 列出了各自排除的记录。示例文档共 3 页，验收时 10 项通过、0 项未通过、2 项不适用，另 1 项需确认是否换用学校封面。

## 快速开始

可作为 **Agent Skill** 使用，也可独立运行 **Python CLI**。本地生成和检查无需模型 API 密钥。已有 Word 可以直接[检查现稿](#检查现稿)。

准备 Git 和 Python 3.10+。在 macOS 或 Linux 终端运行以下命令。已进入源码目录可跳过前两行。使用[发行包](https://github.com/duktig06/course-design-paper/releases/latest)时请以包内说明为准，功能差异见[更新日志](CHANGELOG.md)。

```sh
git clone https://github.com/duktig06/course-design-paper.git
cd course-design-paper
python3 scripts/run.py setup --install --venv .venv --verify
python3 scripts/run.py build examples/complete.json --out ../demo-final
```

<details>
<summary><strong>Windows PowerShell 命令</strong></summary>

```powershell
git clone https://github.com/duktig06/course-design-paper.git
cd course-design-paper
py -3 scripts/run.py setup --install --venv .venv --verify
py -3 scripts/run.py build examples/complete.json --out ../demo-final
```

下文命令中的 `python3` 同样换成 `py -3`。

</details>

结果保存在 **`../demo-final/`**。打开其中的 `验收报告.md`，再查看终端输出中 `output_docx` 指向的 Word 文件。再次构建时请换一个新的输出目录。

- 装有 LibreOffice 和中文字体时，完整示例会生成 `report.docx`、`check.pdf` 和逐页预览图。
- 缺少分页环境时，示例生成 `draft.docx`。请在 Word 或 WPS 中更新整个目录，逐页复核页码。

<details>
<summary><strong>安装依赖、环境变量与可选功能</strong></summary>

`setup` 会创建或复用 `.venv`，安装 [Python 依赖](scripts/requirements.txt)，再用合成文档自检。首次安装可能联网。用 `python3 scripts/run.py setup --check` 查看当前环境。

- 可用 `CDP_PYTHON` 指定优先使用的 Python 解释器，用 `SOFFICE` 指定 LibreOffice 可执行文件路径。
- 读取 Excel 评分表时，在安装命令后加 `--with-excel`。仅网站截图功能需要 Node.js 18+ 和 Playwright。详见[运行条件](references/runtime.md)。

</details>

<details>
<summary><strong>接入 Codex、Claude Code 或 Cursor</strong></summary>

把完整源码放入对应目录，确认目录下直接包含 [SKILL.md](SKILL.md) 和 `scripts/`，再打开新会话。

| 客户端 | 技能目录 |
| --- | --- |
| Codex | `~/.agents/skills/course-design-paper/` |
| Claude Code | `~/.claude/skills/course-design-paper/` |
| Cursor 项目 | `.cursor/skills/course-design-paper/` |

> 请用 course-design-paper 检查我的初稿和学院模板。先列出模板与任务书冲突的地方，再在副本中排版，保留原封面。核对文献编号和表格里的实验数据，交付可编辑的 Word、验收报告和待确认事项。

</details>

## 能帮你做什么

- **套用学校格式**，从模板提取页边距和段落样式，或选用内置预设，在副本中保留学校封面。
- **生成可编辑的公式和三线表**，将支持的 LaTeX 公式转成 Word 原生公式。
- **核对引文**，导入 BibTeX、查找重复题录，反查每条文献在哪些章节被引用。
- **同步实验数据**，让正文数值和表格读取同一份 JSON 或 CSV，数据变更时提示复核。
- **检查交稿文件**，列出格式偏差、缺失依据、残留批注和占位符。

## 检查现稿

把文件名替换成自己的路径。下面两条命令分别检查 Word 文档和 GB/T 7714 引文。

```sh
python3 scripts/run.py check "../论文初稿.docx" --summary
python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015
```

| 你想做什么 | 在源码目录运行 |
| --- | --- |
| 提取学校模板的排版规则 | `python3 scripts/run.py extract "../学校模板.docx" --output ../rules.json` |
| 把 Markdown 导入为草稿 | `python3 scripts/run.py init --from-md ../paper.md --preset gb-thesis --no-cover --output ../paper.json` |
| 找出不支持的公式 | `python3 scripts/run.py formula check ../paper.json` |
| 将 BibTeX 导入个人文献库 | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| 查找文献被引用的位置 | `python3 scripts/run.py cite backlinks ../paper.json` |

<details>
<summary><strong>草稿缺少依据，或者需要保留学校原封面？</strong></summary>

[这份 Markdown](examples/quickstart.md) 有结论，缺少推导依据。可以用它试一次检查。

```sh
python3 scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../draft.json
python3 scripts/run.py build ../draft.json --out ../demo-draft
```

第二条命令预期返回 `ok: false` 和非零退出码。按 `blocking_errors` 和 `next_actions` 补齐依据，可参考[完整样例](examples/complete.json)的 `claims`。

若要保留学校封面，请先确认并应用模板规则，核对 `paper.json` 中的正文、文献和证据，再运行下面的命令。

```sh
python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front
```

`--keep-front` 复制模板前置页。PDF 和验收报告针对**合并前的正文**，合并副本另做结构检查。请在最终副本更新域，复核分节、页码和签署页。

</details>

## 文档与交稿提醒

[使用指南](user-guide.md) · [学校预设](references/presets.md) · [引文与文献库](references/citation.md) · [数据绑定](references/tools.md) · [公式与修订](references/workbench.md) · [验收清单](references/quality.md)

- **来源与事实**需要作者确认。工具可以检查依据是否齐全、题录能否对应，原文是否支持结论、实验是否真实以及课程允许怎样使用 AI，仍需自行核实。
- **引文检查**覆盖 GB/T 7714 常见著录问题。对 APA 和 IEEE 稿件，工具可核对引文与题录的对应关系。具体标点、同名作者、页码及 MLA 引文请按院系要求复核。
- **本地生成与检查**可离线运行。主动运行 `cite verify-online` 或 `evidence.py doi` 会发送题名或 DOI。使用在线 Agent 前请阅读[安全说明](SECURITY.md)。

## 反馈与贡献

通过 [GitHub Issues](https://github.com/duktig06/course-design-paper/issues) 联系维护者，请附环境信息和合成复现样例。欢迎提交修复、文档改进和公开的高校格式预设。提交 PR 前请阅读[贡献指南](CONTRIBUTING.md)中的代码风格与测试步骤。请勿上传真实论文、个人信息或学校模板原件。

本项目采用 [MIT 许可证](LICENSE)。感谢贡献者，以及 [python-docx](https://github.com/python-openxml/python-docx)、[LibreOffice](https://www.libreoffice.org/) 和 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) 等开源项目。

**English** · An Agent Skill and standalone Python CLI for Chinese coursework, lab reports and theses. Turn Markdown into editable Word documents and check citations, data and formatting before submission.
