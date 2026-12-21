<div align="center">

<img src="examples/logo.svg" width="88" height="88" alt="课设与论文助手">
<h1>course-design-paper</h1>

**课设与论文助手** — 面向中文课设、实验报告与学位论文的 **Agent Skill + Python CLI**<br>
把 Markdown 初稿排成**可编辑的规范 Word**，交稿前逐项核对**引文、实验数据、原生公式与学校格式**。

[![持续集成](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg)](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml)
[![最新发行版](https://img.shields.io/github/v/release/duktig06/course-design-paper)](https://github.com/duktig06/course-design-paper/releases/latest)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-164365)](references/runtime.md)
[![MIT 许可证](https://img.shields.io/badge/license-MIT-237852)](LICENSE)

[**宣传展示页**](https://duktig06.github.io/course-design-paper/) · [**快速开始**](#快速开始) · [**网页 AI 试用**](web-ai-prompt.md) · [使用指南](user-guide.md) · [更新日志](CHANGELOG.md) · [参与贡献](CONTRIBUTING.md)

<img src="examples/demo.gif" width="860" alt="13 秒演示：运行完整示例、生成带开放式三线表的 Word 正文，并输出 10 项通过、0 项未通过、1 项待人工确认的逐项验收报告。">

[放大动图](examples/demo.gif) · [样例数据](examples/complete.json) · [Word 正文实拍](examples/preview.png) · [完整验收报告](examples/compliance-report.md)

</div>

> 上图实测：运行 `examples/complete.json`，输出 **3 页可编辑 Word**（封面 + 目录 + 开放式三线表正文）与逐项验收报告：**10 项通过、0 项未通过、2 项不适用、1 项提示确认是否换用学校原封面**。

## 为什么用它

普通大模型擅长写段落，但一到真实的课程设计与毕业论文交稿，往往在**引文核实、公式三线表、多节页码与学校模板**上反复返工。`course-design-paper` 把写作约束、证据核查与 Word 排版做成可验证的工程闭环：

| 常见交稿痛点 | 普通 AI 对话 | `course-design-paper` |
| --- | --- | --- |
| **文献与数据核实** | 容易编造题录、正文与文末编号错位 | **Fail-Closed 门禁**：缺依据自动拦截定稿，只输出 `draft.docx` 与缺口清单；GB/T 7714 双向对账 |
| **Word 排版与公式** | 导出样式错乱、公式变图片、三线表多余横线 | **纯 Python 原生生成**：LaTeX 转 Word 原生 OMML 公式、开放式三线表、摘要罗马/正文阿拉伯多节页码 |
| **适配本校模板** | 手动逐段调格式，容易改坏学校封面与评审表 | **三层解耦架构**：一键提取本校 `.docx` 排版规则，`--keep-front` 无损保留学校官方封面与声明页 |
| **按导师批注改稿** | 整段重写丢失批注位置，无法核对改了什么 | **原件只读 + 原生修订**：在副本写入 Word 修订痕迹（Track Changes），输出修改对照表 |
| **交稿前终检** | 靠肉眼翻页，漏查页边距、孤立标题和占位符 | **逐项格式验收报告**：对照规范给出每项通过/未通过/待人工复核清单，支持 LibreOffice 逐页预览 |

```mermaid
flowchart LR
    A["初稿 / Markdown<br/>学校模板 / 文献库 / 实验数据"] --> B["证据门禁 & 引文对账<br/>GB/T 7714 · 6 种格式 · 数据绑定"]
    B --> C["原生 Word 排版引擎<br/>OMML 公式 · 三线表 · 多节页码 · 保留封面"]
    C --> D["可编辑 report.docx<br/>+ 逐项验收报告.md + 分页预览图"]
```

## 核心能力

- **套用任意高校格式**：内置 5 套公开规则预设（`gb-thesis` 及 4 套高校参考预设），也可用 `extract` 从任意学校 `.docx` 模板提取页边距、字体、行距与页眉；用 `--keep-front` / `--keep-back` 在副本中无损保留学校官方封面、诚信声明与末页评审表。
- **可编辑原生公式与三线表**：免 Pandoc 将常见 LaTeX 公式（含多行对齐 `aligned`、分段函数 `cases`、数学字体等）转为 Word 原生可编辑 OMML 公式，并无损保留源码以便反查；自动生成开放式三线表与七项排版防御（图文绑定、长表重复表头、防页尾孤立标题等）。
- **个人文献库与 6 种引文格式**：支持 BibTeX / RIS / EndNote / 知网格式导入，自动识别预印本与正式发表版重复题录，支持 `gbt2015`、`gbt2025`、`gbt-ay`、`apa7`、`ieee`、`mla9` 一键切换，以及章节/段落级反向引用查询。
- **实验数据绑定与防胡编拦截**：正文 `{{metric}}` 与表格直接绑定本地 JSON / CSV 实验结果并校验 SHA-256，数据更新时自动提醒复核；论点缺少可查依据时 Fail-Closed 拦截定稿。
- **导师批注原生修订闭环**：只读原稿扫描批注线程，在副本中按段内安全区段写入 Word 原生修订痕迹，不破坏原有引文域、脚注和超链接。
- **跨端平滑降级（Tier 0–3）**：本地生成与检查完全离线运行，无需模型 API 密钥；不想装任何本地软件时，可直接复制 [网页 AI 通用提示词](web-ai-prompt.md) 在 DeepSeek、Kimi、豆包、ChatGPT 中使用。

## 快速开始

可作为 **Agent Skill** 接入本地 AI 编程工具，也可作为独立 **Python CLI** 运行。已有 Word 初稿可直接跳转[检查现稿](#检查现稿)。

### 1. 命令行 30 秒跑通完整示例

准备 Git 和 Python 3.10+，在 macOS 或 Linux 终端运行（已进入源码目录可跳过前两行）：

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

下文命令中的 `python3` 同样替换为 `py -3`。

</details>

结果保存在 **`../demo-final/`**。打开其中的 `验收报告.md`，再查看终端输出中 `output_docx` 指向的 Word 文件（再次构建请换一个新的输出目录）。

- 装有 LibreOffice 和中文字体时，完整示例生成 `report.docx`、`check.pdf` 和逐页预览图。
- 缺少分页环境时，示例生成 `draft.docx`，请在 Word 或 WPS 中“更新整个目录”并逐页复核页码。

<details>
<summary><strong>环境配置、环境变量与可选依赖</strong></summary>

`setup` 会创建或复用 `.venv`，安装 [Python 依赖](scripts/requirements.txt)，并用合成文档自检。用 `python3 scripts/run.py setup --check` 查看当前能力层级（Tier 0–3）。使用[发行包](https://github.com/duktig06/course-design-paper/releases/latest)时请以包内说明为准，版本差异见[更新日志](CHANGELOG.md)。

- 可用 `CDP_PYTHON` 指定优先使用的 Python 解释器，用 `SOFFICE` 指定 LibreOffice 可执行文件路径。
- 读取 Excel 评分表时，在安装命令后加 `--with-excel`。仅网站截图功能需要 Node.js 18+ 和 Playwright。详见[运行条件](references/runtime.md)。

</details>

### 2. 接入本地 AI 客户端（Agent Skill）

把完整源码放入对应客户端的技能目录，确认目录下直接包含 [SKILL.md](SKILL.md) 和 `scripts/`，重开会话即可自然语言调用：

| 客户端 | 推荐技能目录 |
| --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` |
| **Claude Code** | `~/.claude/skills/course-design-paper/` |
| **Cursor（项目级）** | `.cursor/skills/course-design-paper/` |
| **OpenCode / Gemini CLI** | `~/.opencode/skills/course-design-paper/` 或 `~/.gemini/skills/course-design-paper/` |

示例对话指令：

> 请用 course-design-paper 检查我的初稿和学院模板。先列出模板与任务书冲突的地方，再在副本中排版并保留原封面。核对文献编号和表格里的实验数据，交付可编辑的 Word、验收报告和待确认事项。

### 3. 零安装体验（网页 AI）

不想配置本地环境？直接打开并复制 [web-ai-prompt.md](web-ai-prompt.md)，粘贴到 DeepSeek、Kimi、豆包、ChatGPT 或 Claude 网页版，即可获得同款的选题收窄、证据核对与降 AI 味审校规范。

## 检查现稿与常用命令

已有 Word 或 Markdown 初稿时，将路径替换为自己的文件即可直接核查：

```sh
python3 scripts/run.py check "../论文初稿.docx" --summary
python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015
```

| 你想做什么 | 在源码目录运行 |
| --- | --- |
| 提取本校模板的排版规则 | `python3 scripts/run.py extract "../学校模板.docx" --output ../rules.json` |
| 把 Markdown 导入为草稿 | `python3 scripts/run.py init --from-md ../paper.md --preset gb-thesis --no-cover --output ../paper.json` |
| 预检不支持或写错的 LaTeX 公式 | `python3 scripts/run.py formula check ../paper.json` |
| 将 BibTeX 导入个人文献库 | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| 查找每条文献被引用的章节位置 | `python3 scripts/run.py cite backlinks ../paper.json` |

<details>
<summary><strong>进阶体验：触发防胡编拦截 & 保留学校原封面（--keep-front）</strong></summary>

[examples/quickstart.md](examples/quickstart.md) 包含结论但缺少推导依据，可用它实测 Fail-Closed 拦截：

```sh
python3 scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../draft.json
python3 scripts/run.py build ../draft.json --out ../demo-draft
```

第二条命令预期返回 `ok: false` 和非零退出码。按 `blocking_errors` 和 `next_actions` 补齐依据，可参考[完整样例](examples/complete.json)的 `claims`。

若要无损保留学校官方封面和声明页，先确认模板规则并核对 `paper.json` 中的正文、文献和证据，再运行：

```sh
python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front
```

`--keep-front` 复制模板前置页。PDF 和验收报告针对**合并前的正文**，合并副本另做 OOXML 结构检查；请在最终副本中更新域，并复核分节、页码与签署页。

</details>

## 文档导航与学术诚信提醒

[使用指南](user-guide.md) · [学校预设](references/presets.md) · [引文与文献库](references/citation.md) · [数据绑定与生成接口](references/tools.md) · [公式与导师批注修订](references/workbench.md) · [验收清单](references/quality.md)

- **来源与事实由作者负责**：工具负责检查依据是否齐全、题录能否对应、格式是否达标；原文是否真正支持结论、实验数据是否真实以及课程允许的 AI 使用范围，仍需作者自行核实并遵守院系规定。
- **引文核查范围**：覆盖 GB/T 7714-2015/2025 常见著录问题，支持 APA 7 与 IEEE 正文引文与题录对应关系检查；具体标点、同名作者、页码及 MLA 体例请按院系细则复核。
- **隐私与离线优先**：本地生成与检查默认完全离线运行。仅主动调用 `cite verify-online` 或 `evidence.py doi` 时才会向外发送题名或 DOI。使用在线 Agent 前请阅读[安全说明](SECURITY.md)。

## 反馈与贡献

欢迎通过 [GitHub Issues](https://github.com/duktig06/course-design-paper/issues) 反馈问题（请附环境信息和脱敏合成样例，**切勿上传真实论文、个人信息或学校模板原件**）。也欢迎提交 Bug 修复、文档改进或公开的高校格式预设，提交 PR 前请先阅读[贡献指南](CONTRIBUTING.md)。

本项目采用 [MIT 许可证](LICENSE)。感谢贡献者，以及 [python-docx](https://github.com/python-openxml/python-docx)、[LibreOffice](https://www.libreoffice.org/) 和 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) 等开源项目。

---

**English** · An open-source Agent Skill & standalone Python CLI for Chinese coursework, lab reports, and university theses. Convert Markdown into editable `.docx` with native OMML equations, three-line tables, GB/T 7714 citation auditing, university template preservation, and an item-by-item compliance report.
