<div align="center">

<img src="examples/banner.png" width="880" alt="course-design-paper · 课设与论文助手，支持课设源码实测、截图入稿和 Word 排版验收">

<p><strong>把课设运行结果写进可编辑的 Word 文档，交稿前逐项核对格式、引文和数据。</strong><br>
适用于中文课程设计、实验报告与学位论文。可以交给本地 Agent 操作，也可以用 Python 离线排版。</p>

<p>
  <a href="#quickstart"><strong>快速开始</strong></a> ·
  <a href="#preview">输出示例</a> ·
  <a href="#capture">截图入稿</a> ·
  <a href="#features">核心能力</a> ·
  <a href="#commands">命令速查</a> ·
  <a href="#prompts">对话指令</a> ·
  <a href="#presets">高校模板</a> ·
  <a href="#faq">常见问题</a>
</p>

<p>
  <a href="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml"><img src="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg" alt="持续集成"></a>
  <a href="https://github.com/duktig06/course-design-paper/releases/latest"><img src="https://img.shields.io/github/v/release/duktig06/course-design-paper?color=164365" alt="最新发行版"></a>
  <a href="https://duktig06.github.io/course-design-paper/"><img src="https://img.shields.io/badge/%E5%9C%A8%E7%BA%BF%E5%B1%95%E7%A4%BA%E9%A1%B5-GitHub%20Pages-D94B2B" alt="在线展示页"></a>
  <a href="references/runtime.md"><img src="https://img.shields.io/badge/Python-3.10%2B-164365" alt="Python 3.10+"></a>
  <a href="SKILL.md"><img src="https://img.shields.io/badge/Agent%20Skill-%E5%A4%9A%E5%AE%A2%E6%88%B7%E7%AB%AF%E5%85%BC%E5%AE%B9-1F7A54" alt="Agent Skill"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-237852" alt="MIT 许可证"></a>
</p>

</div>

<a id="quickstart"></a>
## 快速开始

<a id="advantages"></a>

| 你想做什么 | 从这里开始 | 需要准备 |
| --- | --- | --- |
| 跑课设、截取界面、按学校模板写报告 | [安装本地 Agent 技能](#agent) | 可运行的项目、任务书或初稿、模板，以及客户端的本地执行权限 |
| 把初稿排成 Word，或检查已有论文 | [运行 Python 示例](#cli) | Git、Python 3.10+。自动分页另需 LibreOffice 和中文字体 |
| 先选题、列大纲或核对论据 | [复制网页 AI 提示词](web-ai-prompt.md) | 将提示词和脱敏材料发给网页 AI。仅用提示词无法操作本机或运行这里的脚本 |

<a id="agent"></a>
### 用本地 Agent 跑课设

从 [Releases](https://github.com/duktig06/course-design-paper/releases/latest) 下载技能压缩包，或克隆本仓库。解压后把目录命名为 `course-design-paper`，确认打开它就能看到 `SKILL.md` 和 `scripts/`。按客户端选择安装位置，随后新建对话。

| AI 客户端 | 技能安装路径 |
| --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` |
| **Claude Code** | `~/.claude/skills/course-design-paper/` |
| **Cursor（项目级）** | `<项目目录>/.cursor/skills/course-design-paper/` |
| **OpenCode / Gemini CLI** | `~/.opencode/skills/course-design-paper/` 或 `~/.gemini/skills/course-design-paper/` |

把下面的路径换成自己的文件。第一次使用时，先用测试数据跑通一个功能。

> 请用 course-design-paper 处理我的课设。项目在 `./project`，初稿是 `./draft.md`，学校模板是 `./模板.docx`。先检查启动命令和依赖，在独立副本中用测试数据运行，核对结果并遮挡敏感信息后截图。把截图放到对应章节，补上正文引用、图题、输入条件和结果分析。保留原件，交付 Word 副本与验收报告。运行失败时说明缺什么，不要补造结果。

<a id="cli"></a>
### 用 Python 生成第一份报告

以下命令运行主分支的[文件去重示例](examples/complete.json)。首次下载仓库和安装依赖通常需要联网，安装完成后可离线构建，无需模型 API 密钥。已有仓库时，从项目根目录执行最后两行。

**macOS / Linux**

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

下文的 `python3` 同样可换成 `py -3`。

</details>

**先看终端的 `ok` 和 `output_docx`，再打开 `../demo-final/验收报告.md`。** 重跑时请换一个尚不存在的输出目录，避免覆盖之前的结果。

| 运行环境 | 完整示例的输出 | 还需要做什么 |
| --- | --- | --- |
| 已装核心依赖，未启用自动分页（Tier 2） | `draft.docx`、`验收报告.md` | 在 Word 或 WPS 更新整个目录，逐页核对页码 |
| 已启用 LibreOffice、中文字体和 PDF 渲染（Tier 3） | `report.docx`、`check.pdf`、逐页 PNG、`验收报告.md` | 核对人工检查项和最终打印效果 |

用 `python3 scripts/run.py setup --check` 查看本机能力。下载发行包的用户请以包内 README 为准，主分支可能包含尚未发布的示例。[运行条件与可选依赖](references/runtime.md) · [使用指南](user-guide.md)

<a id="preview"></a>
## 输出示例

### 同样保留两条记录，去重结果就一样吗？

三条合成记录分别是「甲，红」「甲，蓝」「乙，红」。按文件名去重会保留第 1、3 条，按内容去重会保留第 1、2 条。只对比总数，就会漏掉这个差异。

<p align="center">
  <img src="examples/demo.gif" width="840" alt="13 秒演示：从文件去重示例生成 Word，查看三线表和验收报告">
</p>

快速开始使用写好推导过程的 JSON，可以直接复现左图。右图使用相同输入，增加了网页实测截图、图注、可编辑的保留率公式和三线表。两幅图均来自 LibreOffice 对生成文档的分页渲染，点击可放大。

| 基础版 · 对照两种规则 | 进阶版 · 从运行截图到论文 |
| :---: | :---: |
| [![基础版正文，列出文件名和文件内容去重时保留与排除的记录](examples/preview.png)](examples/preview.png) | [![进阶版正文，包含网页截图、图号与图注、保留率公式和三线表](examples/dedup/page.png)](examples/dedup/page.png) |
| [基础输入](examples/complete.json) · [验收报告](examples/compliance-report.md) | [网页源码](examples/dedup/index.html) · [运行截图](examples/dedup/result.png) · [进阶输入](examples/dedup/report.json) |

基础版在本次 Tier 3 环境中生成了 3 页，分别为封面、目录和正文。**10 项通过，0 项未通过，1 项待人工核查，2 项不适用。** 待核查的是学校封面与声明页。换用自己的模板或环境后，请以新报告为准。

<a id="capture"></a>
### 复现进阶版的截图和排版

**只看排版** 时，直接使用仓库随附的运行截图。下面的 `build` 读取本地图片，不会启动项目或重新截屏。

```sh
python3 scripts/run.py build examples/dedup/report.json --out ../demo-web
```

<details>
<summary><strong>自己运行网页，验证结果、重新截图并生成 Word</strong></summary>

在主分支的仓库根目录打开两个终端。准备好 Node.js 18+ 和 npm，脚本会将 Playwright 包与新截图放在仓库旁边的独立目录。以下为 macOS / Linux 命令。

**终端一** 只在本机提供[合成数据网页](examples/dedup/index.html)。完成后按 Ctrl+C 停止服务。

```sh
python3 -m http.server 8765 --bind 127.0.0.1 --directory examples/dedup
```

**终端二** 复制脚本与输入到新目录，安装浏览器后运行[截图计划](examples/dedup/plan.json)。脚本点击“运行对比”，分别检查两组记录编号，两项都匹配才保存 `result.png`。

```sh
(
  set -e
  work=$(mktemp -d ../dedup-run.XXXXXXXX)
  echo "实验目录 $work"
  cp scripts/capture.cjs examples/dedup/index.html examples/dedup/plan.json examples/dedup/report.json "$work/"
  (cd "$work" && npm init -y && npm install playwright && npx playwright install chromium)
  node "$work/capture.cjs" "$work/plan.json" "$work"
  python3 scripts/run.py build "$work/report.json" --out "$work/output"
)
```

查看实验目录里的 `result.png` 和 `output/验收报告.md`。两种规则的保留率都为 66.7%，请同时核对截图中保留的记录编号。

</details>

**换成自己的课设时**，先确认代码可信，使用独立工作副本和测试账户。按真实页面修改网址、选择器和预期结果，在 `shot` 步骤用 `mask` 指定遮挡区域，保存后再逐张复查。脚本限制普通网页请求的目标地址，无法替代运行隔离或自动识别所有隐私信息。桌面程序需要客户端能操作窗口，命令行项目可保留标准输出和退出码。[运行与截图规范](references/evidence.md)

<a id="features"></a>
## 核心能力

| 工作 | 如何处理 | 进一步了解 |
| --- | --- | --- |
| 课设插图 | 用 `figure` 关联截图、正文引用、图题、图注和分析。自动编号、按版心缩放，设置图片与图题同页 | [图表字段](references/tools.md) |
| 论点与数据核对 | 把论点关联到实测记录、推导或来源摘录。通过 `{{metric}}` 和 `from_binding` 引用 JSON / CSV，核对 SHA-256。缺少必要依据时阻止定稿 | [验收规则](references/quality.md) |
| Word 排版 | 支持的 LaTeX 公式转成可编辑的原生 OMML，无需 Pandoc。支持开放式三线表、长表重复表头、独立页码和附录编号 | [公式与排版](references/workbench.md) |
| 学校模板 | 提取纸张、页边距、行距和样式。用 `--keep-front` 或 `--keep-back` 保留学校提供的前置页或末页 | [模板与预设](references/presets.md) |
| 文献管理 | 导入 BibTeX、RIS 等题录，检查漏引、编号越界和重复版本。可切换 GB/T、APA、IEEE、MLA 等输出样式，核查范围因格式而异 | [引文与文献库](references/citation.md) |
| 导师批注 | 读取批注，在副本的可编辑区段写入 Word 原生修订和回复，保留需补证的意见，生成修改对照表 | [批注修订](references/workbench.md) |

<a id="prompts"></a>
## 常用对话指令

[运行课设并插图的指令](#agent)可直接复制。其他阶段可以从下面选一条。

**只有题目和评分表**

> 我想研究校园二手交易中的信息过期问题。请列出两个能在本学期内验证的问题，分别说明要记录哪些数据、如何判断结果、什么现象会推翻结论。

**已有初稿与学校模板**

> 请对照任务书、初稿和学院模板，先列出冲突项。排版时在副本里保留学校封面，核对正文引文与题录、表格与实验记录，最后给出可编辑 Word、验收报告和待确认事项。

**收到导师批注**

> 只读原稿，逐条列出批注及所在段落。在副本中保留 Word 修订痕迹，输出修改对照表。需要补充数据或出处的地方保留批注。

**交稿前核对引文**

> 请离线核对正文引文与文末题录，列出漏引、未引用的条目、编号乱序和重复版本，并标明需要查原文的位置。

<a id="commands"></a>
## 常用命令

在仓库根目录运行。个人稿件和学校原件请放在仓库外。导入 Markdown 后，请先检查生成的 JSON，按[输入格式](references/tools.md)补齐论据、图表和文献，再构建。

| 使用需求 | 对应命令 |
| --- | --- |
| 体检已有 Word 论文 | `python3 scripts/run.py check "../论文初稿.docx" --summary` |
| 核对 GB/T 7714 引文与文献表 | `python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015` |
| 提取本校空白模板的版式规则 | `python3 scripts/run.py extract "../学校模板.docx" --output ../rules.json` |
| 将 Markdown 导入为论文草稿 | `python3 scripts/run.py init --from-md ../paper.md --preset gb-thesis --no-cover --output ../paper.json` |
| 排版并保留学校前置页 | `python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front` |
| 预检写错或不支持的 LaTeX 公式 | `python3 scripts/run.py formula check ../paper.json` |
| 将 BibTeX 导入本地个人文献库 | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| 反查每条文献被引用的章节位置 | `python3 scripts/run.py cite backlinks ../paper.json` |
| 查看全部内置高校/国标预设 | `python3 scripts/run.py presets list` |

<a id="presets"></a>
## 高校模板与预设

`gb-thesis` 适合作为通用中文学位论文的起点。学校封面、声明页与评分表由使用者提供。请对照本届院系通知确认格式和字数要求。

<details>
<summary>查看通用预设及湖南工商大学的四个预设</summary>

| 预设 ID | 适用范围 | 核心内置规则 | 需用户自备的学校原件 |
| --- | --- | --- | --- |
| `gb-thesis` | 任意高校通用中文学位论文起点 | 独立中英文摘要罗马页码、独立目录、固定 22 磅正文、开放式三线表、附录独立编号 | 本校官方封面、诚信声明、授权书 |
| `hutb-thesis` | 湖南工商大学本科毕业论文 | A4（30/25/30/20 mm）、宋体小四固定 22 磅、黑体四号一级标题、双语摘要罗马页码、正文“第X页 共X页”、附录 `图A-1`/`表A-1`、按页圈码脚注 | 正式封面、诚信声明、授权书、AI 使用说明表 |
| `hutb-design` | 湖南工商大学本科毕业设计 | 同 `hutb-thesis`，正文下限 15000 字 | 同上 |
| `hutb-annual` | 湖南工商大学学年论文 | 宋体四号固定 24 磅、正文下限 4000 字、文献 ≥ 5 条 | 正式封面、末页空白评审表 |
| `hutb-course` | 湖南工商大学课程设计报告 | 同 `hutb-annual`，层次编号 `1.` / `1.1` / `1.1.1` | 正式封面、课程原表与评审表 |

</details>

其他学校可以用 [`extract` 命令](#commands)读取模板，核对提取结果后按[模板说明](references/presets.md)把规则写入稿件。仅传入 `--template` 和 `--keep-front` 用于保留前置页，正文样式仍需单独配置。

合并时，PDF 和验收报告对应**合并前的正文**，合并副本另做文档结构检查。打开 `output_docx` 指向的最终副本，更新域并检查分节、页码和签署页。

<a id="faq"></a>
## 常见问题

### 为什么生成了 Word，却返回 `ok: false`？

草稿可用于检查版式。若缺少依据、仍在初稿阶段或其他检查未通过，请先看 `blocking_errors` 和 `next_actions`。下面的例子刻意缺少论据，第二条命令会以非零状态退出并保留 `draft.docx`。

```sh
python3 scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../draft.json
python3 scripts/run.py build ../draft.json --out ../demo-draft
```

### 为什么只有 `draft.docx`，没有 PDF？

先检查 `ok` 和 `tier`。Tier 2 下完整示例也可以通过检查，但需要手工更新目录。已安装 LibreOffice 时，可通过 `SOFFICE` 指定可执行文件，用 `CDP_PYTHON` 指定 Python 解释器。读取 Excel 评分表可在安装命令中加 `--with-excel`。[环境排查](references/runtime.md)

### 为什么没有自动运行我的代码？

`build` 负责把结构化稿件和已有素材排成 Word。运行项目需要对应的依赖、权限和测试输入。可让本地 Agent 按[运行规范](references/evidence.md)执行，或参考[网页示例](#capture)单独采集证据。无法运行时请保留失败记录，明确哪些结果尚未验证。

### 论文会上传吗？

本地排版、模板提取和离线核对无需上传原稿。在线文献查询会发送题名或 DOI。使用在线 Agent 或网页 AI 前，请核对服务的数据处理方式，去掉个人信息、密钥和受限材料。[安全说明](SECURITY.md)

## 文档与贡献

[使用指南](user-guide.md) · [网页提示词](web-ai-prompt.md) · [写作规范](references/writing.md) · [验收要求](references/quality.md) · [更新日志](CHANGELOG.md) · [贡献指南](CONTRIBUTING.md) · [MIT 许可证](LICENSE)

文献核查覆盖 GB/T 7714-2015 和 2025 的常见问题，也支持检查 APA 7、IEEE 引文与题录的对应关系。请自行核对原文是否支持结论、实验数据是否真实，并遵守院系对 AI 使用的要求。

欢迎通过 [GitHub Issues](https://github.com/duktig06/course-design-paper/issues) 反馈问题。请附上系统、Python 版本、运行命令和脱敏的最小示例，避免上传真实论文、学校模板原件或个人信息。

感谢 [python-docx](https://github.com/python-openxml/python-docx)、[LibreOffice](https://www.libreoffice.org/) 和 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) 等开源项目。

**English summary** · An Agent Skill and offline Python toolkit for Chinese coursework, lab reports and theses. Build editable Word documents with native equations, numbered figures and three-line tables. Check citations, evidence and formatting before submission. The [web example](#capture) shows how to capture a local experiment with Playwright and include the result in a report.
