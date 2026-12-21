<div align="center">

<img src="examples/banner.jpg" alt="课设与论文助手 — Word 排版 · 引文核对 · 格式验收" width="100%" />

<br />

# 课设与论文助手（course-design-paper）

**把中文课设与论文从「反复调格式、担心漏引胡编」，变成「可核查、可编辑、逐项验收」的工程化工作流。**

[![跨平台检查](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg)](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml)
[![最新版本](https://img.shields.io/github/v/release/duktig06/course-design-paper?style=flat-square&color=0f2942)](https://github.com/duktig06/course-design-paper/releases/latest)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB?style=flat-square&logo=python&logoColor=white)](references/runtime.md)
[![Agent Skills](https://img.shields.io/badge/Agent_Skills-Codex_%7C_Claude_%7C_Cursor_%7C_Antigravity-c84b31?style=flat-square)](SKILL.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-2ea44f?style=flat-square)](LICENSE)
[![PRs Welcome](https://img.shields.io/badge/PRs-welcome-brightgreen?style=flat-square)](CONTRIBUTING.md)

[下载 v1.0.0 安装包](https://github.com/duktig06/course-design-paper/releases/download/v1.0.0/course-design-paper-v1.0.0.zip) ·
[痛点对比](#为什么用这个-skill) ·
[工作流架构](#工作流与三层架构) ·
[实测效果](#实测效果预览) ·
[快速开始](#快速开始) ·
[提问模板](#在-agent-中怎么用高频提问模板) ·
[命令速查](#常用命令速查) ·
[完整说明](使用说明.md)

</div>

---

## 为什么用这个 Skill？

直接让通用 AI「帮我写一篇论文」，往往会遇到**瞎编文献、Word 格式崩坏、三线表带虚线、目录页码对不上、导师批注改乱原文**等问题。本 Skill 把中文学术写作与高校排版拆解成可独立运行、可自动验收的工程流水线：

| 常见痛点 | 普通 AI 对话 | 课设与论文助手（本 Skill） |
| --- | --- | --- |
| **编造数据与文献** | 容易生成不存在的 DOI、假页码或无依据结论 | **Fail-Closed 证据拦截**：论点须绑定原文摘录、源码或实测记录，缺依据自动拦截定稿 |
| **Word 排版返工** | 只给纯文本或假格式，三线表、公式、页眉全靠手调 | **原生可编辑 `.docx`**：真三线表、LaTeX 转原生 OMML 公式、多节罗马/阿拉伯页码、圈码脚注、自动目录域 |
| **学校模板与封面** | 不敢套用校徽原表，或直接覆盖破坏原封面 | **三层解耦架构**：一键 `extract` 提取任意高校模板格式，并用 `--keep-front`/`--keep-back` 无损保留学校原封面与评审表 |
| **GB/T 7714 引文对账** | 改稿后正文编号和文末参考文献经常对不上 | **双向自动对账**：支持 GB/T 7714-2015/2025、顺序编码与著者-出版年制，自动揪出漏引、多引、乱序与重复条目 |
| **按导师批注改稿** | 直接覆盖原稿，看不出改了哪里、哪些待补材料 | **原生修订闭环**：原件只读，在副本中写入 Word `<w:del>`/`<w:ins>` 修订痕迹与批注，同步输出 Markdown 修改对照表 |
| **交稿前心里没底** | 不知道还差哪条格式规范没达标 | **逐项 `验收报告.md`**：自动比对规范要求与实测结果，明确标注 `PASS / FAIL / MANUAL`；配 LibreOffice 可渲染 PDF 与逐页预览 |

> [!TIP]
> **零门槛平滑降级（Tier 0–3）**：没有 Python 或不想装软件？直接复制 [网页 AI 通用提示词](网页AI通用提示词.md) 就能在豆包 / DeepSeek / Kimi / ChatGPT 网页版按 Tier 0 产出规范大纲、证据清单与手工排版步骤；有本地 Agent 与 Python 时自动解锁完整 Word 自动化与分页验收。

---

## 工作流与三层架构

本仓库严格遵循**通用引擎 / 公开格式规则 / 用户自备素材**三层解耦设计，公开包绝不包含任何校徽、学校原表或个人隐私文件：

```mermaid
flowchart LR
    A["输入材料<br/>任务书 / Markdown / 高校模板"] --> B["内容与规范核查<br/>证据绑定 · GB/T 7714 对账 · 文风体检"]
    B --> C["Word 引擎与规则层<br/>内置预设 / extract 提取规则<br/>三线表 · OMML 公式 · 多节页码"]
    C --> D["用户素材无损融合<br/>--keep-front 原封面/声明页<br/>--keep-back 末页评审表"]
    D --> E{"质量门禁<br/>check_all + 分页渲染"}
    E -->|全部通过| F["交付 report.docx<br/>+ check.pdf + 验收报告.md"]
    E -->|缺证据或待复核| G["拦截定稿：draft.docx<br/>+ blocking_errors 修复清单"]
```

### 核心功能一览

| 阶段 / 场景 | 本 Skill 能帮你做什么 | 对应工具与参考 |
| --- | --- | --- |
| **选题与开题** | 收窄宽泛题目到可验证对象、变量与研究缺口；生成评分映射表与空数据采集表，绝不编造预期数据 | [文种与方法](references/writing.md) |
| **文献综述与题录导入** | 按争议焦点与方法流派组织综述；一键导入 Zotero / EndNote / CNKI / 万方的 `.bib` / `.ris` / `.enw` / `.txt` / `.json` | `run.py cite import` · [引文规范](references/citation.md) |
| **引文核验与证据盘点** | GB/T 7714 双向对账、本地 PDF/DOCX/MD 原句定位、源码与 Jupyter Notebook 索引；经授权可联网核验 Crossref / OpenAlex | `run.py cite audit` · `scripts/evidence.py` |
| **Word 自动化排版** | Markdown 导入或脚手架初始化，自动输出含三线表、原生 OMML 公式、300-DPI 架构图/统计图与自动目录的可编辑 `.docx` | `run.py init` · `run.py build` · [生成接口](references/tools.md) |
| **高校模板提取与融合** | 从任意高校空白 `.docx` 模板提取页边距、字体、行距、页眉与目录规则；原样保留学校官方封面、声明页与末页评审表 | `run.py extract` · [高校预设](references/presets.md) |
| **导师批注与文风体检** | 扫描批注线程与高亮选区，在副本写入原生 Word 修订痕迹与修改对照表；排查公文套话、标点坏味、术语不统一与隐私残留 | `run.py template` · `run.py manuscript` · [专项工具](references/workbench.md) |
| **万字长稿跨会话续写** | 独立工作区管理章节进度、锁定已核实章节、全局锁定术语表与关键指标数值，防止跨会话续写前后数字打架 | `run.py session` · [专项工具](references/workbench.md) |
| **答辩准备与逐项验收** | 串联 OOXML 校验、证据审计、引文对账与格式对比，输出 `验收报告.md`；按答辩时长提炼核心取舍与可查页码 | `run.py check` · `run.py compliance` · [验收要求](references/quality.md) |

---

## 实测效果预览

以仓库自带的合成样例 [examples/complete.json](examples/complete.json) 为例：同样三条记录，按文件名去重与按内容去重最后都剩两条，保留下来的记录相同吗？工具将输入、规则与推导依据整理为带三线表的 Word 正文，并同步输出逐项验收报告：

<table>
<tr><th width="52%">Word 正文实测预览</th><th>验收报告摘录</th></tr>
<tr><td><img src="examples/preview.png" alt="两种去重规则的三线表和实验结论"></td>
<td valign="top">

**本例实测** · 3 页，正文从第 1 页编号

| 检查项 | 结果 |
| --- | --- |
| 纸张 | A4 |
| 正文 | 12 pt，1.5 倍行距 |
| 表格 | 三线表（无多余横线/虚线） |
| 目录 | 3 个条目与页码完全相符 |
| 自动检查 | **10 项通过，0 项未通过** |
| 人工复核 | 封面 |

[查看完整验收报告](examples/验收报告.md)

</td></tr>
</table>

> [!IMPORTANT]
> **体验防胡编拦截**：仓库还提供了一份纯正文样例 [examples/quickstart.md](examples/quickstart.md)。当你直接导入它并执行构建时，因为缺少论点与依据绑定，工具会返回 `ok: false`、只产出 `draft.docx`，并列出具体 `blocking_errors`——这是本工具的刻意设计，防止未经核验的初稿被误当作终稿交付。

---

## 快速开始

### 1. 选择安装方式

#### 方式 A：本地 Agent 客户端（推荐，支持完整 Word 自动化）

下载 [Release v1.0.0 安装包](https://github.com/duktig06/course-design-paper/releases/download/v1.0.0/course-design-paper-v1.0.0.zip)（建议用系统自带图形解压工具解压，避免部分旧版命令行 `unzip` 无法正确显示中文文件名），将完整的 `course-design-paper` 文件夹放入对应技能目录（已有同名版本请先备份）：

| 客户端 | 推荐技能目录 | 调用方式 |
| --- | --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` | 输入 `$course-design-paper ...` 或直接提问 |
| **Claude Code** | `~/.claude/skills/course-design-paper/` | 输入 `/course-design-paper ...` 或直接提问 |
| **Cursor** | `.cursor/skills/course-design-paper/` | 对话中提及技能或指定 `SKILL.md` |
| **Cline / Roo Code / 其他 Agent** | 对应技能根目录下的 `course-design-paper/` | 开启新会话并在首轮指明 `SKILL.md` 路径 |

#### 方式 B：网页 AI 零安装试用

直接使用豆包、DeepSeek 网页版、Kimi、ChatGPT 网页版等无终端客户端时，复制 [网页AI通用提示词.md](网页AI通用提示词.md) 并在后面粘贴已脱敏的任务要求即可。

#### 方式 C：终端 30 秒实测（macOS / Linux 可将 `python` 换为 `python3`，Windows 可用 `py -3`）

```sh
# 1. 只读检查环境（Python 版本、依赖包、中文字体、LibreOffice 与当前 Tier）
python scripts/run.py setup --check

# 2. 创建独立虚拟环境 .venv、安装核心依赖并用合成 Word 自检
python scripts/run.py setup --install --venv .venv --verify

# 3. 运行完整合成样例，生成 Word 与验收报告.md
python scripts/run.py build examples/complete.json --out ../demo-final
```

<details>
<summary><strong>查看 Tier 0–3 能力分层与 LibreOffice 选装命令</strong></summary>

| 能力层级 | 所需环境 | 自动启用能力 | 补充说明 |
| --- | --- | --- | --- |
| **Tier 0（网页 AI / 纯文本）** | 无需 Python | 选题、开题、大纲、分章写作、审稿、GB/T 7714 核对 | 交付 Markdown 正文、证据表与 Word 手工排版清单 |
| **Tier 1（仅 Python 3.10+）** | 标准库，零第三方包 | Tier 0 + `init` / `presets` / `cite` / `manuscript` / `session` | 产出草稿 JSON、引文对账与文风体检报告 |
| **Tier 2（Python + 核心包）** | `python-docx`、`lxml`、`Pillow` | Tier 1 + 生成可编辑 Word、模板提取、原封面融合、原生修订、`验收报告.md` | 交付 `draft.docx`，在 Word/WPS 中「更新整个目录」核对分页即可 |
| **Tier 3（完整自动化）** | Tier 2 + `pypdfium2` + **LibreOffice** + 中文字体 | Tier 2 + 多轮自动分页、回填目录真实页码、`check.pdf` 与逐页预览图 | 如需读取 Excel 评分表可附加 `--with-excel` |

选装 LibreOffice 开启 Tier 3 自动分页：
- **macOS**：`brew install --cask libreoffice`
- **Windows**：`winget install TheDocumentFoundation.LibreOffice`
- **Linux (Ubuntu/Debian)**：`sudo apt-get install -y libreoffice-writer fonts-noto-cjk`

</details>

---

## 在 Agent 中怎么用？（高频提问模板）

把你的任务书、评分表、初稿或本校 Word 模板（先删除真实隐私信息）交给 Agent，直接套用下面任意一句即可：

- **按本校模板排版毕业论文 + 保留原封面**
  > `$course-design-paper` 这是我们学校的本科毕业论文空白模板和格式通知，请先提取模板里的页边距、分节、页眉、标题和目录样式，核对有无冲突。确认后再把我的初稿排成 Word，保留原模板里的封面和诚信声明页，最后输出逐项格式验收报告。
- **对照评分表审阅初稿并找证据缺口**
  > `$course-design-paper` 请对照我提供的评分表和初稿，列出每条评分项对应的段落、缺失的实验或文献依据及具体改法。保留原件，只在副本中修订，不要替我编造实验数据。
- **按导师批注改稿（生成 Word 原生修订痕迹 + 修改对照表）**
  > `$course-design-paper` 请先只读扫描这篇带批注的论文，列出每条导师意见的位置与要求；然后在副本中用原生 Word 修订痕迹（Track Changes）完成修改，并输出 Markdown 修改对照表，需要我补充材料的地方保留批注。
- **做 GB/T 7714 引文双向对账与文风去套话体检**
  > `$course-design-paper` 请对这篇稿件做 GB/T 7714 引文双向对账和学术文风体检，找出正文漏引、文末多列、编号乱序、标点坏味和术语不统一的地方，按优先级给出修改清单。
- **万字长稿跨会话分章续写**
  > `$course-design-paper` 请用长稿工作区模式（`session.py`）先读取进度简报和已锁定的关键指标，仅针对第 3 章补充实验分析并核对指标一致性，不要重发全文。

---

## 常用命令速查

所有功能均可通过零依赖统一入口 `scripts/run.py` 调用（自动定位 `.venv` 并强制 UTF-8，避免 Windows GBK 乱码；正式写作请将文件保存在仓库之外）：

```sh
# 查看 5 套内置高校/国标格式预设（gb-thesis / hutb-thesis / hutb-design / hutb-annual / hutb-course）
python scripts/run.py presets list

# 从任意高校 Word 模板一键提取格式规则
python scripts/run.py extract "学校模板.docx" --output extracted_rules.json

# 导入 Markdown 并套用预设（--no-cover 配合下方 --keep-front 保留学校官方封面）
python scripts/run.py init --from-md "我的初稿.md" --preset gb-thesis --no-cover --output draft.json

# 一键流水线：生成/分页 + 保留原封面与末页评审表 + 综合质检 + 验收报告.md
python scripts/run.py build draft.json --out build-out --template "学校模板.docx" --keep-front --keep-back
```

<details>
<summary><strong>展开更多专项命令（引文导入与对账 / 文风体检 / 批注扫描 / 长稿续写）</strong></summary>

```sh
# 综合质检与逐项格式验收
python scripts/run.py check "稿件.docx" --summary
python scripts/run.py compliance "稿件.docx" --preset hutb-thesis --format md

# GB/T 7714 双向引文对账 & 从 BibTeX / RIS / EndNote / CNKI 导入题录
python scripts/run.py cite audit "稿件.docx" --style auto --standard gbt2015
python scripts/run.py cite import "refs.bib" --standard gbt2015

# 学术文风、标点、术语一致性与隐私卫生体检
python scripts/run.py manuscript "稿件.docx" --summary

# 扫描 Word 批注与修订线程 / OOXML 结构完整性校验
python scripts/run.py template "导师批改稿.docx" --summary
python scripts/run.py template "稿件.docx" --validate

# 万字长稿分章工作区（初始化 / 简报 / 锁章 / 合并）
python scripts/run.py session init "../论文工作区" --draft draft.json
python scripts/run.py session brief "../论文工作区" --compact
python scripts/run.py session lock "../论文工作区" 1
python scripts/run.py session merge "../论文工作区" --output merged.json
```

</details>

<details>
<summary><strong>常见问题与排错速查（初稿拦截 / 目录页码 / 三线表淡虚线 / 封面合并）</strong></summary>

| 遇到的情况 | 处理方式 |
| --- | --- |
| `ok: false`，只生成了 `draft.docx` | 说明存在未通过项（如导入的 Markdown 尚未补充 `claims` 证据绑定）。请对照 [examples/complete.json](examples/complete.json) 阅读 `blocking_errors` 与 `验收报告.md`，补齐真实依据后重跑。 |
| 提示目录页码未缓存 / 未自动分页 | 当前处于 Tier 2（缺 LibreOffice）。在 Word / WPS 打开 `draft.docx`，右键目录选「更新域 → 更新整个目录」并人工核对，或安装 LibreOffice 后重跑。 |
| Word / WPS 编辑区看到表格淡虚线 | 若打印预览和导出的 PDF 中没有虚线，仅为软件的「编辑网格线」。在 Word「表格布局 → 查看网格线」或 WPS「表格工具 → 显示虚线框」中关闭即可。 |
| 融合学校原封面后页码发生变化 | `验收报告.md` 对应融合前正文；融合副本已做 OOXML 结构校验，最终提交前请在 Word / WPS 更新域并逐页复核封面、分节与签署页。 |
| 提示输出目录已存在 | 为避免误覆盖上次成果，请给 `--out` 指定一个新的目录名。 |

</details>

---

## 文档导航

| 我想了解 | 查看文档 |
| --- | --- |
| 完整上手教程、提问示例与多端实测方法 | [使用说明.md](使用说明.md) |
| 五套内置高校/通用规则预设与三层架构说明 | [references/presets.md](references/presets.md) |
| 模板提取、批注修订、长稿续写、原生公式与图表工具 | [references/workbench.md](references/workbench.md) · [references/tools.md](references/tools.md) |
| 教师要求冲突裁决、各文种写作方法与高分防扣分清单 | [references/teacher.md](references/teacher.md) · [references/writing.md](references/writing.md) |
| GB/T 7714 引文规范与证据核查（源码 / PDF / DOI） | [references/citation.md](references/citation.md) · [references/evidence.md](references/evidence.md) |
| 运行条件、首次配置、多端降级与打印验收清单 | [references/runtime.md](references/runtime.md) · [references/quality.md](references/quality.md) |

---

## 合规边界、验证与参与贡献

> [!NOTE]
> **学术诚信与隐私边界**：仓库不含任何校徽、学校原表或官方模板；请自备有权使用的模板副本，并遵守课程与院系的学术诚信及 AI 使用披露要求。引文匹配不能替代人工核读原文，数据与研究结论均须由作者本人核实。联网核验与私密漏洞报告见 [SECURITY.md](SECURITY.md)。

- **本地自测与基准校验**（最后一条需使用已安装依赖的解释器）：
  ```sh
  python scripts/run.py selftest
  python scripts/run.py compat --summary
  python scripts/eval_suite.py benchmark
  ```
- **欢迎参与共建**：提 Issue 时请提供脱敏后的最小复现（删除姓名、学号、真实论文与本地路径）。欢迎按 [CONTRIBUTING.md](CONTRIBUTING.md) 提交 Bug 修复或**贡献本校的公开格式规则预设**；版本变更记录见 [CHANGELOG.md](CHANGELOG.md)。

---

**English Summary** · `course-design-paper` is an open-source Agent Skill and Python CLI toolkit for Chinese academic writing (course designs, lab reports, and theses). It enforces evidence-grounded drafting, builds editable Word (`.docx`) documents with three-line tables, native OMML equations, multi-section page numbering, and GB/T 7714 citation auditing, extracts formatting rules from university templates while preserving official cover pages, and generates an item-by-item formatting compliance report.
