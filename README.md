# 课设与论文助手（course-design-paper）

[![跨平台检查](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg)](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml) [![最新版本](https://img.shields.io/github/v/release/duktig06/course-design-paper)](https://github.com/duktig06/course-design-paper/releases/latest) · Python 3.10+ · [MIT](LICENSE)

**面向中文课程设计、实验报告、学年论文与本科/研究生学位论文的 Agent Skill 与自动化 Word 排版质检工具链。**

它不只帮你起草或润色正文，而是把**选题论证、证据核查、GB/T 7714 引文对账、高校 Word 模板适配、导师批注原生修订、分页渲染与逐项格式验收**串成一条可核查的工作流——把 Markdown 或结构化草稿生成真正可编辑的规范 Word 文档，并给出清清楚楚的 `验收报告.md`，让你一眼看清哪些已达标、哪些未通过、哪些还需人工复核。

[下载 v1.0.0 安装包](https://github.com/duktig06/course-design-paper/releases/download/v1.0.0/course-design-paper-v1.0.0.zip) · [完整使用说明](使用说明.md) · [网页 AI 通用提示词](网页AI通用提示词.md) · [参与贡献](CONTRIBUTING.md) · [反馈问题](https://github.com/duktig06/course-design-paper/issues/new/choose)

---

## 为什么使用这个 Skill？（核心优势）

相比直接让通用 AI「帮我写一篇论文」，本 Skill 专门针对中文学术写作与高校排版最容易踩坑的环节做了工程化约束：

1. **先核对证据，再允许定稿（Fail-Closed 防胡编拦截）**
   - 明确区分原文摘录、用户记录、源码实测、数学推导与计划内容，拒绝凭空编造实验数据、问卷样本、访谈引语或不存在的文献。
   - 当论点缺少可定位依据、存在未解警告或未完成分页检查时，构建流水线会自动拦截定稿，仅输出待核验的 `draft.docx` 并给出逐条 `blocking_errors` 与修复建议。
2. **真正可编辑的规范中文 Word，告别反复调格式**
   - 原生生成**开放式三线表**（自动清除内部网格线与边框干扰，支持表注）、**Word 原生可编辑 OMML 公式**（直接把常见 LaTeX 语法转为 Word 公式，无需 Pandoc）、**多节独立页码**（中英文摘要罗马数字、目录独立节、正文 `PAGE`/`SECTIONPAGES` 从 1 起、附录 `图A-1`/`表A-1` 独立编号）、**按页圈码脚注**以及 **Word 自动目录与图表交叉引用域（SEQ / REF）**。
3. **三层解耦架构：适配任意高校，同时守住合规与隐私**
   - **第 1 层 · 通用论文引擎**：写作规范、引文审计、公式图表、Word 构建与质量检查。
   - **第 2 层 · 公开格式规则预设**：内置国标通用与高校公开版式预设（`gb-thesis`、`hutb-*`），并支持运行 `extract` 从你自己的任意高校 `.docx` 模板中一键提取页边距、字体、行距、页眉与目录规则。
   - **第 3 层 · 用户自备素材**：支持 `--keep-front` / `--keep-back` 将学校官方封面、诚信声明、版权授权书与末页评审表原样保留到新副本中（只读原模板、自动重映射图片关系并做 OOXML 校验）。公开仓库绝不夹带任何校徽、学校原表或个人隐私文件。
4. **GB/T 7714 双向引文对账 + 导师批注原生修订闭环**
   - 同时支持 **GB/T 7714-2015 / 2025** 及顺序编码制 / 著者-出版年制，自动检查孤立引文、未引文献、首次出现乱序、重复条目与格式缺漏；支持直接导入 Zotero / EndNote / CNKI / 万方导出的 `.bib` / `.ris` / `.enw` / `.txt` / `.json`。
   - 按导师意见改稿时，**原件始终只读**，在副本中写入 **Word 原生修订痕迹（Track Changes）**、审阅批注并输出 Markdown **修改对照表**；定稿前再一键清理已解决批注、接受修订并脱敏作者/图片 EXIF 元数据。
5. **逐项格式验收报告，所见即所查**
   - 每次构建自动产出 `验收报告.md`，将格式要求与实测结果放在同一张表中逐项比对，明示 `PASS / FAIL / MANUAL`（如封面签署页、最终打印预览等需人工复核项）。
   - 配好 LibreOffice 与中文字体后，自动执行多轮分页渲染、回填真实目录页码，并导出 `check.pdf` 与逐页 PNG 预览图。
6. **跨端兼容与 4 级平滑降级（Tier 0–3）**
   - 统一通过纯标准库入口 `scripts/run.py` 自动定位独立 `.venv` / Python 3.10+ 并强制 UTF-8，避免 Windows GBK 乱码与环境冲突。
   - 无论你是用本地全能 Agent、轻量命令行，还是完全不能装软件的网页 AI，都会按环境自动分层启用能力，绝不因为缺某个软件而中断写作。

---

## 主要功能：这个 Skill 能帮你做什么？

| 阶段 / 场景 | 核心能力 | 对应工具与文档 |
| --- | --- | --- |
| **选题、开题与提纲** | 收窄宽泛题目到可验证对象、变量与研究缺口；生成任务拆解、评分项映射表与空数据采集表，不编造预期结果 | [文种与方法](references/writing.md) |
| **文献综述与题录导入** | 按争议焦点与方法流派组织综述；一键导入 `.bib` / `.ris` / `.enw` / CNKI RefWorks `.txt` / CSL `.json` 并生成待核读文献骨架 | `run.py cite import` · [引文规范](references/citation.md) |
| **引文核验与证据盘点** | GB/T 7714 双向对账、本地 PDF/DOCX/MD 原句精确定位、工程源码与 Jupyter Notebook 输出索引；经授权可联网核验 Crossref DOI / OpenAlex 题名 | `run.py cite audit` · `scripts/evidence.py` |
| **Word 自动化排版** | Markdown 一键导入或按模板初始化草稿，自动生成含三线表、原生 OMML 公式、300-DPI 架构图/学术对比图、多节页码与自动目录的可编辑 `.docx` | `run.py init` · `run.py build` · `scripts/diagram.py` · [生成接口](references/tools.md) |
| **高校模板提取与封面融合** | 从本校空白 `.docx` 模板提取版式规则，并在新副本中无损保留学校官方封面、诚信声明、版权授权书与末页空白评审表 | `run.py extract` · `run.py build --template ... --keep-front --keep-back` · [高校预设](references/presets.md) |
| **导师批注改稿与文风体检** | 扫描 Word 批注线程与高亮选区，生成带原生修订痕迹的副本与修改对照表；自动排查空泛套话、标点坏味、术语大小写不统一与隐私残留 | `run.py template` · `run.py manuscript` · [专项工具](references/workbench.md) |
| **万字长稿分章续写** | 独立工作区管理章节进度、锁定已核实章节、全局锁定术语表与关键指标数值，防止跨会话续写前后数字打架 | `run.py session` · [专项工具](references/workbench.md) |
| **综合质检、验收与答辩** | 串联 OOXML 校验、证据审计、引文对账、文风体检与格式逐项对比，生成 `验收报告.md`；按答辩时长提炼核心问题、方案取舍与页码定位 | `run.py check` · `run.py compliance` · [验收要求](references/quality.md) |

### 实测效果预览

同样三条记录，按文件名或按内容去重，最后都剩两条，保留下来的记录相同吗？[完整样例](examples/complete.json)把输入、比较规则和推导依据写在一起。生成的 Word 用一张三线表说明差别，验收报告则逐项核查表格、正文、目录和页码：

<table>
<tr><th width="52%">Word 正文实测预览</th><th>验收报告摘录</th></tr>
<tr><td><img src="examples/preview.png" alt="两种去重规则的三线表和实验结论"></td>
<td valign="top">

**本例实测** · 3 页，正文从第 1 页编号

| 检查项 | 结果 |
| --- | --- |
| 纸张 | A4 |
| 正文 | 12 pt，1.5 倍行距 |
| 表格 | 三线表 |
| 目录 | 3 个条目与页码相符 |
| 自动检查 | 10 项通过，0 项未通过 |
| 人工复核 | 封面 |

[查看完整验收报告](examples/验收报告.md)

</td></tr>
</table>

---

## 详细使用说明

### 第一步：安装 Skill（三种方式任选）

#### 方式 1：在本地 Agent 客户端中使用（推荐，支持完整 Word 自动化）

1. 前往 [Releases](https://github.com/duktig06/course-design-paper/releases/latest) 下载 `course-design-paper-v1.0.0.zip`（建议用系统自带图形解压工具解压，避免部分旧版命令行 `unzip` 无法正确显示中文文件名）。
2. 将解压得到的完整 `course-design-paper` 文件夹放入对应客户端的技能目录（若已有同名目录请先备份），确认 `SKILL.md` 位于其根目录：

| 客户端 | 推荐技能目录 | 调用方式 |
| --- | --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` | 输入 `$course-design-paper ...` 或直接提问 |
| **Claude Code** | `~/.claude/skills/course-design-paper/` | 输入 `/course-design-paper ...` 或直接提问 |
| **Cursor** | `.cursor/skills/course-design-paper/` | 对话中提及该技能或直接指定 `SKILL.md` |
| **Cline / Roo Code / 其他 Agent** | 对应技能或规则根目录下的 `course-design-paper/` | 开启新会话并在首轮指明 `SKILL.md` 路径 |

#### 方式 2：在网页 AI 中零安装使用（豆包 / DeepSeek / Kimi / ChatGPT 网页版等）

无需安装 Python 或任何软件，直接复制仓库根目录的 [网页AI通用提示词.md](网页AI通用提示词.md)，再附上你已脱敏的任务书、评分表或初稿即可使用。可稳定获得选题论证、章节提纲、证据缺口表、GB/T 7714 核对清单与 Word 手工排版步骤（网页端能否直接输出文件取决于所用平台）。

#### 方式 3：作为独立 Python CLI 工具在终端使用

解压后在项目根目录直接运行 `python scripts/run.py ...`（macOS / Linux 可用 `python3`，Windows 可用 `py -3`），详见下方「第二步」与「第四步」。

---

### 第二步：首次环境检查与能力分层（Tier 0–3）

首次涉及 Word 生成或模板操作时，先运行环境检查（只读，不修改系统全局 Python），再按提示创建独立 `.venv` 虚拟环境：

```sh
# 1. 只读检测当前 OS、Python 版本、依赖包、中文字体与 LibreOffice
python scripts/run.py setup --check

# 2. 创建独立虚拟环境 .venv、安装核心依赖并用合成 Word 自检（如需读取 Excel 评分表可附加 --with-excel）
python scripts/run.py setup --install --venv .venv --verify
```

工具会根据你的本机环境自动进入对应能力层级，缺少某个可选软件时自动平滑降级：

| 能力层级 | 所需环境 | 自动启用能力 | 补充说明 |
| --- | --- | --- | --- |
| **Tier 0（纯文本 / 网页 AI）** | 无需 Python 或终端 | 选题、开题、大纲、分章写作、内容审稿、GB/T 7714 文本核对 | 交付 Markdown 正文、证据表与 Word 手工排版清单 |
| **Tier 1（仅 Python 3.10+）** | 标准库，无需装第三方包 | Tier 0 + `init` / `presets` / `cite` / `manuscript` / `session` | 可产出草稿 JSON、引文对账与文风体检报告 |
| **Tier 2（Python + 核心包）** | 已装 `python-docx`、`lxml`、`Pillow` | Tier 1 + 生成完整可编辑 Word、模板规则提取、原封面融合、批注与原生修订、`check_all` 与 `验收报告.md` | 生成 `draft.docx`，在 Word / WPS 中点「更新整个目录」核对分页即可 |
| **Tier 3（完整自动化）** | Tier 2 + `pypdfium2` + **LibreOffice** + 中文字体 | Tier 2 + 多轮自动分页、回填目录真实页码、导出 `check.pdf` 与逐页 PNG 预览图、三线表矢量线核验 | 选装 LibreOffice：macOS `brew install --cask libreoffice`；Windows `winget install TheDocumentFoundation.LibreOffice`；Linux `apt-get install libreoffice-writer fonts-noto-cjk` |

---

### 第三步：在 Agent 中怎样提问？（高频场景示例）

直接把你的任务书、评分表、初稿或本校 Word 模板（请先做好隐私脱敏）交给 Agent，参考以下写法即可触发最稳妥的工作流：

- **场景 1：按本校模板排版毕业论文并保留官方封面**
  > `$course-design-paper` 这是我们学校的本科毕业论文空白模板和格式通知，请先提取模板里的页边距、分节、页眉、标题和目录样式，核对与通知有无冲突。确认后再按规则把我的初稿排成 Word，保留原模板里的封面和诚信声明页，最后输出逐项格式验收报告。
- **场景 2：对照评分表审阅初稿并定位证据缺口**
  > `$course-design-paper` 请对照我提供的评分表和初稿，列出每条评分项对应的段落、缺失的实验或文献依据以及具体改法。保留原件，只在副本中修订，不要替我编造实验数据。
- **场景 3：按导师批注逐条改稿（带 Word 修订痕迹）**
  > `$course-design-paper` 请先只读扫描这篇带批注的论文，列出每条导师意见的位置与要求；然后在副本中用原生 Word 修订痕迹（Track Changes）完成修改，并输出一份 Markdown 修改对照表，需要我补充材料的地方保留批注。
- **场景 4：核对 GB/T 7714 参考文献与文风去套话**
  > `$course-design-paper` 请对这篇稿件做 GB/T 7714 引文双向对账和学术文风体检，找出正文漏引、文末多列、编号乱序、标点坏味和术语不统一的地方，按优先级给出修改清单。
- **场景 5：万字长稿分章续写（省上下文、防前后数据矛盾）**
  > `$course-design-paper` 请用长稿工作区模式（`session.py`）先读取当前进度简报和已锁定的关键指标，仅针对第 3 章补充实验分析并核对指标一致性，不要重发全文。

---

### 第四步：常用命令速查（终端工作流）

所有命令均可通过统一入口 `scripts/run.py` 执行（正式写作请将自己的草稿、模板和输出目录放在仓库之外）：

#### 1. 30 秒跑通完整样例 vs 体验防胡编拦截

```sh
# A. 运行完整合成样例（论据齐全 → 输出 report.docx 或 draft.docx + 验收报告.md）
python scripts/run.py build examples/complete.json --out ../demo-final

# B. 导入纯 Markdown 初稿（缺少论点与证据绑定 → 自动拦截定稿并说明 blocking_errors）
python scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../demo-draft.json
python scripts/run.py build ../demo-draft.json --out ../demo-draft
```

#### 2. 使用高校预设或从本校模板一键出稿

```sh
# 查看内置的 5 套公开格式预设（gb-thesis / hutb-thesis / hutb-design / hutb-annual / hutb-course）
python scripts/run.py presets list

# 从任意高校 Word 模板提取页边距、标题、目录、页眉与表格规则
python scripts/run.py extract "学校模板.docx" --output extracted_rules.json

# 导入 Markdown 并套用预设（--no-cover 配合下方 --keep-front 保留学校官方封面）
python scripts/run.py init --from-md "我的初稿.md" --preset gb-thesis --no-cover --output draft.json

# 一键流水线：生成/分页 + 保留学校原封面与末页评审表 + 综合质检 + 验收报告.md
python scripts/run.py build draft.json --out build-out --template "学校模板.docx" --keep-front --keep-back
```

#### 3. 单独调用专项工具

```sh
# 综合质检与格式验收报告
python scripts/run.py check "稿件.docx" --summary
python scripts/run.py compliance "稿件.docx" --preset hutb-thesis --format md

# GB/T 7714 双向引文对账 & 从 BibTeX/RIS/CNKI 导入题录
python scripts/run.py cite audit "稿件.docx" --style auto --standard gbt2015
python scripts/run.py cite import "refs.bib" --standard gbt2015

# 学术文风、标点、术语一致性与隐私卫生体检
python scripts/run.py manuscript "稿件.docx" --summary

# 扫描 Word 批注/修订线程 & OOXML 完整性校验
python scripts/run.py template "导师批改稿.docx" --summary
python scripts/run.py template "稿件.docx" --validate

# 万字长稿分章工作区（初始化 / 简报 / 锁章 / 合并）
python scripts/run.py session init "../论文工作区" --draft draft.json
python scripts/run.py session brief "../论文工作区" --compact
python scripts/run.py session lock "../论文工作区" 1
python scripts/run.py session merge "../论文工作区" --output merged.json
```

更多细节（如原生修订计划 JSON、LaTeX 转 OMML 公式、300-DPI 架构图与统计图生成、本地 PDF 原句核验等）请查阅 [使用说明.md](使用说明.md) 与下方文档索引。

---

### 第五步：常见问题与排错

| 遇到的情况 | 处理方式 |
| --- | --- |
| `ok: false`，只生成了 `draft.docx` | 说明存在未通过项（例如导入的 Markdown 尚未补充 `claims` 证据绑定）。请对照 [examples/complete.json](examples/complete.json) 阅读终端 `blocking_errors` 与 `验收报告.md`，补齐真实依据后重跑，切勿只改状态标记绕过检查。 |
| 提示目录页码未缓存 / 未自动分页 | 当前处于 Tier 2（缺少 LibreOffice 或中文字体）。可用 Microsoft Word / WPS 打开 `draft.docx`，右键目录选择「更新域 → 更新整个目录」并人工核对页码；或按第二步安装 LibreOffice 后重新生成。 |
| 在 Word / WPS 编辑区看到表格淡虚线 | 若打印预览或导出的 PDF 中没有虚线，仅是软件的「编辑网格线」，并非真边框。可在 Word「表格布局 → 查看网格线」或 WPS「表格工具 → 显示虚线框」中关闭显示。 |
| 融合学校原封面后页码发生变化 | `验收报告.md` 对应融合前的正文检查；融合后的副本会自动通过 OOXML 结构校验，最终提交前请在 Word / WPS 中更新域并逐页复核分节、封面与签署页。 |
| 提示输出目录已存在 | 工具默认拒绝静默覆盖已有成果，请给 `--out` 指定一个新的目录名，方便前后版本对照。 |

---

## 内置文档与参考索引

| 我想了解 | 查看文档 |
| --- | --- |
| 完整上手示例、提问模板与多端实测方法 | [使用说明.md](使用说明.md) |
| 五套内置高校/通用规则预设与三层架构详情 | [references/presets.md](references/presets.md) |
| 模板提取、批注修订、长稿续写、原生公式与图表工具 | [references/workbench.md](references/workbench.md) · [references/tools.md](references/tools.md) |
| 教师要求冲突裁决、各文种写作方法与高分防扣分清单 | [references/teacher.md](references/teacher.md) · [references/writing.md](references/writing.md) |
| GB/T 7714 引文规范与证据核查（源码 / PDF / DOI） | [references/citation.md](references/citation.md) · [references/evidence.md](references/evidence.md) |
| 运行条件、首次配置、多端降级与打印验收清单 | [references/runtime.md](references/runtime.md) · [references/quality.md](references/quality.md) |

---

## 合规、验证与参与贡献

- **学术诚信与隐私边界**：仓库不含任何校徽、学校原表或官方模板；请自备有权使用的模板副本，并严格遵守课程与院系的学术诚信及 AI 使用披露要求。引文编号匹配不等于原文支持论点，数据、源码结论与文献原意均须由作者本人核实。联网核验与私密漏洞报告见 [SECURITY.md](SECURITY.md)。
- **本地验证与测试**（最后一条需使用已安装依赖的解释器）：
  ```sh
  python scripts/run.py selftest
  python scripts/run.py compat --summary
  python scripts/eval_suite.py benchmark
  ```
- **反馈与共建**：提 Issue 时请仅提供脱敏后的最小复现，删除姓名、学号、真实论文与本地绝对路径。欢迎按 [CONTRIBUTING.md](CONTRIBUTING.md) 提交 Bug 修复或新增本校公开格式预设；版本演进见 [CHANGELOG.md](CHANGELOG.md)。

---

**English Summary** · `course-design-paper` is an Agent Skill and Python CLI toolkit for Chinese academic writing (course designs, lab reports, and theses). It enforces evidence-grounded drafting, converts Markdown/JSON drafts into editable Word (`.docx`) documents with three-line tables, native OMML equations, multi-section page numbering, and GB/T 7714 citation auditing, extracts formatting rules from university templates while preserving official cover pages, and produces an item-by-item formatting compliance report.
