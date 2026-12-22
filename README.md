<div align="center">

<img src="https://raw.githubusercontent.com/duktig06/course-design-paper/main/examples/banner.jpg" width="880" alt="course-design-paper · 课设与论文助手">

<h1>course-design-paper · 课设与论文助手</h1>

<p>
  <strong>面向中文课程设计、实验报告与本科/学位论文的开源 Agent Skill + 离线 Python 工具链</strong><br>
  提交课设代码、论文与模板标准即可自运行实测、自动截图并按学术规范配图注；把 Markdown 初稿排成可编辑 Word，交稿前逐项核验引文、数据、公式与学校格式
</p>

<p>
  <a href="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml"><img src="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg" alt="持续集成"></a>
  <a href="https://github.com/duktig06/course-design-paper/releases/latest"><img src="https://img.shields.io/github/v/release/duktig06/course-design-paper?color=164365" alt="最新发行版"></a>
  <a href="https://duktig06.github.io/course-design-paper/"><img src="https://img.shields.io/badge/%E5%9C%A8%E7%BA%BF%E5%B1%95%E7%A4%BA%E9%A1%B5-GitHub%20Pages-D94B2B" alt="在线展示页"></a>
  <a href="references/runtime.md"><img src="https://img.shields.io/badge/Python-3.10%2B-164365" alt="Python 3.10+"></a>
  <a href="SKILL.md"><img src="https://img.shields.io/badge/Agent%20Skill-%E5%A4%9A%E5%AE%A2%E6%88%B7%E7%AB%AF%E5%85%BC%E5%AE%B9-1F7A54" alt="Agent Skill"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-237852" alt="MIT 许可证"></a>
</p>

<p>
  <a href="https://duktig06.github.io/course-design-paper/"><strong>在线展示页</strong></a> ·
  <a href="#preview">输出示例</a> ·
  <a href="#advantages">核心差异</a> ·
  <a href="#features">核心能力</a> ·
  <a href="#quickstart">快速开始</a> ·
  <a href="#prompts">对话指令</a> ·
  <a href="#presets">高校适配</a> ·
  <a href="#faq">常见问题</a>
</p>

</div>

---

> **项目定位**：
> 课程设计、实验报告与学位论文真正耗费精力的环节，往往不在起草正文，而在交稿前的反复返工——运行代码取截图再逐张补写图题和图注、删改段落后目录页码错位、三线表出现多余边框、公式粘贴进 Word 变成不可编辑的图片、文末参考文献与正文编号脱节，以及按导师批注修改后无法交代变更明细。
>
> `course-design-paper` 将**课设实测取证、学术写作规范与工程化排版验收**整合为一套本地可控的开源工作流：接入 **Codex / Claude Code / Cursor / Antigravity** 等本地 Agent 后，只需提供**课设源码、论文草稿（或任务书）和学校模板标准**，即可在独立工作副本与本机回环环境中（非操作系统级沙箱）自动运行代码、截取关键界面或实验输出画面，以图片形式按规范嵌入论文并自动配齐符合学术标准的**图号、图题、图注与结果分析**；同时支持完全离线的独立 Python 命令行运行（**无需模型 API 密钥**），或在浏览器中直接复制提示词到 DeepSeek / Kimi / 豆包网页版开展前期写作与审校。

### 30 秒选型决策树

```text
你的当前情况？
├─ 不想装任何软件 / 只有浏览器 ──→ 复制 web-ai-prompt.md 到 DeepSeek/Kimi/豆包（Tier 0）
├─ 有本地 AI 客户端（Cursor/Claude/Codex/Antigravity）
│   ├─ 装了 Python 3.10+ + LibreOffice ──→ 完整全自动排版 + 分页回填 + 三线表验真（Tier 3）
│   └─ 只装了 Python 3.10+（无 LibreOffice）──→ 自动降级生成 draft.docx，在 Word/WPS 更新目录（Tier 2）
└─ 纯离线命令行（无 AI 账号）──→ python scripts/run.py build paper.json --out ../out
```

---

<a id="preview"></a>
## 输出效果与验收示例

### 1. 13 秒全流程实测演示

一条命令即可从结构化初稿生成 **3 页可编辑 Word（封面、自动目录与开放式三线表正文）**，并同步输出 **10 项通过、0 项未通过、1 项待人工核查** 的逐项格式验收报告：

<div align="center">
  <img src="https://duktig06.github.io/course-design-paper/assets/demo.gif" width="860" alt="13 秒演示：运行完整示例、生成带开放式三线表的 Word 正文，并输出 10 项通过的逐项验收报告。">
</div>

### 2. 真实输出直览

<table>
  <thead>
    <tr>
      <th width="50%">自动生成的 Word 正文实拍（可二次编辑）</th>
      <th width="50%">同步生成的《逐项格式验收报告》实测摘录</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td align="center" valign="top">
        <img src="https://duktig06.github.io/course-design-paper/assets/preview.png" alt="生成的 Word 正文实拍：四类接口实测配图与完整四行三线表、规范图注、原生 OMML 公式与 GB/T 7714 参考文献">
        <br><sub>A4 版面 · 四类接口图文一致 · 原生 OMML 公式 · 开放式三线表 · GB/T 7714 参考文献</sub>
      </td>
      <td valign="top">
        <p><strong>待检文件</strong>：<code>report.docx</code>（物理页 3 页，正文第 1 页起编）</p>
        <p><strong>汇总统计</strong>：通过 <strong>10 项</strong> ｜ 未通过 <strong>0 项</strong> ｜ 待人工核查 <strong>1 项</strong> ｜ 不适用 <strong>2 项</strong></p>
        <table>
          <thead>
            <tr>
              <th>检查项</th>
              <th>实测结果</th>
              <th>状态</th>
            </tr>
          </thead>
          <tbody>
            <tr><td>OOXML 包完整性</td><td>无结构报错</td><td><strong>通过</strong></td></tr>
            <tr><td>页面与页边距</td><td>A4 · 30/25/30/20 mm</td><td><strong>通过</strong></td></tr>
            <tr><td>自动目录与页码</td><td>原生 TOC 域 · 起始=1</td><td><strong>通过</strong></td></tr>
            <tr><td>正文与一级标题</td><td>宋体/TNR 12pt/14pt 1.5倍行距</td><td><strong>通过</strong></td></tr>
            <tr><td>表格边框样式</td><td>开放式三线表 (<code>three</code>)</td><td><strong>通过</strong></td></tr>
            <tr><td>证据一致性审计</td><td>0 项阻断错误，0 项漏依据</td><td><strong>通过</strong></td></tr>
            <tr><td>LibreOffice 分页</td><td>目录页码与实测物理页一致</td><td><strong>通过</strong></td></tr>
            <tr><td>学校封面专项复核</td><td>提示用 <code>--keep-front</code> 保留原封面</td><td>待核查</td></tr>
          </tbody>
        </table>
        <p>查看原始文件：<a href="examples/complete.json">样例数据</a> · <a href="https://duktig06.github.io/course-design-paper/assets/preview.png">高清正文图</a> · <a href="examples/compliance-report.md">完整验收报告</a></p>
      </td>
    </tr>
  </tbody>
</table>

### 3. Tier 3 与 Tier 2（`--draft-only`）交付差异 A/B 对照

同一份 `examples/complete.json` 在两种模式下的真实实测结果（透明区分「已验证分页」与「待 Word/WPS 人工更新目录」）：

| 对比维度 | Tier 3（含 LibreOffice + 中文字体） | Tier 2（无 LibreOffice / `--draft-only`） |
| --- | --- | --- |
| `effective_tier` | `3` | `2` |
| 输出 Word 文件 | `report.docx` + `check.pdf` + 逐页 PNG | `draft.docx`（无 PDF/PNG） |
| 验收报告汇总 | **10 通过 / 0 未通过 / 1 待核查 / 2 不适用** | **9 通过 / 0 未通过 / 2 待核查 / 2 不适用** |
| 目录页码与三线表矢量验真 | 已由 LibreOffice 自动回填并核验 | **未验证**（`compliance-report.md` 顶部插入醒目警示横幅） |
| 警告数 | `0` | `2`（已去重：提示在 Word/WPS 更新整个目录 + 缺 `layout.json`） |

---

<a id="advantages"></a>
## 与通用对话式写作的区别

通用大模型可以快速生成段落，但在真实课程设计与学位论文交稿场景中，往往面临无法实测代码、编造文献、版式失真和改稿失控等问题。`course-design-paper` 将写作规范转化为可校验的工程流水线：

| 交稿高频问题 | 通用 AI 对话的常见缺陷 | `course-design-paper` 的工程解法 |
| --- | --- | --- |
| **课设代码运行与论文配图** | 只靠静态看代码“脑补”运行结果，无法截真图，手贴截图常缺图号、图注或分页错位 | **隔离自运行 + 实测截图规范入稿**：提交课设代码、论文与模板标准后，本地自动运行项目、脱敏截取关键界面/终端输出，按学术规范以图片嵌入正文，自动生成图号、图题、`注：...` 图注、先引后见引用及图后分析 |
| **文献与实验数据核实** | 容易编造不存在的文献，或正文引用 `[12]` 与文末列表脱节 | **Fail-Closed 门禁**：缺依据直接拦截定稿，只出 `draft.docx` 与缺口清单；GB/T 7714 双向对账，支持实验数据 SHA-256 绑定 |
| **Word 排版与数学公式** | 粘贴进 Word 后样式混乱、公式变为位图、三线表夹杂竖线或虚线 | **纯 Python 原生生成**：免 Pandoc 将 LaTeX 转为 Word 原生可编辑 OMML 公式，真开放式三线表与多节独立页码 |
| **高校官方模板适配** | 手工套用格式极易破坏学院封面、诚信声明与末页评审表 | **三层解耦架构**：一键提取本校 `.docx` 版式规则，`--keep-front` / `--keep-back` 无损保留官方前后置页 |
| **按导师批注修订论文** | 整段重写导致原有批注丢失，无法向导师交代具体改动 | **原稿只读 + 原生修订痕迹**：仅在副本写入 Word 原生 Track Changes（`<w:del>`/`<w:ins>`）并同步生成修改对照表 |
| **交稿前质量与版式终检** | 依赖人工翻页，易遗漏页边距偏差、孤立标题、AI 套话与过程残留 | **逐项格式验收报告**：对照规范输出“要求 vs 实测”清单、正文纯净度审计与 LibreOffice 逐页渲染预览 |

### 全流程工作方式

```mermaid
flowchart LR
    A["1. 输入材料<br/>课设源码 / 论文初稿 / 已有 Word<br/>学校模板标准 / BibTeX / 实验数据"] --> B["2. 实测取证与核查<br/>隔离运行代码 · 关键画面自动截图<br/>证据门禁 · 引文对账 · 公式校验"]
    B --> C["3. 原生排版引擎<br/>标准图题图注嵌入 · OMML 公式<br/>开放式三线表 · 保留学校原封面"]
    C --> D["4. 可验收交付<br/>可编辑 report.docx<br/>逐项验收报告.md + 分页预览图"]
```

### 不同写作阶段的使用方式

| 当前阶段与手头材料 | 交给它执行的工作 | 交付成果 |
| --- | --- | --- |
| **有课设代码、论文草稿（或任务书）和学校模板标准** | 在隔离环境中运行项目并截取关键界面/输出画面，按模板要求嵌入论文并生成规范图号、图题、图注与分析 | 带实测截图与规范图注的可编辑 `.docx` + 逐项格式验收报告 |
| **刚拿到题目，尚未动笔** | 收窄研究问题、拟定三级大纲、列出所需实验记录与文献缺口 | 可执行选题方案 + 缺失证据清单（不提前编造实验结果） |
| **已有 Markdown 初稿** | 套用国标或本校模板规则，转换为符合格式要求的 Word | 可编辑 `.docx`（原生公式、三线表、自动目录）+ 验收报告 |
| **已有 Word 成稿，临近交稿** | 保持原稿只读，执行交稿前格式、引文与正文纯净度检查 | 格式偏差清单、GB/T 7714 引文对账结果与去 AI 味审校报告 |
| **收到导师 Word 批注** | 原稿不动，按批注在副本中做安全区段原生修订，未补数据处保留批注 | 带 Word 原生修订痕迹的副本 + Markdown 修改对照表 |
| **无本地 Python 环境** | 使用网页 AI 进行选题、大纲梳理、证据核对与降 AI 味审稿 | 复制仓库内 `web-ai-prompt.md` 到任意网页 AI 即可使用 |

---

<a id="features"></a>
## 核心能力

### 1. 课设代码自运行、关键画面自动截图与规范插图

只需提供**课设代码、论文（或任务书）与学校模板标准**，即可打通“代码运行 → 关键画面取证 → 论文规范插图”的完整闭环（详见 [运行与截图规范](references/evidence.md) 与 [生成接口](references/tools.md)）：

- **安全运行与多形态取证**：在**独立工作副本 + 本机回环地址限制（非操作系统级沙箱）**下运行项目；Web 项目可通过内置 `scripts/capture.cjs`（Playwright）或宿主浏览器执行点击、输入、断言与截图，并通过 `mask` 自动遮挡账号、路径等敏感信息；桌面与 CLI 项目截取真实运行窗口或保留原始标准输出与退出码；图像处理类任务保留原图、参数与输出指标，杜绝手绘假界面充当实测。
- **符合论文标准的插图与图注排版**：自动以图片形式将实测截图写入 Word 正文，严格落实**正文“先引后见”**（支持 `{fig:label}` 语义标签自动编号）、**规范图号与居中图题**（正文采用原生 Word `SEQ` 域生成 `图1`/`图2`，附录支持 `图A-1`/`附图1` 独立编号，字号字体自动对齐学校模板）、**标准图注**（`注：...` 交代实测输入条件、参数或环境）以及**图后结果分析段落**。
- **插图版式防错与学术配图生成**：自动强制图片与图题同页绑定（`keep_with_next`）防止图与注分页断开，并按页面版心宽高双重自动缩放防出界；另内置 `scripts/diagram.py`，可生成可编辑分层架构图（`.drawio` + 高清 PNG）与黑白打印可辨的学术统计图（柱状图、分组柱状图、折线图）。

### 2. Fail-Closed 防胡编门禁与实验数据防篡改绑定

- **缺依据拦截定稿**：每条核心论点需绑定本地来源摘录、源码位置或实测记录；资料不完整时自动拦截定稿，仅输出 `draft.docx`，并给出定位到具体字段的 `blocking_errors` 与 `next_actions`。
- **正文数值与实验数据同源**：支持用 `{{metric}}` 与表格 `from_binding` 直接读取本地 JSON / CSV 实验结果并校验 SHA-256 哈希，原始实验数据更新后自动提示复核正文数值。
- **正文纯净度与去 AI 味质检**：自动拦截 `[证据...]`、`对应评分项`、Emoji、未解析 `**加粗**` 等过程元信息泄漏，并检出机械清单体、异常局部加粗与高频套话。

### 3. 免 Pandoc 原生 Word 公式、开放式三线表与七项排版防御

- **严格 LaTeX 转 Word 原生 OMML 公式**：不依赖 Pandoc，纯 Python 将行内与块级公式转换为 Word 原生可编辑 OMML 公式，支持多行对齐（`aligned`/`align`/`gather`/`split`）、分段函数（`cases`）与数学字体（`\mathbb`/`\mathcal`/`\boldsymbol` 等）；命令拼写错误时提供修正建议并阻止定稿，原始 LaTeX 源码无损保存在 `.docx` 内供随时反查。
- **七项自动排版防御**：
  1. 图片与图题/图注强制绑定不分离；
  2. 章节标题防页尾孤立；
  3. 图片按版心宽高双重自动缩放防出界；
  4. 超过 12 行的长表自动跨页拆分并每页重复表头（短表保持整表同页）；
  5. 单行公式过宽自动预警；
  6. 全样式显式开启孤行控制（`widowControl`）；
  7. PDF 渲染期自动检测页尾孤立标题与异常大面积留白。

### 4. 任意高校模板提取与无损保留学校官方封面（三层架构）

- **一键提取模板规则**：向 `extract` 传入任意高校空白 `.docx` 模板，自动提取页边距、纸张、分节、页眉、正文及各级标题字号与行距。
- **无损保留官方原件**：使用 `--keep-front` / `--keep-back` 在本地副本中完整保留学校官方封面、诚信声明、版权授权书与末页评审表，自动重映射图片关系并做 OOXML 完整性强校验。
- **多节独立页码**：原生支持摘要罗马数字连续编号、目录独立分节、正文 `第 X 页 共 X 页` 或阿拉伯数字重编号、附录 `图A-1`/`表A-1` 独立编号与按页圈码脚注。

### 5. 跨论文个人文献库与 6 种引文标准一键切换

- **多来源题录导入**：支持从 Zotero / EndNote / 知网导出文件导入（`.bib` / `.ris` / `.enw` / CNKI `.txt` / CSL `.json`），可沉淀为跨论文复用的本地个人文献库并导出标准 `.bib`。
- **6 种学术格式切换**：支持 `gbt2015`、`gbt2025`、`gbt-ay`（著者-出版年）、`apa7`、`ieee`、`mla9`，同步更新正文引文标记与文末文献表。
- **双向对账与版本去重**：自动检测漏引、多引、编号乱序与越界组合引文；识别同一文献的 arXiv 预印本与正式发表版并推荐保留正式版；支持反向查询文献引用章节（`backlinks`）与本地 PDF 页码原句锚点校验。

### 6. 导师批注原生修订闭环与跨端分级降级

- **安全区段原生修订**：原稿始终只读；扫描导师批注线程并在副本中按段内安全区段写入 Word 原生 `<w:del>`/`<w:ins>` 修订痕迹与回复批注，避开段落内已有引文域、交叉引用、脚注与超链接，并输出 Markdown 修改对照表；待补实验数据处保留批注，不擅自编造数值。
- **零依赖启动与 Tier 0–3 平滑降级**：统一入口 `scripts/run.py` 仅使用 Python 标准库编写，自动寻址 `.venv` 与 Python 3.10+ 并强制 UTF-8 编码，按本地环境自动分层启用能力：

| 能力层级 | 本地运行条件 | 自动启用的能力 |
| --- | --- | --- |
| **Tier 0（纯文本）** | 仅浏览器 / 网页 AI | 选题收窄、三级大纲、证据梳理与去 AI 味审稿（复制 `web-ai-prompt.md`） |
| **Tier 1（标准库）** | Python 3.10+（无第三方包） | 完整写作方法、结构审查、引文/文风文本检查与草稿脚手架 |
| **Tier 2（标准 Word）** | Python 3.10+ 与核心依赖 | 全部 Word 生成、原生公式、三线表、规范插图、模板提取、引文对账、批注修订与验收报告（生成 `draft.docx`，在 Word/WPS 更新一次目录即可） |
| **Tier 3（全自动分页）** | Tier 2 + LibreOffice 与中文字体 | 额外启用多轮自动渲染回填目录真实页码、PDF 与逐页预览图、版面留白检测（输出正式 `report.docx`） |

---

<a id="quickstart"></a>
## 快速开始

根据当前环境选择一种方式即可开始使用：

### 方式一：安装为本地 AI 客户端技能（推荐）

兼容遵循开放 Agent Skills 规范的本地客户端：

1. 前往 [GitHub Releases 最新版本](https://github.com/duktig06/course-design-paper/releases/latest) 下载最新版本的 `.zip` 安装包并解压（或使用 `git clone`）。
2. 将解压后的 `course-design-paper` 目录放置到对应技能路径（确认目录内直接包含 `SKILL.md` 与 `scripts/`）：

| AI 客户端 | 技能安装路径 |
| --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` |
| **Claude Code** | `~/.claude/skills/course-design-paper/` |
| **Cursor（项目级）** | `<项目目录>/.cursor/skills/course-design-paper/` |
| **OpenCode / Gemini CLI** | `~/.opencode/skills/course-design-paper/` 或 `~/.gemini/skills/course-design-paper/` |

3. 新建对话，将你的课设代码路径、任务书、初稿或学校模板交给 AI 即可（参考下方对话指令）。

### 方式二：网页 AI 零安装试用

若暂不配置本地环境，可直接在 **DeepSeek / Kimi / 豆包 / ChatGPT / Claude 网页版** 中启用 Tier 0 学术约束与审校规范：

1. 打开仓库中的 [web-ai-prompt.md](web-ai-prompt.md) 并复制全部提示词；
2. 粘贴至网页 AI 对话框作为首条消息发送；
3. 随后附上题目、任务书或草稿即可开始选题、列纲、核对证据与审稿。

### 方式三：独立 Python 命令行（完全离线）

准备 Git 与 Python 3.10+，执行以下命令即可运行内置完整示例并输出 Word 与验收报告：

**macOS / Linux：**
```sh
git clone https://github.com/duktig06/course-design-paper.git
cd course-design-paper
python3 scripts/run.py setup --install --venv .venv --verify
python3 scripts/run.py build examples/complete.json --out ../demo-final
```

**Windows PowerShell：**
```powershell
git clone https://github.com/duktig06/course-design-paper.git
cd course-design-paper
py -3 scripts/run.py setup --install --venv .venv --verify
py -3 scripts/run.py build examples/complete.json --out ../demo-final
```
> Windows 用户运行下文其他命令时，将 `python3` 替换为 `py -3` 即可。

**查看输出结果**：打开上一级目录中的 `../demo-final/`：
- 查看 `compliance-report.md`，核对通过项、未通过项与待人工核查项（可用 `--report-name` 自定义文件名）；
- 打开终端返回中 `output_docx` 指向的 Word 文件：
  - Tier 3 环境（已装 LibreOffice 与中文字体）：生成 `report.docx`、`check.pdf` 及逐页预览图；
  - Tier 2 环境（未装 LibreOffice）：生成 `draft.docx`，在 Word 或 WPS 中右键目录执行 **“更新域 → 更新整个目录”** 即可。

> **环境检测与可选扩展**：执行 `python3 scripts/run.py setup --check` 可查看本机能力层级；支持通过 `CDP_PYTHON` 指定 Python 路径、`SOFFICE` 指定 LibreOffice 路径；读取 Excel 评分表时在安装命令后加 `--with-excel`；Web 项目自动截图需 Node.js 18+ 与 Playwright（详见 [运行条件](references/runtime.md) 与 [运行与截图规范](references/evidence.md)）。

---

<a id="prompts"></a>
## 装好后的常用对话指令

将以下指令中的文件名与路径替换为实际材料即可直接使用：

**场景 1：提交课设代码 + 论文 + 模板标准，自动运行截图并按规范配图注排版**
> 请用 course-design-paper 处理我的课程设计：源码在 `./project`，论文初稿是 `./draft.md`，学院模板与格式规范在 `./模板.docx`。请在隔离环境中运行项目，对核心功能界面、关键终端输出或实验结果自动截图并做好脱敏；将截图按论文规范插入正文对应章节，自动配齐“先引后见”交叉引用、规范图号图题、交代输入条件的图注（注：...）及结果分析；最后套用模板保留原封面，输出可编辑 Word 与逐项验收报告。

**场景 2：按本校模板排版毕业论文（无损保留官方封面）**
> 请用 course-design-paper 检查我的初稿和学院模板。先列出模板与任务书存在冲突的地方，确认后在副本中按规范排版并保留学校原封面。同步核对文献编号与表格实验数据，交付可编辑 Word、验收报告与待确认事项。

**场景 3：按导师批注修改 Word（原稿只读 + 原生修订痕迹）**
> 只读原稿，先列出全部导师批注内容与所在段落位置。只在副本中写入 Word 原生修订痕迹，并输出修改对照表；需要我补充实验数据或原文依据的地方保留批注，不要替我编造数值。

**场景 4：仅做选题收窄与大纲规划（不生成 Word）**
> 我计划研究校园二手交易中的信息过期问题，目前只有题目和评分表。请列出两个可操作的研究问题、核心变量、所需实测记录与可能反例，不要提前填写实验结果。

**场景 5：离线核对 GB/T 7714 引文与题录**
> 当前为离线环境，请核对这篇 Word 论文的 GB/T 7714 参考文献格式与正文引文编号是否一一对应，标出漏引、多引、编号乱序与重复题录，不要改动原件。

---

## 常用命令行速查

在仓库根目录执行（**正式论文与个人素材请存放在仓库目录外**）：

| 使用需求 | 对应命令 |
| --- | --- |
| 体检已有 Word 论文 | `python3 scripts/run.py check "../论文初稿.docx" --summary` |
| 核对 GB/T 7714 引文与文献表 | `python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015` |
| 提取本校空白模板的版式规则 | `python3 scripts/run.py extract "../学校模板.docx" --output ../rules.json` |
| 将 Markdown 导入为论文草稿 | `python3 scripts/run.py init --from-md ../paper.md --preset gb-thesis --no-cover --output ../paper.json` |
| 排版并无损保留学校官方封面 | `python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front` |
| 预检写错或不支持的 LaTeX 公式 | `python3 scripts/run.py formula check ../paper.json` |
| 一键清理 DOCX 隐私元数据与本地路径 | `python3 scripts/run.py sanitize "../论文.docx" --output ../clean.docx` |
| 将 BibTeX 导入本地个人文献库 | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| 反查每条文献被引用的章节位置 | `python3 scripts/run.py cite backlinks ../paper.json` |
| 查看全部内置高校/国标预设 | `python3 scripts/run.py presets list` |

> **验证 Fail-Closed 防胡编拦截机制**：仓库自带一份未绑定依据的 [examples/quickstart.md](examples/quickstart.md)，运行以下命令：
> ```sh
> python3 scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../draft.json
> python3 scripts/run.py build ../draft.json --out ../demo-draft
> ```
> 工具会按预期拦截定稿（返回 `ok: false`），仅产出 `draft.docx`，并列出具体缺漏字段 `blocking_errors` 与补齐步骤 `next_actions`。

> **关于 `--keep-front` 保留学校原封面**：PDF 渲染与验收报告对应**合并前的正文**，合并副本会额外执行 OOXML 结构完整性检查；请在最终合并副本中用 Word / WPS 更新一次域，并复核分节、页码与签署页。

---

<a id="presets"></a>
## 内置预设与任意高校模板适配

本仓库严格遵守**三层合规架构**（**通用引擎 + 公开格式规则 + 用户自备素材**），不收录任何学校的校徽、校名图或官方原表；私有模板与论文原稿始终保留在用户本地。

| 预设 ID | 适用范围 | 核心内置规则 | 需用户自备的学校原件 |
| --- | --- | --- | --- |
| `gb-thesis` | 任意高校通用中文学位论文起点 | 独立中英文摘要罗马页码、独立目录、固定 22 磅正文、开放式三线表、附录独立编号 | 本校官方封面、诚信声明、授权书 |
| `hutb-thesis` | 湖南工商大学本科毕业论文 | A4（30/25/30/20 mm）、宋体小四固定 22 磅、黑体四号一级标题、双语摘要罗马页码、正文“第X页 共X页”、附录 `图A-1`/`表A-1`、按页圈码脚注 | 正式封面、诚信声明、授权书、AI 使用说明表 |
| `hutb-design` | 湖南工商大学本科毕业设计 | 同 `hutb-thesis`，正文下限 15000 字 | 同上 |
| `hutb-annual` | 湖南工商大学学年论文 | 宋体四号固定 24 磅、正文下限 4000 字、文献 ≥ 5 条 | 正式封面、末页空白评审表 |
| `hutb-course` | 湖南工商大学课程设计报告 | 同 `hutb-annual`，层次编号 `1.` / `1.1` / `1.1.1` | 正式封面、课程原表与评审表 |

**如何适配未收录的高校**：先通过 `run.py extract "../学校模板.docx" --output ../rules.json` 提取本校模板的版式规则（支持 `teacher.extends` 继承 `gb-thesis` 并仅覆写差异项），构建时加上 `--template "../学校模板.docx" --keep-front` 即可无损保留学校官方封面。也欢迎按 [贡献指南](CONTRIBUTING.md) 提交公开格式预设 PR。

---

<a id="faq"></a>
## 常见问题

- **Q：没有编程基础、不熟悉命令行，可以使用吗？**  
  **A**：可以。推荐直接把解压后的技能文件夹放入 Cursor / Claude Code / Codex / Antigravity 的技能目录，以自然语言交互完成全部流程；若不希望在本地安装软件，复制 [web-ai-prompt.md](web-ai-prompt.md) 到 DeepSeek / Kimi / 豆包网页版即可开始写作与审校。
- **Q：交给它课设代码和论文时，截图会自动符合学校论文格式吗？**  
  **A**：会。在本地 Agent 环境中，工具会在隔离副本里运行代码并截取关键界面或实验输出（自动排除账号、密钥与本地路径），随后通过 `figure` 块写入 Word，按学校模板或国标预设自动生成“先引后见”正文引用、原生 `SEQ` 自动图号（如 `图1` 或附录 `图A-1`）、规范图题、`注：...` 图注及图后分析，并强制图与图注同页绑定、按版心宽高自动缩放。
- **Q：电脑未安装 LibreOffice（或只安装了 WPS），还能生成 Word 吗？**  
  **A**：可以。工具会自动降级为 Tier 2 模式，同样输出包含原生公式、开放式三线表、规范插图与自动目录域的 `draft.docx` 及完整验收报告；在 WPS 或 Word 中打开后右键目录选择“更新整个目录”即可刷新页码。
- **Q：使用需要付费 API 吗？论文原稿会不会被上传？**  
  **A**：本地命令行排版、引文对账、模板提取与格式验收完全离线运行，不依赖任何模型 API 密钥，论文原稿不会上传至外部服务器。仅在你显式运行 `cite verify-online` 或 `evidence.py doi` 时，才会发送题名或 DOI 进行在线核查。
- **Q：为什么运行 `examples/quickstart.md` 时返回了 `ok: false`？**  
  **A**：这是刻意设计的 Fail-Closed 门禁演示。`quickstart.md` 仅含正文结论而未绑定来源依据，工具因此拦截定稿，避免未核实草稿被直接交付。运行 `examples/complete.json` 即可看到完整通过的输出。

---

## 文档索引与学术诚信说明

- **进阶文档**：[在线展示页](https://duktig06.github.io/course-design-paper/) · [使用说明](user-guide.md) · [网页 AI 提示词](web-ai-prompt.md) · [运行与截图规范](references/evidence.md) · [高校预设与模板](references/presets.md) · [引文与文献库](references/citation.md) · [数据绑定与生成接口](references/tools.md) · [公式与批注修订](references/workbench.md) · [验收要求](references/quality.md) · [更新日志](CHANGELOG.md)
- **学术诚信与边界**：工具旨在减少格式返工、守住引用规范并提前暴露证据缺口；**原文是否真正支持结论、实验数据是否真实、以及院系对 AI 辅助的具体规定**，仍须由作者本人核实并严格遵守。
- **引文核查范围**：覆盖 GB/T 7714-2015/2025 常见著录问题，支持 APA 7 与 IEEE 正文引文与题录对应关系检查；具体标点、同名作者、页码及 MLA 体例请按院系细则复核。
- **安全与隐私**：使用在线 Agent 前请阅读 [安全说明](SECURITY.md)。

---

## 反馈、贡献与开源协议

- 遇到问题或有功能建议，欢迎在 [GitHub Issues](https://github.com/duktig06/course-design-paper/issues) 反馈（请附环境信息与脱敏合成样例，**切勿上传真实论文、个人信息或学校模板原件**）。
- 欢迎提交 Bug 修复、文档完善或公开高校格式预设，提交 PR 前请查阅 [贡献指南](CONTRIBUTING.md)。
- 如果这个项目对你的课设或论文写作有帮助，欢迎点 Star 支持或参与共建。

本项目基于 [MIT 许可证](LICENSE) 开源。致谢所有贡献者，以及 [python-docx](https://github.com/python-openxml/python-docx)、[LibreOffice](https://www.libreoffice.org/) 和 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) 等开源项目。

---

**English Summary** · `course-design-paper` is an open-source Agent Skill and offline Python toolchain for Chinese coursework, lab reports, and university theses. Given coursework source code, a manuscript draft, and a school template specification, it can run the project in an isolated environment, capture sanitized screenshots of key runtime states, and embed them into Word with academically compliant numbering, captions, notes, and analysis. It converts Markdown into truly editable `.docx` files featuring native OMML equations (no Pandoc required), open three-line tables, GB/T 7714 / APA 7 / IEEE / MLA 9 citation auditing, university template extraction with lossless cover preservation (`--keep-front`), span-level advisor Track Changes, Fail-Closed evidence gates, and an item-by-item compliance report.
