<div align="center">

<img src="https://raw.githubusercontent.com/duktig06/course-design-paper/main/examples/banner.jpg" width="880" alt="course-design-paper · 课设与论文助手">

<h1>course-design-paper · 课设与论文助手</h1>

<p>
  <strong>面向中文课程设计、实验报告与本科/学位论文的开源 Agent Skill + 离线 Python 工具链（v2.0.0）</strong><br>
  零重依赖纯 Python 架构：提交课设源码、初稿与模板标准（含 <code>.doc</code>/<code>.docx</code>）即可零 Node.js 实测截图与专业学术绘图、输出零工具指纹的人工级 Word，并完成版面自愈、拼图视觉终审与逐项验收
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
  <a href="#v2">v2.0 升级亮点</a> ·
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
│   ├─ 装了 Python 3.10+ + LibreOffice（或 Windows 本机 Word/WPS COM）──→ 全自动分页回填 + 三线表验真（Tier 3）
│   └─ 只装了 Python 3.10+（无 LibreOffice/COM）──→ 自动降级生成 draft.docx + 顶部警示验收报告，在 Word/WPS 更新目录（Tier 2）
└─ 纯离线命令行（无 AI 账号）──→ python scripts/run.py build paper.md --out ../out（支持 Markdown-First 直出）
```

---

<a id="v2"></a>
## v2.0.0 架构级全量升级亮点与实测提速

在**零新增核心依赖**且 **100% 向后兼容**既有 CLI / 草稿 / 8 套预设的前提下，v2.0.0 从架构、性能、Word 纯净度、版面自愈、视觉引擎与质检六个维度完成重构：

- **真模块化与极致提速**：核心能力下沉至 `scripts/cdp/`，`run.py` 全面进程内调度，`DocxContext` 单次解析复用；引入**智能单轮分页**、**8 槽位并发安全 LibreOffice Profile 池**、**内容寻址 PDF 磁盘缓存（500 MB LRU）**与线程安全并行出图。
- **零工具指纹的人工级 Word**：彻底移除 `identifier` / `version` 与 `ReportBody` / `ReportCode` 非原生样式，默认自动无损脱敏；克制 `keep_with_next` 消灭满页黑点，`>= 6` 行中等表自动跨页重复表头；修复表头/表体列对齐解耦、参考文献默认左对齐、`note` 前缀幂等去重、可选 `lead`、可定制 `cover_fields`、可配置 `code` 样式与老格式 `.doc` 模板透明转换。
- **有界版面自愈（Auto-Fit）+ 2×3 拼图终审（Contact Sheet）**：自动检测页底大留白、两端对齐拉散、孤立标题、表头异常折行与出界 5 类视觉瑕疵，在严格规则边界内自动修复（至多 2 轮）；自动生成标注异常红框的 `contact-sheet-*.png`，配合 `--fast` 将 Agent 视觉验收 Token 消耗降低 **80% 以上**。
- **零依赖视觉引擎**：新增纯 Python 标准库 Chrome/Edge CDP 截图工具 `run.py capture`（免 Node.js/Playwright，支持 2× Retina、元素裁剪、敏感信息 DOM 打码与 `--serve-cmd --copy-work`）；升级四级降级 6 类学术绘图引擎 `run.py diagram`（架构层、E-R 图、流程图/状态机/调用图、含误差棒与灰度纹样的统计图、300 DPI SVG 与离线 Mermaid）。

| 实测场景（Apple Silicon / Python 3.12 / LibreOffice） | v1.3.0 基线 | v2.0.0 实测 | 提速 / 说明 |
| --- | ---: | ---: | --- |
| 28 页长论文 `run.py check` 统一质检 | `1.449 s` | **`0.350 s`** | **4.14×**（`DocxContext` 单次解析 + 进程内调度） |
| 28 页长论文无目录单轮构建（`toc=False, show_total=True`） | `6.696 s` | **`2.352 s`** | **2.85×**（`render_passes=1`，原地回写总页数域缓存） |
| 28 页长论文温缓存增量构建 | `6.696 s` | **`1.220 s`** | **5.49×**（内容寻址 PDF 缓存 + Profile 复用） |
| 28 页长论文 `--fast` 拼图优先模式 | `6.696 s` | **`1.119 s`** | **5.98×**（Contact Sheet + 仅导异常页高清大图） |
| `examples/complete.json` 温缓存构建 / 质检 | `3.826 s` / `0.468 s` | **`0.340 s`** / **`0.132 s`** | **11.25×** / **3.55×** |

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
| **课设代码运行与论文配图** | 只靠静态看代码“脑补”运行结果，无法截真图，手贴截图常缺图号、图注或分页错位 | **零依赖实测取证 + 6 类学术绘图**：`run.py exec` 记录命令与输出 SHA-256；`run.py capture` 纯 Python 驱动本机 Chrome/Edge CDP 自动启动、脱敏 2× 截图并产出 `figures.json`；`run.py diagram` 一键绘制架构/E-R/状态机/统计图/SVG/Mermaid |
| **Markdown 直出与实验数据核实** | 容易编造文献或手动抄错实验数字，正文引用 `[12]` 与文末脱节 | **Markdown-First + Fail-Closed 门禁**：`run.py build paper.md` 一步编排；`data_bindings` 原生绑定本地 JSON / CSV / `.xlsx` / 只读 SQLite（SHA-256 校验 + 格式化白名单）；缺依据直接拦截定稿 |
| **Word 排版与人工自然度** | 粘贴进 Word 后公式变图片、三线表夹杂竖线、满页黑点与半页大空白、残留工具指纹 | **纯净人工级原生 Word + 版面自愈**：免 Pandoc 原生 OMML 公式、零工具指纹原生样式、`>= 6` 行自动跨页重复表头、有界 `--auto-fit` 自动消除页底大留白、2×3 Contact Sheet 视觉巡检 |
| **高校官方模板适配** | 手工套用格式极易破坏学院封面、诚信声明、编号列表与末页评审表，老 `.doc` 模板打不开 | **三层解耦架构 + `.doc` 透明转换**：8 套声明式 `presets/*.json`；自动将老 `.doc` 模板转为 `.docx` 提取或合并；`--keep-front`/`--keep-back` 自动合并 `numbering.xml` 与安全超链接，支持 `--merge-dry-run` |
| **按导师批注修订论文** | 整段重写导致原有批注丢失，无法向导师交代具体改动 | **原稿只读 + 全区域原生修订**：覆盖正文、表格单元格、页眉页脚与脚注/尾注区，在副本写入 Word Track Changes 并生成修改对照表 |
| **交稿前质量与隐私终检** | 依赖人工翻页，易遗漏页边距偏差、AI 误报套话、作者信息与本地路径泄露 | **逐项验收 + 可配置审稿 + 一键脱敏**：统计语境（如 `p < 0.05`）免误杀、支持 `.cdp-lint.json` 学科白名单、`run.py sanitize` 一键清除作者属性、EXIF 与本地路径 |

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

- **零依赖实测取证与脱敏截图**：在**独立工作副本 + 本机回环地址限制（非操作系统级沙箱；另附可选 [Dockerfile.sandbox](examples/Dockerfile.sandbox)）**下运行项目；`run.py exec` 自动记录命令、退出码、耗时、脱敏日志与 SHA-256 产出 `run-evidence.json`；Web 项目默认使用纯 Python 标准库 `run.py capture` 直连本机 Chrome/Edge CDP（**零 Node.js / Playwright 依赖**，支持 `--serve-cmd --copy-work`、2× Retina、`clipSelector` 元素裁剪、邮箱/Token/路径自动 DOM 打码并输出 `figures.json`，仍保留 `capture.cjs` 作为 `--backend playwright` 可选后端）。
- **符合论文标准的插图与图注排版**：自动以图片形式将实测截图写入 Word 正文（Markdown 支持图注扩展属性 `{width=12 note="..." lead="..." analysis="..."}`），严格落实**正文“先引后见”**（紧邻前段已引用图表时允许省略重复 `lead`）、**规范图号与居中图题**（正文原生 `SEQ` 域 `图1`/`图2`，附录 `图A-1`/`附图1` 独立编号）、**幂等去重图注**（避免“注：图注：”）以及**图后结果分析段落**。
- **四级降级 6 类出版级学术绘图引擎**：`run.py diagram <spec.json|spec.mmd|spec.svg> --out <dir>` 覆盖**分层架构图（`layers`）、E-R 图（`er`）、流程图/状态机/调用图（`flow`/`state`/`callgraph`）、含误差棒与灰度纹样的学术统计图（`bar`/`grouped_bar`/`line`/`scatter`/`box`）、300 DPI SVG 与离线 Mermaid**，按 `SVG+CDP -> Matplotlib -> 增强 Pillow -> SVG` 平滑降级。

### 2. Markdown-First 编译流、多源实验数据绑定与防胡编门禁

- **Markdown-First 一步编排**：将 `draft.json` 退居为内部 IR，支持直接以带 YAML Frontmatter、标准图注属性及同目录 `evidence.json` / `refs.bib` 的 Markdown 文件运行 `run.py build paper.md --out ...`，一键输出通过 `complete` 门禁的可编辑 Word 与验收报告。
- **缺依据拦截与多源数据防篡改绑定**：每条核心论点需绑定本地来源摘录、源码位置或实测记录，缺依据自动拦截定稿；正文 `{{metric}}` 与表格 `from_binding` 支持直接绑定本地 **JSON / CSV / 原生 `.xlsx` / 只读 SQLite（单条 `SELECT` 白名单）**，强制 SHA-256 哈希核验与安全格式化白名单（阻断格式字符串注入与超宽内存 DoS）。
- **可配置正文纯净度与低误报审校**：自动拦截 `[证据...]`、`对应评分项`、Emoji 与未解析 `**加粗**`；对含统计检验语境（如 `p < 0.05`、置信区间、图表引用）自动豁免“显著提升”误报，支持 `.cdp-lint.json` 按学科自定义规则开关与白名单，并分级输出 `error` / `warning` / `style_hint`。

### 3. 零工具指纹原生 Word、免 Pandoc 公式与版面自愈引擎

- **纯净人工级 Word + 严格 LaTeX 转原生 OMML**：彻底移除 `identifier` / `version` 与非原生样式名，默认自动无损脱敏；表头与表体列对齐解耦（新增 `header_align`）、参考文献默认左对齐防 URL 拉散、支持可定制 `cover_fields` 与可配置 `code` 样式；纯 Python 将 LaTeX（含 `aligned`/`cases`/`\limits`/`\nolimits`/`\mathbf{\alpha}`）转为可编辑 OMML 并保留无损源码。
- **版面防御、有界自愈（Auto-Fit）与 Contact Sheet 视觉终审**：
  1. 克制 `keep_with_next`（仅标题、图→图注、表题→表头→首行），彻底消除满页左侧黑点；
  2. `>= 6` 行中等及以上表格自动跨页拆分并每页重复表头（`tblHeader` + `cantSplit`），杜绝整表跳页制造半页空白；
  3. 自动检测页底大留白（> 32%）、两端对齐拉散、孤立标题、表头折行与版心出界 5 类视觉瑕疵；默认开启 `--auto-fit` 自动在严格规则边界内修复（表格自动跨页或图宽 `±12%` 且 `>= 9.5 cm` 微调）；
  4. 自动生成 2×3 标注红框的 `contact-sheet-*.png`，配合 `--fast` 仅单页高清导出异常页，Agent 视觉验收 Token 消耗降低 **80%+**；
  5. 智能单轮分页、8 槽位 LibreOffice Profile 池、内容寻址 PDF 磁盘缓存（500 MB LRU）与并行出图（28 页长论文温缓存构建 **1.22s**、`--fast` **1.12s**、`check` **0.35s**）。

### 4. 8 套声明式高校预设、任意模板提取与无损封面融合（三层架构）

- **声明式预设、`.doc` 自动转换与 PR 脚手架**：全部内置规则抽离为 `presets/*.json` 并由 `presets/schema.json` 自动校验；`extract` 与 `build --template` 对老格式 `.doc` 模板自动调用本机 LibreOffice / Word COM 透明转换；通过 `run.py extract "模板.docx" --as-preset-pr` 一键生成脱敏的社区预设 PR 草稿。
- **无损融合官方原件与合并预检**：`--keep-front` / `--keep-back` 在副本中保留学校官方封面、诚信声明、授权书与末页评审表，自动重映射图片关系、合并 `word/numbering.xml` 编号定义并保留安全 `http(s)` 超链接，支持 `--merge-dry-run` 预检诊断并做 OOXML 完整性强校验。
- **多节独立页码**：原生支持摘要罗马数字连续编号、目录独立分节、正文 `第 X 页 共 X 页` 或阿拉伯数字重编号、附录 `图A-1`/`表A-1` 独立编号与按页圈码脚注。

### 5. 跨论文个人文献库、6 种引文格式与缓存退避在线核验

- **多来源题录导入与一键切换**：支持 Zotero / EndNote / 知网导出文件导入（`.bib` / `.ris` / `.enw` / CNKI `.txt` / CSL `.json`），可沉淀为跨论文复用的本地个人文献库并导出标准 `.bib`；一键切换 `gbt2015`、`gbt2025`、`gbt-ay`、`apa7`、`ieee`、`mla9`。
- **双向对账、版本去重与在线核验**：自动检测漏引、多引、编号乱序与 arXiv 预印本/正式版重复；支持 `cite backlinks` 反向查询引用章节与本地 PDF 原句锚点；显式调用 `cite verify-online` 时支持 `CDP_CITE_CACHE` 本地缓存与 429/5xx 指数退避重试。

### 6. 全区域批注修订、一键隐私脱敏与跨端分层降级

- **全区域安全修订与一键隐私清理**：原稿始终只读，按安全区段在副本写入 Word 原生 `<w:del>`/`<w:ins>` 修订痕迹，覆盖正文、表格单元格、页眉页脚与脚注/尾注区；新增 `run.py sanitize` 一键清除 DOCX 作者/扩展属性、图片 EXIF 与本地路径痕迹。
- **零依赖启动、Windows COM 后端与 Tier 0–3 平滑降级**：统一入口 `scripts/run.py` 自动寻址 `.venv` 与 Python 3.10–3.14 并强制 UTF-8（提供 `requirements.lock` 与 `--minimal` 最小安装档及失败自动回滚）；Windows 无 LibreOffice 时可选自动调用本机 **Word / WPS COM 后端**完成 Tier 3 分页验真（无自动化环境也附带一键更新域操作卡与 VBA 宏）：

| 能力层级 | 本地运行条件 | 自动启用的能力 |
| --- | --- | --- |
| **Tier 0（纯文本）** | 仅浏览器 / 网页 AI | 选题收窄、三级大纲、证据梳理与去 AI 味审稿（复制 `web-ai-prompt.md`） |
| **Tier 1（标准库）** | Python 3.10+（无第三方包） | 完整写作方法、结构审查、引文/文风文本检查、`runner.py` 实测取证与草稿脚手架 |
| **Tier 2（标准 Word）** | Python 3.10+ 与核心依赖（支持 `--minimal`） | Markdown-First 编排、原生公式、三线表、规范插图、模板提取、引文对账、批注修订、一键脱敏与带未分页警示横幅的验收报告 |
| **Tier 3（全自动分页）** | Tier 2 + LibreOffice（或 Windows Word/WPS COM）与中文字体 | 额外启用多轮自动渲染回填目录真实页码、PDF 与逐页预览图、三线表矢量核验与留白检测（输出正式 `report.docx`） |

---

<a id="quickstart"></a>
## 快速开始

根据你的使用习惯，**3 选 1** 即可开始（无需配置任何 API 密钥）：

| 方式 | 适合人群 | 需要准备什么 | 能做什么 |
| --- | --- | --- | --- |
| **方式一：网页 AI 零安装** | 只想立刻试用，不想装软件 | 浏览器（DeepSeek / Kimi / 豆包等） | 选题、列大纲、查文献漏洞、降 AI 味审校 |
| **方式二：装进 AI 编程软件（推荐）** | 习惯对话干活，**发一句话让 AI 自己装** | Cursor / Claude Code / Codex / Antigravity 任选其一 | **自动跑课设代码截图 + 按模板出 Word + 验收报告** |
| **方式三：纯离线命令行** | 不用 AI 账号，只想本地排版 | 电脑装好 Python 3.10+ | 本地一键将 Markdown 排成 Word + 引文核验 + 验收报告 |

---

### 方式一：网页 AI 零安装（1 分钟上手）

不用下载任何文件，直接用浏览器就能开始：

1. 点击打开 [web-ai-prompt.md](web-ai-prompt.md)，点击页面右上角的 **Copy（复制）** 按钮，复制全部内容；
2. 打开 **DeepSeek / Kimi / 豆包 / ChatGPT / Claude** 任意网页版，把刚才复制的内容作为第一条消息发送；
3. 接着把你的题目、课程任务书或论文草稿发给它，即可开始选题、列大纲、补齐证据与审校。

> 网页模式仅负责文本阶段的写作与审稿；若需要**自动运行课设代码截图并直接导出 Word（`.docx`）**，请使用下方方式二或方式三。

---

### 方式二：装进本地 AI 软件，直接说话干活（最推荐）

适合 **Antigravity、Cursor、Claude Code、Codex、OpenCode、Gemini CLI** 等带终端能力的本地 AI 软件。

#### 方法 A：把链接发给 AI，让它自己帮你装（最省事，复制一句话就行）

打开你的本地 AI 软件，**直接复制下面这段话发给它**：

```text
请帮我安装这个技能：https://github.com/duktig06/course-design-paper
请下载它的最新 Release 安装包（或克隆仓库）放到你当前客户端对应的 skills 技能目录中（确保目录内直接包含 SKILL.md 和 scripts/），安装好 Python 排版依赖并做一次环境自检，完成后告诉我如何开始使用。
```

- 如果 AI 弹窗询问是否允许联网或执行安装命令，点**允许**即可；
- 提示安装完成后，**新开一个对话**（或重启软件）让技能生效，随后直接照抄下方 [装好后的常用对话指令](#prompts) 开始写论文、跑代码截图和排版。

<details>
<summary>方法 B：手动下载 .zip 安装（如果 AI 无法联网或更习惯自己放文件，点击展开）</summary>

全程只需 3 步（**不需要安装 Git**）：

**第 1 步：下载并解压安装包**
1. 打开 [最新版本下载页](https://github.com/duktig06/course-design-paper/releases/latest)；
2. 往下滑到 **Assets** 区域，点击下载 `course-design-paper-v2.0.0.zip`（若已有更新版本，下载最新的 `.zip`）；
3. 右键解压，得到一个名为 `course-design-paper` 的文件夹。  
   *注意：点进这个文件夹后，应该直接能看到 `SKILL.md` 和 `scripts` 文件夹；如果多套了一层 `course-design-paper`，请把里面那一层拿出来。*

**第 2 步：把文件夹放进对应 AI 软件的技能目录**

如果下面对应的文件夹还不存在，直接手动新建即可：

| 你用的 AI 软件 | Windows 放置路径（把 `你的用户名` 换成自己电脑的用户名） | macOS / Linux 放置路径 |
| --- | --- | --- |
| **Codex / Antigravity** | `C:\Users\你的用户名\.agents\skills\course-design-paper\` | `~/.agents/skills/course-design-paper/` |
| **Claude Code** | `C:\Users\你的用户名\.claude\skills\course-design-paper\` | `~/.claude/skills/course-design-paper/` |
| **Cursor（放在论文文件夹内）** | `<你的论文文件夹>\.cursor\skills\course-design-paper\` | `<你的论文文件夹>/.cursor/skills/course-design-paper/` |
| **OpenCode / Gemini CLI** | `C:\Users\你的用户名\.opencode\skills\course-design-paper\`（或 `.gemini`） | `~/.opencode/skills/course-design-paper/`（或 `~/.gemini`） |

**第 3 步：重开对话，直接发指令**
- 重新打开你的 AI 软件并新建一个对话；
- 直接照抄下方 [装好后的常用对话指令](#prompts)，把里面的课设代码路径、初稿文件和学校模板换成你自己的文件即可（如需安装 Python 排版依赖，AI 会自动帮你完成）。

</details>

---

### 方式三：纯离线命令行生成 Word（无需 AI 账号）

如果你不想装 AI 客户端，只需装好 Python，3 步即可跑通官方示例并导出 Word：

**准备环境**：若电脑未安装 Python，请先到 [Python 官网](https://www.python.org/downloads/) 下载安装 **Python 3.10 或更高版本**（**Windows 安装时务必勾选窗口最底部的 `Add python.exe to PATH`**）。

**第 1 步：下载并解压**
- 前往 [最新版本下载页](https://github.com/duktig06/course-design-paper/releases/latest)，下载 `course-design-paper-v*.zip` 并解压到任意英文或中文路径（例如桌面或 D 盘）。

**第 2 步：打开终端，粘贴运行 2 条命令**

- **Windows**：双击打开解压后的 `course-design-paper` 文件夹 → 在文件夹空白处**右键 → 在终端中打开**（Win10 可按住 `Shift` 右键选“在此处打开 PowerShell 窗口”），依次运行：
  ```powershell
  py -3 scripts/run.py setup --install --venv .venv --verify
  py -3 scripts/run.py build examples/complete.json --out ../demo-final
  ```
- **macOS / Linux**：打开「终端」，先输入 `cd `（注意后面有个空格），把解压后的 `course-design-paper` 文件夹拖进终端窗口后按回车，再依次运行：
  ```sh
  python3 scripts/run.py setup --install --venv .venv --verify
  python3 scripts/run.py build examples/complete.json --out ../demo-final
  ```

> 两条命令的作用：第 1 条自动安装所需依赖（只需运行一次）；第 2 条用内置示例生成一份完整 Word 与验收报告。运行完即可把 `examples/complete.json` 换成你自己的 Markdown 论文（如 `../paper.md`）。

**第 3 步：打开生成的 Word 与验收报告**
- 回到上一级目录，打开新生成的 `demo-final` 文件夹：
  1. 双击打开 `report.docx`（或 `draft.docx`）即可查看可编辑的规范 Word；
  2. 打开 `compliance-report.md` 查看逐项格式验收结果；
  3. 如果输出的是 `draft.docx`（说明电脑未装 LibreOffice），用 **Word 或 WPS 打开后，右键目录 → 选择“更新域 → 更新整个目录”**，页码会自动刷新。

<details>
<summary>进阶选项：Git 克隆安装、自定义路径与可选扩展（按需展开）</summary>

- **习惯使用 Git 的开发者**，可直接克隆源码仓库：
  ```sh
  git clone https://github.com/duktig06/course-design-paper.git
  cd course-design-paper
  ```
- **检查当前电脑环境层级**：运行 `python3 scripts/run.py setup --check`（Windows 将 `python3` 换为 `py -3`）。
- **自定义路径与扩展**：支持通过环境变量 `CDP_PYTHON` 指定 Python 路径、`SOFFICE` 指定 LibreOffice 路径、`CDP_BROWSER` 指定本机 Chrome/Edge 路径、`CDP_CACHE_DIR` 指定构建缓存目录；需要读取 Excel 评分表时在安装命令后加 `--with-excel`；最小依赖安装可加 `--minimal`；Web 实测截图默认使用零依赖纯 Python Chrome/Edge CDP（无需 Node.js/Playwright，详见 [运行条件](references/runtime.md) 与 [运行与截图规范](references/evidence.md)）。

</details>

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
| **Markdown-First 一步编译 Word 与验收报告** | `python3 scripts/run.py build ../paper.md --out ../paper-out --auto-version`（加速巡检加 `--fast`） |
| **零依赖本机 Chrome/Edge CDP 自动截图** | `python3 scripts/run.py capture ../plan.json ../shots --serve-cmd "python app.py" --cwd ../project --copy-work` |
| **四级降级 6 类专业学术绘图（JSON/Mermaid/SVG）** | `python3 scripts/run.py diagram ../arch.mmd --out ../figs` |
| **运行课设命令并生成含 SHA-256 的实测证据** | `python3 scripts/run.py exec --cwd ../project --copy-work --out ../run-evidence.json -- pytest -q` |
| 体检已有 Word 论文（自动关联同目录 `layout.json`） | `python3 scripts/run.py check "../论文初稿.docx" --summary` |
| 核对 GB/T 7714 引文与文献表 | `python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015` |
| 提取本校空白模板规则（支持 `.doc`/`.docx`） | `python3 scripts/run.py extract "../学校模板.docx" --as-preset-pr --preset-id myuni-thesis --school "示例高校"` |
| 排版并无损保留学校官方封面（支持 `--overwrite`） | `python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front` |
| 模板合并前只读预检诊断 | `python3 scripts/run.py template "../学校模板.docx" --merge-front ../report.docx --merge-dry-run` |
| 预检写错或不支持的 LaTeX 公式 | `python3 scripts/run.py formula check ../paper.json` |
| 一键清理 DOCX 隐私元数据、EXIF 与本地路径 | `python3 scripts/run.py sanitize "../论文.docx" --output ../clean.docx` |
| 将 BibTeX 导入本地个人文献库 | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| 反查每条文献被引用的章节位置 | `python3 scripts/run.py cite backlinks ../paper.json` |
| 查看或校验全部声明式高校预设 | `python3 scripts/run.py presets list` / `python3 scripts/run.py presets validate` |
| 运行快速单测 / 全量回归测试 | `python3 scripts/run.py selftest` / `python3 scripts/run.py selftest --full` |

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
| `csu-thesis` | 中南大学本科毕业论文（公开参考） | 边距 25/25/30/20 mm、宋体小四固定 20 磅、黑体三号一级标题、独立罗马摘要/目录、圈码脚注 | 本校官方封面、原创性声明与授权书 |
| `whu-thesis` | 武汉大学本科毕业论文（公开参考） | 边距 25/25/25/25 mm、宋体小四固定 22 磅、独立罗马摘要/目录、圈码脚注、正文 ≥ 8000 字 | 本校官方封面、原创性声明与授权书 |
| `nju-thesis` | 南京大学本科毕业论文（公开参考） | 边距 25/25/28/22 mm、宋体小四固定 22 磅、黑体三号一级标题、独立罗马摘要/目录、数字脚注 | 本校官方封面、原创性声明与授权书 |

**如何适配未收录的高校**：所有内置预设均以声明式 JSON 存放在 `presets/*.json` 并受 `presets/schema.json` 校验。运行 `run.py extract "../学校模板.docx" --as-preset-pr --preset-id myuni-thesis --school "本校名称"` 即可一键生成规则文件与社区 PR 草稿，构建时加上 `--template "../学校模板.docx" --keep-front`（可用 `--merge-dry-run` 预检）即可无损保留学校官方封面。欢迎按 [贡献指南](CONTRIBUTING.md) 与 [高校预设贡献模板](https://github.com/duktig06/course-design-paper/issues/new?template=preset_request.yml) 补充更多高校规则。

---

<a id="faq"></a>
## 常见问题

- **Q：没有编程基础、不熟悉命令行，可以使用吗？**  
  **A**：可以。推荐直接把解压后的技能文件夹放入 Cursor / Claude Code / Codex / Antigravity 的技能目录，以自然语言交互完成全部流程；若不希望在本地安装软件，复制 [web-ai-prompt.md](web-ai-prompt.md) 到 DeepSeek / Kimi / 豆包网页版即可开始写作与审校。
- **Q：交给它课设代码和论文时，截图会自动符合学校论文格式吗？**  
  **A**：会。在本地 Agent 环境中，工具会在隔离副本里运行代码并截取关键界面或实验输出（自动排除账号、密钥与本地路径），随后通过 `figure` 块写入 Word，按学校模板或国标预设自动生成“先引后见”正文引用、原生 `SEQ` 自动图号（如 `图1` 或附录 `图A-1`）、规范图题、`注：...` 图注及图后分析，并强制图与图注同页绑定、按版心宽高自动缩放。
- **Q：电脑未安装 LibreOffice（或只安装了 Word / WPS），还能生成 Word 吗？**  
  **A**：可以。Windows 端已安装 Microsoft Word 或 WPS 时，可选自动启用 **Windows COM 分页后端**完成目录域更新与 Tier 3 验真；若无 LibreOffice 与 COM 自动化环境，工具会自动降级为 Tier 2 模式，同样输出包含原生公式、开放式三线表、规范插图与自动目录域的 `draft.docx`（验收报告顶部会标注醒目未分页提示），按 [运行条件](references/runtime.md) 中的操作卡或 VBA 宏在 Word / WPS 中“更新整个目录”即可刷新页码。
- **Q：使用需要付费 API 吗？论文原稿会不会被上传？**  
  **A**：本地命令行排版、引文对账、模板提取与格式验收完全离线运行，不依赖任何模型 API 密钥，论文原稿不会上传至外部服务器。仅在你显式运行 `cite verify-online` 或 `evidence.py doi` 时，才会发送题名或 DOI 进行在线核查。
- **Q：为什么运行 `examples/quickstart.md` 时返回了 `ok: false`？**  
  **A**：这是刻意设计的 Fail-Closed 门禁演示。`quickstart.md` 仅含正文结论而未绑定来源依据，工具因此拦截定稿，避免未核实草稿被直接交付。运行 `examples/complete.json` 即可看到完整通过的输出。

---

## 文档索引与学术诚信说明

- **进阶文档**：[在线展示页](https://duktig06.github.io/course-design-paper/) · [演进路线图](https://github.com/duktig06/course-design-paper/blob/main/ROADMAP.md) · [使用说明](user-guide.md) · [网页 AI 提示词](web-ai-prompt.md) · [运行与截图规范](references/evidence.md) · [高校预设与模板](references/presets.md) · [引文与文献库](references/citation.md) · [数据绑定与生成接口](references/tools.md) · [公式与批注修订](references/workbench.md) · [验收要求](references/quality.md) · [更新日志](CHANGELOG.md)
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

**English Summary** · `course-design-paper` (v2.0.0) is an open-source Agent Skill and offline Python toolchain for Chinese coursework, lab reports, and university theses. Built on a modular `scripts/cdp/` architecture with in-process dispatch, single-pass `DocxContext` auditing, persistent LibreOffice profile pooling, and content-addressed PDF caching, it produces pure human-grade, zero-fingerprint native Word documents (`.docx`) with bounded Auto-Fit whitespace repair, 2x3 Contact Sheet visual inspection, transparent legacy `.doc` template conversion, zero-dependency pure-Python Chrome/Edge CDP loopback screenshot capture (`run.py capture`), and a 4-tier 6-type academic diagram engine (`run.py diagram`: architecture layers, E-R, flow/state/callgraph, statistical charts with error bars & grayscale hatches, SVG, and offline Mermaid). It preserves 100% backward compatibility with Markdown-First builds, native OMML equations, GB/T 7714 / APA / IEEE citation auditing, 8 declarative university presets, and Fail-Closed compliance reporting.
