<div align="center">

<img src="examples/banner.jpg" width="880" alt="课设与论文助手 · Word 排版 · 引文核对 · 格式验收">

<h1>course-design-paper · 课设与论文助手</h1>

<p>
  <strong>面向中文课程设计、实验报告与本科/学位论文的开源 Agent Skill + Python 工具链</strong><br>
  把 Markdown 初稿排成<strong>真正可编辑的规范 Word</strong>，交稿前自动核对<strong>引文、实验数据、原生公式与学校格式</strong>
</p>

<p>
  <a href="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml"><img src="https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg" alt="持续集成"></a>
  <a href="https://github.com/duktig06/course-design-paper/releases/latest"><img src="https://img.shields.io/github/v/release/duktig06/course-design-paper?color=164365" alt="最新发行版"></a>
  <a href="https://duktig06.github.io/course-design-paper/"><img src="https://img.shields.io/badge/%E5%AE%A3%E4%BC%A0%E5%B1%95%E7%A4%BA%E9%A1%B5-%E5%9C%A8%E7%BA%BF%E8%AE%BF%E9%97%AE-D94B2B" alt="在线宣传展示页"></a>
  <a href="references/runtime.md"><img src="https://img.shields.io/badge/Python-3.10%2B-164365" alt="Python 3.10+"></a>
  <a href="SKILL.md"><img src="https://img.shields.io/badge/Agent%20Skill-%E5%85%BC%E5%AE%B9%E5%A4%9A%E5%AE%A2%E6%88%B7%E7%AB%AF-1F7A54" alt="Agent Skill"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-237852" alt="MIT 许可证"></a>
</p>

<p>
  <a href="https://duktig06.github.io/course-design-paper/"><strong>🌐 在线宣传展示页</strong></a> ·
  <a href="#preview">👀 实拍效果</a> ·
  <a href="#advantages">✨ 核心优点</a> ·
  <a href="#features">🧰 功能全景</a> ·
  <a href="#quickstart">🚀 小白上手</a> ·
  <a href="#prompts">💬 对话示例</a> ·
  <a href="#presets">🏫 高校适配</a> ·
  <a href="#faq">❓ 常见问题</a>
</p>

</div>

---

> **给第一次打开 GitHub 的同学一句话说明**：
> 写课设、实验报告或毕业论文时，最折磨人的从来不是“想不出怎么写”，而是**改完稿后的反复返工**——删了两段话目录页码全乱、三线表莫名多出虚线、公式黏贴进 Word 变成糊掉的图片、文末参考文献和正文编号对不上、导师发来几十条批注改完不知道漏了哪条……
>
> **`course-design-paper` 就是专门解决这些痛点的免费开源工具**：它既可以装进 **Codex / Claude Code / Cursor / Antigravity** 里用大白话直接指挥，也可以在电脑上独立运行（**完全离线、无需模型 API 密钥、不花一分钱**）；如果你**不想装任何软件**，也能直接复制提示词到 DeepSeek / Kimi / 豆包网页版立刻试用。

---

<a id="preview"></a>
## 👀 眼见为实：排出来的 Word 与验收报告

### 1. 13 秒全流程实测演示

运行一条命令，从初稿自动生成 **3 页可编辑 Word（封面 + 自动目录 + 开放式三线表正文）**，并输出 **10 项通过、0 项未通过、1 项待人工确认** 的逐项格式验收报告：

<div align="center">
  <img src="examples/demo.gif" width="860" alt="13 秒演示：运行完整示例、生成带开放式三线表的 Word 正文，并输出 10 项通过的逐项验收报告。">
</div>

### 2. 真实输出直览（无需跳转，直接看效果）

<table>
  <thead>
    <tr>
      <th width="50%">📄 自动生成的 Word 正文实拍（可二次编辑）</th>
      <th width="50%">📋 同步生成的《逐项格式验收报告》实测摘录</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <td align="center" valign="top">
        <img src="examples/preview.png" alt="生成的 Word 正文实拍：规范标题、宋体与 Times New Roman 混排、开放式三线表、表注与页码">
        <br><sub>A4 版面 · 宋体/TNR 混排 · 开放式真三线表 · 自动目录与页码</sub>
      </td>
      <td valign="top">
        <p><strong>待检文件</strong>：<code>report.docx</code>（物理页 3 页，正文第 1 页起编）</p>
        <p><strong>汇总统计</strong>：✅ 通过 <strong>10 项</strong> ｜ ❌ 未通过 <strong>0 项</strong> ｜ ⚠️ 待人工核查 <strong>1 项</strong> ｜ ➖ 不适用 <strong>2 项</strong></p>
        <table>
          <thead>
            <tr>
              <th>检查项</th>
              <th>实测结果</th>
              <th>状态</th>
            </tr>
          </thead>
          <tbody>
            <tr><td>OOXML 包完整性</td><td>无结构报错</td><td>✅ 通过</td></tr>
            <tr><td>页面与页边距</td><td>A4 · 30/25/30/20 mm</td><td>✅ 通过</td></tr>
            <tr><td>自动目录与页码</td><td>原生 TOC 域 · 起始=1</td><td>✅ 通过</td></tr>
            <tr><td>正文与一级标题</td><td>宋体/TNR 12pt/14pt 1.5倍行距</td><td>✅ 通过</td></tr>
            <tr><td>表格边框样式</td><td>开放式三线表 (<code>three</code>)</td><td>✅ 通过</td></tr>
            <tr><td>证据一致性审计</td><td>0 项阻断错误，0 项漏依据</td><td>✅ 通过</td></tr>
            <tr><td>LibreOffice 分页</td><td>目录页码与实测物理页一致</td><td>✅ 通过</td></tr>
            <tr><td>学校封面专项复核</td><td>提示用 <code>--keep-front</code> 保留原封面</td><td>⚠️ 待核查</td></tr>
          </tbody>
        </table>
        <p>📎 查看原始文件：<a href="examples/complete.json">样例数据</a> · <a href="examples/preview.png">高清正文图</a> · <a href="examples/compliance-report.md">完整验收报告</a></p>
      </td>
    </tr>
  </tbody>
</table>

---

<a id="advantages"></a>
## ✨ 为什么它比普通 AI 厉害？

普通大模型擅长生成流畅段落，但一到学校真实交稿场景，很容易在**胡编文献、格式崩坏、破坏封面、丢痕改稿**上翻车。`course-design-paper` 把学术写作规范与工程化校验做成了可验证闭环：

| 交稿高频崩溃瞬间 | 普通 AI 对话的常见翻车 | `course-design-paper` 的工程解法 |
| --- | --- | --- |
| **📚 文献与实验数据核实** | 容易编造不存在的文献，或正文引 `[12]` 文末找不到 | **Fail-Closed 门禁**：缺依据直接拦截定稿，只出 `draft.docx` 与缺口清单；GB/T 7714 双向对账 |
| **📐 Word 排版与数学公式** | 复制到 Word 后样式全乱、公式变图片、三线表带虚线 | **纯 Python 原生生成**：免 Pandoc 将 LaTeX 转 Word 原生可编辑 OMML 公式，真三线表 + 多节页码 |
| **🏫 适配自己学校的模板** | 手动调格式极易把学院封面、诚信声明、评审表改坏 | **三层解耦架构**：一键提取本校 `.docx` 规则，`--keep-front` 无损保留官方封面与声明页 |
| **✍️ 按导师批注修改论文** | 让 AI 重写一整段后，批注丢失、说不清改了哪里 | **原稿只读 + 原生修订**：在副本写入 Word 修订痕迹（Track Changes）+ 输出修改对照表 |
| **🧹 浓重 AI 味与过程残留** | 正文塞满 `1. **xxx**：` 清单体、空话套话和 `[证据]` 残留 | **纯净度与去 AI 味质检**：自动抓过程元信息残留、机械清单体、异常局部加粗与高频 AI 套话 |
| **🔎 交稿前逐项终检** | 靠肉眼一页页翻，漏查页边距、页尾孤立标题和占位符 | **逐项格式验收报告**：对照规范输出“要求 vs 实测”表格 + LibreOffice 逐页预览图 |

### 全流程工作方式

```mermaid
flowchart LR
    A["1. 输入材料<br/>Markdown / 已有 Word<br/>本校模板 / BibTeX / 实验数据"] --> B["2. 核查与对账<br/>证据门禁 · 引文双向核对<br/>公式校验 · 数据 SHA-256 绑定"]
    B --> C["3. 原生排版引擎<br/>OMML 公式 · 开放式三线表<br/>多节页码 · 保留学校原封面"]
    C --> D["4. 可验收交付<br/>可编辑 report.docx<br/>逐项验收报告.md + 分页图"]
```

### 你现在处于哪个阶段？它都能直接帮你

| 你现在的处境 | 直接交给它做什么 | 交付给你什么 |
| --- | --- | --- |
| **刚拿到题目，无从下手** | 帮我收窄研究问题、列三级大纲、列清需要准备哪些实验/资料 | 可操作选题方案 + 缺失证据清单（绝不提前瞎编结果） |
| **写好了 Markdown 初稿** | 套用国标或本校模板，一键转成符合规范的 Word | 可编辑 `.docx`（原生公式/三线表/自动目录）+ 验收报告 |
| **已经写好 Word，快交稿了** | 不重排，直接做一次交稿前“全身检查” | 格式偏差、GB/T 7714 引文错漏、占位符与 AI 套话体检清单 |
| **收到导师一堆 Word 批注** | 原稿不动，按批注在副本里改，标清改了什么、哪里还缺数据 | 带 Word 原生修订痕迹的副本 + Markdown 修改对照表 |
| **学院发了空白 Word 模板** | 先提取模板里的页边距/字体/页眉规则，排好后保留学校封面 | 提取出的规则文件 + 融合学校官方封面/评审表的最终副本 |
| **不想装 Python / 借别人电脑** | 直接在浏览器用网页 AI 写提纲、理证据、做审稿 | 复制仓库里的网页 AI 通用提示词即刻开用 |

---

<a id="features"></a>
## 🧰 六大硬核能力全景

### 1. 🛡️ Fail-Closed 防胡编门禁 + 实验数据防篡改绑定
- **缺依据不放行**：每条核心论点需绑定本地来源摘录、代码位置或实测记录；资料不全时自动拦截定稿，只输出 `draft.docx` 并给出定位到具体字段的 `blocking_errors` 与 `next_actions`。
- **正文数值与实验数据同源**：支持用 `{{metric}}` 与表格 `from_binding` 直接读取本地 JSON / CSV 实验结果并校验 SHA-256 哈希，原始实验数据一旦更新，自动提醒复核正文数值。
- **正文纯净度守卫**：自动拦截 `[证据...]`、`对应评分项`、Emoji、未解析 `**加粗**` 等过程元信息泄漏，并检出机械清单体与高频 AI 套话。

### 2. 📐 免 Pandoc 原生 Word 公式 + 开放式三线表 + 七项排版防御
- **严格 LaTeX → Word 原生 OMML 公式**：不依赖 Pandoc，纯 Python 将行内/块级公式转为 Word 原生可编辑公式，完整支持多行对齐（`aligned`/`align`/`gather`/`split`）、分段函数（`cases`）、数学集合字体（`\mathbb`/`\mathcal`/`\boldsymbol` 等）；写错命令直接给出拼写修正建议并阻止定稿，原始 LaTeX 源码无损保存在 `.docx` 内支持随时反查。
- **七项自动排版防御**：
  1. 图片与图注强制绑定不分离；
  2. 章节标题防页尾孤立；
  3. 图片按版心宽高双重自动缩放防出界；
  4. 超过 12 行的长表自动跨页拆分并每页重复表头（短表保持整表同页）；
  5. 单行公式过宽自动预警；
  6. 全样式显式开启孤行控制（`widowControl`）；
  7. PDF 渲染期自动检测页尾孤立标题与异常大面积留白。

### 3. 🏫 任意高校模板提取 + 无损保留学校官方封面（三层架构）
- **一键读懂学校模板**：把任意高校的空白 `.docx` 模板交给 `extract`，自动提取页边距、纸张、分节、页眉、正文与各级标题字号行距。
- **无损保留学校原件**：用 `--keep-front` / `--keep-back` 在本地副本中完整保留学校官方封面、诚信声明、版权授权书与末页评审表，自动重映射图片关系并做 OOXML 完整性强校验。
- **多节独立页码**：原生支持摘要罗马数字连续编号、目录独立分节、正文 `第 X 页 共 X 页` 或阿拉伯数字重编号、附录 `图A-1`/`表A-1` 独立编号与按页圈码脚注。

### 4. 📚 跨论文个人文献库 + 6 种学术引文格式一键切换
- **多来源一键导入**：支持 Zotero / EndNote / 知网导出文件导入（`.bib` / `.ris` / `.enw` / CNKI `.txt` / CSL `.json`），可沉淀为跨论文复用的本地个人文献库并反向导出标准 `.bib`。
- **6 种引文标准一键切换**：支持 `gbt2015`、`gbt2025`、`gbt-ay`（著者年份）、`apa7`、`ieee`、`mla9`，同步更新正文引文标记与文末文献表。
- **双向对账与智能去重**：自动抓漏引、多引、编号乱序、越界组合引文；自动识别同一文献的 arXiv 预印本与正式发表版并推荐保留正式版；支持按章节/段落反查每条文献的引用位置（`backlinks`）以及绑定本地 PDF 页码原句锚点。

### 5. ✍️ 导师批注 Span-level Word 原生修订闭环
- **原件永远只读**：扫描导师批注线程与对应段落位置，仅在副本中修改。
- **安全区段原生修订**：按段内安全区段写入 Word 原生 `<w:del>`/`<w:ins>` 修订痕迹与回复批注，精准避开段落内已有的引文域、交叉引用、脚注与超链接，并自动输出 Markdown 修改对照表，待补实验数据处保留批注不擅自编造。

### 6. ⚡ 零依赖智能启动 + 跨端 Tier 0–3 平滑降级
- **自动配好环境**：统一入口 `scripts/run.py` 仅用 Python 标准库编写，自动寻址 `.venv` 与 Python 3.10+ 并强制 UTF-8（彻底告别 Windows 中文乱码）。
- **缺啥都不崩溃（Tier 0–3 自动降级）**：

| 能力层级 | 你电脑的环境 | 能做什么 |
| --- | --- | --- |
| **Tier 0（零安装）** | 只有浏览器 / 网页 AI | 选题收窄、三级大纲、证据梳理、降 AI 味审稿（复制 `web-ai-prompt.md`） |
| **Tier 1（基础文本）** | 仅有文本 AI / 低于 Python 3.10 | 完整写作方法、结构审查、修改清单与草稿规划 |
| **Tier 2（标准 Word）** | Python 3.10+ 与依赖包 | **全部 Word 生成、原生公式、三线表、模板提取、引文对账、批注修订与验收报告**（生成 `draft.docx`，在 Word/WPS 更新一次目录即可） |
| **Tier 3（全自动分页）** | Tier 2 + LibreOffice 与中文字体 | 额外解锁 **多轮自动渲染回填目录真实页码 + PDF + 逐页高清预览图 + 布局留白检测**（输出正式 `report.docx`） |

---

<a id="quickstart"></a>
## 🚀 小白 3 分钟上手（三种使用方式）

不需要懂编程，选最顺手的一种方式即可开始：

### 方式一：装进 AI 客户端，直接打字对话（最推荐 ⭐）

兼容所有遵循开放 Agent Skills 规范的本地 AI 工具：

1. **下载安装包**：去 [GitHub Releases 最新版本](https://github.com/duktig06/course-design-paper/releases/latest) 下载 `course-design-paper-v1.1.0.zip` 并解压（或使用 `git clone`）。
2. **放到对应目录**（确认文件夹里面直接能看到 `SKILL.md` 和 `scripts/`）：

| 你用的 AI 客户端 | 把解压后的 `course-design-paper` 文件夹放到这里 |
| --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` |
| **Claude Code** | `~/.claude/skills/course-design-paper/` |
| **Cursor（项目级）** | `<你的项目>/.cursor/skills/course-design-paper/` |
| **OpenCode / Gemini CLI** | `~/.opencode/skills/course-design-paper/` 或 `~/.gemini/skills/course-design-paper/` |

3. **重新打开一个新对话**，直接把你的任务书、初稿、学校模板发给 AI 即可！（参考下方可直接复制的对话示例）

---

### 方式二：不想装任何软件？网页 AI 零安装直接用

只用 **DeepSeek / Kimi / 豆包 / ChatGPT / Claude 网页版** 也能获得同款的学术约束、防胡编和去 AI 味审校规范：

1. 打开仓库里的 [web-ai-prompt.md](web-ai-prompt.md)，全选复制里面的提示词；
2. 粘贴到任意网页 AI 对话框作为第一条消息发送；
3. 接着把你的题目、任务书或草稿发给它即可开始选题、列大纲、梳理论据和审稿。

---

### 方式三：独立 Python 命令行（无需任何 AI 账号，100% 本地离线）

准备 Git 和 Python 3.10+，4 行命令就能亲眼跑出上面展示的 Word 正文与验收报告：

**macOS / Linux 终端：**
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
> Windows 用户在运行下文其他命令时，只需把 `python3` 换成 `py -3`。

**运行完成后去哪看结果？**
打开上一级目录里的 **`../demo-final/`**：
- 先看 **`验收报告.md`**，所有通过项与待复核项一目了然；
- 再打开终端输出中 `output_docx` 指向的 Word 文件：
  - 装了 LibreOffice 与中文字体（Tier 3）时：生成 **`report.docx`**、**`check.pdf`** 和逐页预览图；
  - 没装 LibreOffice（Tier 2）时：生成 **`draft.docx`**，用 Word 或 WPS 打开后右键目录点 **“更新域 → 更新整个目录”** 即可。

> **可选环境变量与扩展依赖**：用 `python3 scripts/run.py setup --check` 查看本机能力层级；可用 `CDP_PYTHON` 指定 Python 路径、`SOFFICE` 指定 LibreOffice 路径；需要读取 Excel 评分表时安装命令加 `--with-excel`；仅网站自动截图功能需要 Node.js 18+ 和 Playwright（详见 [运行条件](references/runtime.md)）。

---

<a id="prompts"></a>
## 💬 装好后怎么对 AI 说话？（直接复制改文件名）

**场景 1：按本校模板排版毕业论文（保留学校官方封面）**
> 请用 course-design-paper 检查我的初稿和学院模板。先列出模板与任务书冲突的地方，再在副本中排版并保留原封面。核对文献编号和表格里的实验数据，交付可编辑的 Word、验收报告和待确认事项。

**场景 2：按导师批注修改 Word（原稿只读 + 原生修订痕迹）**
> 只读原稿，先列出导师批注内容与段落位置。只在副本中写入 Word 原生修订痕迹，并给出修改对照表；需要我补充实验数据或原文的地方保留批注，不要替我编造数值。

**场景 3：刚拿到题目，先收窄选题和列大纲（不生成 Word）**
> 我想研究校园二手交易中的信息过期问题，目前只有题目和评分表。请列出两个可操作的研究问题、核心变量、所需实测记录与可能的反例，不要提前填写实验结果。

**场景 4：快交稿了，离线核对 GB/T 7714 引文与题录**
> 当前离线环境，请核对这篇 Word 论文的 GB/T 7714 参考文献格式与正文引文编号是否一一对应，标出漏引、多引、编号乱序与重复题录，不要直接改动我的原件。

---

## 🛠️ 已有初稿？常用命令行速查

在仓库目录下运行（把路径换成你自己的文件，**正式论文请放在仓库目录外**）：

| 你想做什么 | 运行这条命令 |
| --- | --- |
| **一键体检已有 Word 论文** | `python3 scripts/run.py check "../论文初稿.docx" --summary` |
| **核对 GB/T 7714 引文与文献表** | `python3 scripts/run.py cite audit "../论文初稿.docx" --standard gbt2015` |
| **提取本校空白模板的排版规则** | `python3 scripts/run.py extract "../学校模板.docx" --output ../rules.json` |
| **把 Markdown 导入为论文草稿** | `python3 scripts/run.py init --from-md ../paper.md --preset gb-thesis --no-cover --output ../paper.json` |
| **排版并无损保留学校官方封面** | `python3 scripts/run.py build ../paper.json --out ../paper-out --template "../学校模板.docx" --keep-front` |
| **预检写错或不支持的 LaTeX 公式** | `python3 scripts/run.py formula check ../paper.json` |
| **把 BibTeX 导入个人文献库** | `python3 scripts/run.py bib import ../library.json ../refs.bib` |
| **反查每条文献被引用的章节位置** | `python3 scripts/run.py cite backlinks ../paper.json` |
| **查看全部内置高校/国标预设** | `python3 scripts/run.py presets list` |

> **想亲眼验证“防胡编拦截”有多严？** 仓库自带一份缺少推导依据的 [examples/quickstart.md](examples/quickstart.md)，运行以下两条命令：
> ```sh
> python3 scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output ../draft.json
> python3 scripts/run.py build ../draft.json --out ../demo-draft
> ```
> 工具会按预期拦截定稿（返回 `ok: false`），只产出 `draft.docx`，并列出具体缺漏项 `blocking_errors` 与补齐步骤 `next_actions`。

> **关于 `--keep-front` 保留学校原封面**：PDF 和验收报告针对**合并前的正文**，合并副本会额外做 OOXML 结构完整性检查；请在最终合并副本中用 Word / WPS 更新一次域，并复核分节、页码与签署页。

---

<a id="presets"></a>
## 🏫 内置预设与任意高校模板适配

本公开仓库严格遵守**三层合规架构**（**通用引擎 + 公开格式规则 + 用户自备素材**），**绝不夹带任何学校校徽、校名图或官方原表**；你的私有模板与论文原稿始终留在自己电脑上。

| 预设 ID | 适用范围 | 核心内置规则 | 需用户自备的学校原件 |
| --- | --- | --- | --- |
| `gb-thesis` | **任意高校通用中文学位论文起点** | 独立中英文摘要罗马页码、独立目录、固定 22 磅正文、开放式三线表、附录独立编号 | 本校官方封面、诚信声明、授权书 |
| `hutb-thesis` | 湖南工商大学本科毕业论文 | A4（30/25/30/20 mm）、宋体小四固定 22 磅、黑体四号一级标题、双语摘要罗马页码、正文“第X页 共X页”、附录 `图A-1`/`表A-1`、按页圈码脚注 | 正式封面、诚信声明、授权书、AI 使用说明表 |
| `hutb-design` | 湖南工商大学本科毕业设计 | 同 `hutb-thesis`，正文下限 15000 字 | 同上 |
| `hutb-annual` | 湖南工商大学学年论文 | 宋体四号固定 24 磅、正文下限 4000 字、文献 ≥ 5 条 | 正式封面、末页空白评审表 |
| `hutb-course` | 湖南工商大学课程设计报告 | 同 `hutb-annual`，层次编号 `1.` / `1.1` / `1.1.1` | 正式封面、课程原表与评审表 |

**我们学校不在列表里怎么办？**
只需两步即可适配任意高校：先用 `run.py extract "../学校模板.docx" --output ../rules.json` 提取你们学校的版式规则（支持 `teacher.extends` 继承 `gb-thesis` 只覆盖差异项），生成时加上 `--template "../学校模板.docx" --keep-front` 即可无损保留学校官方封面！也欢迎按 [贡献指南](CONTRIBUTING.md) 为自己学校提交公开格式预设 PR。

---

<a id="faq"></a>
## ❓ 小白常见问题 FAQ

- **Q：我完全不会写代码，也没用过 GitHub，能用吗？**  
  **A**：完全可以。最省事的方式是把解压后的文件夹放进 Cursor / Claude Code / Codex / Antigravity 的技能目录，然后用大白话对话；如果什么软件都不想装，直接复制 [web-ai-prompt.md](web-ai-prompt.md) 到 DeepSeek / Kimi / 豆包网页版就能立刻用。
- **Q：电脑没装 LibreOffice（或只装了 WPS），还能用吗？**  
  **A**：可以！工具会自动降级为 Tier 2 模式，同样能生成带原生公式、开放式三线表和自动目录域的 `draft.docx`，并输出完整验收报告；你只需在 WPS 或 Word 里打开文档右键点一下“更新整个目录”即可。
- **Q：使用需要花钱买 API 吗？会不会泄露我的论文？**  
  **A**：命令行排版、引文对账、模板提取和格式验收 **100% 本地离线运行，不需要任何模型 API 密钥**，你的论文原稿不会上传到任何服务器。仅在你主动执行 `cite verify-online` 或 `evidence.py doi` 时才会发送题名或 DOI 查验。
- **Q：为什么拿 `examples/quickstart.md` 测试时返回了 `ok: false`？**  
  **A**：这是专门设计的 **Fail-Closed 防胡编演示**！因为 `quickstart.md` 只有文字结论、没有绑定论据来源，工具故意拦截它防止“未核实草稿被误当定稿交上去”。对比运行 `examples/complete.json` 就能看到完整通过效果。

---

## 📖 进阶文档与学术诚信提醒

- **详细文档**：[🌐 在线宣传展示页](https://duktig06.github.io/course-design-paper/) · [使用指南](user-guide.md) · [网页 AI 提示词](web-ai-prompt.md) · [学校预设与模板](references/presets.md) · [引文与文献库](references/citation.md) · [数据绑定与生成接口](references/tools.md) · [公式与导师批注修订](references/workbench.md) · [验收清单](references/quality.md) · [更新日志](CHANGELOG.md)
- **学术诚信与边界**：工具帮你减少格式返工、守住引用规范并提前暴露证据缺口；**原文是否真正支持结论、实验数据是否真实、以及课程允许怎样使用 AI**，仍需作者本人核实并遵守院系规定。
- **引文核查范围**：覆盖 GB/T 7714-2015/2025 常见著录问题，支持 APA 7 与 IEEE 正文引文与题录对应关系检查；具体标点、同名作者、页码及 MLA 体例请按院系细则复核。
- **安全与隐私**：使用在线 Agent 前请阅读 [安全说明](SECURITY.md)。

---

## 🤝 反馈、贡献与开源致谢

- 遇到问题或有建议？欢迎前往 [GitHub Issues](https://github.com/duktig06/course-design-paper/issues) 反馈（请附环境信息和脱敏合成样例，**切勿上传真实论文、个人信息或学校模板原件**）。
- 欢迎提交 Bug 修复、文档改进或公开的高校格式预设，提交 PR 前请先阅读 [贡献指南](CONTRIBUTING.md)。
- 如果这个项目帮你少熬了一个通宵，欢迎点一颗免费的 **Star ⭐** 支持一下！

本项目采用 [MIT 许可证](LICENSE) 开源。感谢所有贡献者，以及 [python-docx](https://github.com/python-openxml/python-docx)、[LibreOffice](https://www.libreoffice.org/) 和 [pypdfium2](https://github.com/pypdfium2-team/pypdfium2) 等优秀开源项目。

---

**English Summary** · `course-design-paper` is an open-source Agent Skill and standalone offline Python CLI for Chinese coursework, lab reports, and university theses. It converts Markdown into truly editable Word (`.docx`) documents featuring native OMML equations (no Pandoc required), open three-line academic tables, GB/T 7714 / APA 7 / IEEE / MLA 9 citation auditing, university template rule extraction with lossless cover preservation (`--keep-front`), span-level advisor Track Changes, Fail-Closed evidence gates, and an item-by-item compliance report.
