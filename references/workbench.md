# 专项工具

## 1. 原稿改稿、Word 修订（Track Changes）与批注工作流

修改现成稿或固定模板时，**保留原件，只在副本上操作**。导师批注改稿推荐采用**三件套闭环**：① 扫描全部批注线程与锚点原文 → ② 在副本写入原生 Word 修订痕迹（`mode: "track"`）方便逐条审阅，同时输出**修改对照表（批注编号｜原句定位｜修改动作｜依据｜状态）** → ③ 确认无误后用 `clean` 导出干净提交版（清除已解决批注、接受修订并脱敏元数据）。

- **扫描结构、批注线程与修订**：
  - 摘要扫描（省上下文）：`python scripts/template.py input.docx --summary`
  - 完整扫描（留本地按段查阅）：`python scripts/template.py input.docx > scan.json`
  - `comments` 自动解析 `author`、`date`、`status`（`pending`/`resolved`，读取 `commentsExtended.xml`）、`parent_id`（嵌套回复链）以及 `anchor.quote`（批注精确高亮选区文字）。
- **任意高校 Word 模板规则提取与原封面保留（三层架构，支持 `.docx` 与老格式 `.doc` 透明自动转换）**：
  - 提取模板页边距、分节、页眉页脚、正文/标题/目录/表头/表体/表注样式为可直接复用的 `teacher.rules`（传入 `.doc` 时自动调用 LibreOffice 或 Windows Word/WPS COM 转换临时副本）：
    `python scripts/run.py extract "学校模板.docx" --output extracted_rules.json`
  - 原样保留学校官方封面、校徽及诚信声明/授权书等前置页，融合到新生成的正文稿前（自动重映射图片关系并强制 OOXML 校验，原模板只读）：
    `python scripts/template.py "学校模板.docx" --merge-front "check-out/report.docx" --output "融合封面版.docx"`
  - 若需精确指定模板前置页截断位置，可附加 `--front-until <元素数>`。
- **OOXML 结构完整性校验**：
  - `python scripts/template.py input.docx --validate` 检查全部 XML/rels 合法性、内部引用目标是否存在、书签配对、批注 ID 对应及修订节点合规性。写入副本前也会自动强制校验（Fail-Closed）。
- **预生成修改计划（推荐，自动填好 `sha256`）**：
  - `python scripts/init_draft.py --plan-docx input.docx --plan-mode track --output plan.json`（`--plan-mode` 可选 `track`/`replace`/`comment`/`clean`）
- **定点修改 / 原生修订痕迹 / 写入审阅批注 / 终稿脱敏清理**：
  - 预检差异（不写文件）：`python scripts/template.py input.docx --plan plan.json`
  - 写入新副本：`python scripts/template.py input.docx --plan plan.json --output copy.docx`
  - 计划 JSON 按需组合以下字段：
    ```json
    {
      "sha256": "原件摘要值",
      "mode": "track",
      "author": "修订助手",
      "replace": {"唯一待改原文": "修改后的文字"},
      "comments": [{"target": "需复核原文", "text": "此处缺少样本分母说明"}],
      "format": [{"index": 3, "role": "body"}],
      "format_all": {"roles": ["body", "h1", "h2", "h3"], "skip_complex": true},
      "config": {"profile": "teacher", "teacher": {"rules": [], "criteria": [{"item": "局部排版", "source": "用户", "status": "pending"}]}},
      "clean": {"metadata": true, "comments": false, "accept_revisions": false}
    }
    ```
  - `mode` 默认 `"replace"`（静默覆盖）；设为 `"track"` 或使用 `"track_replace"` 时自动生成 Word 原生 `<w:del>`/`<w:ins>` 修订痕迹并保留原有字体样式，同时返回 `change_log` 与可直接粘贴的 Markdown 修改对照表 `change_log_markdown`。采用段内安全区段切分（span-level），即使同一段落含 `[1]` 引文域、图表交叉引用、脚注、超链接或已有批注/修订，也可安全修订或批注其他纯文本区段；仅当目标跨越或位于域/链接/已有修订内部时中止并提示改用 Word 局部编辑。
  - `format_all` 支持按样式名映射（默认含 `Normal`/`正文`/`ReportBody`/`Heading 1~3`/`标题 1~3` 或自定义 `style_map`）批量规范全稿字体、字号、行距与缩进，设 `skip_complex: true` 自动跳过复杂段并列出 `formatted_skipped` 清单。
  - `comments` 用于“独立审稿模式”，在副本写入原生页边批注而不改动正文。
  - `clean` 仅在明确准备最终提交副本时启用：`metadata` 清除作者/公司等隐私元数据并剥离嵌入图片 EXIF，`comments` 清除所有批注部件与锚点，`accept_revisions` 接受全部修订并关闭 `settings.xml` 中的修订跟踪（`trackRevisions`）产出干净提交版。**切勿未经确认自动接受导师未决修订。**

## 2. 一键综合质检、跨会话续写与文种评测（`.docx` / `.md`）

- **一键质检与逐项格式验收报告**：串联 OOXML 校验、生成/证据审计、格式规范逐项对比、引文双向对账（GB/T 7714）与独立文稿体检，输出按优先级排序的 `next_actions` 与 Markdown 格式验收报告：
  ```sh
  python scripts/check_all.py "稿件.docx" --summary
  python scripts/check_all.py "check-out/report.docx" --draft draft.json --layout check-out/layout.json --compliance-md "格式验收报告.md" --summary
  python scripts/compliance_report.py "稿件.docx" --preset hutb-thesis --format md
  ```
### 长篇续写

已有 JSON 用下面的导入命令。全新任务改用 `python scripts/session.py init "论文工作区" --type "毕业论文" --title "题目"` 等适用预设。

```sh
python scripts/session.py init "论文工作区" --draft "原稿.json"
python scripts/session.py brief "论文工作区" --compact
python scripts/session.py check-chapter "论文工作区" 1
python scripts/session.py lock "论文工作区" 1
python scripts/session.py merge "论文工作区" --output "合并稿.json"
```

- 先查简报，再按需打开目标章和 manifest.json 中的 glossary、metrics。单章写完后先运行 `session.py check-chapter "论文工作区" <章号>`，无需读入全稿即可校验本章公式语法、文献键、锁定术语/指标与论点锚点（大幅节省上下文 token）。核实章节后再锁定，修改已锁章节前用 `lock "论文工作区" 1 --unlock` 解锁。
- 旧编号通过 numbered_keys 对应 bib_pool.json，勿手动重排这个映射。新条目用 `[@key]`、`[@a,@b]` 或带页码定位 `[@key, p. 42]`/`[@key, 第12页]`，论点用 `cite_keys`。调整章序只移动 manifest.json 的 chapters 条目，保留原 id 和 file。合并后检查标题、图表交叉引用、正文引文、论点与书目。代码块保留原文。
- metrics 例如 `{"样本量":80,"响应时间":"29ms"}`。按明确标签比对，分别标明子样本、实验组和基线。不同统计口径、隐含指代与换算须人工核对。open_gaps 非空阻止 complete 合并。
- 合并稿放在原稿所在目录以复用相对路径。默认新建，确需替换上次输出才用 --overwrite。引用原文和图片须在合并稿目录内。导入及合并不会复制这些文件。

### 文种和客户端检查

- 在 check_all.py 或 eval_suite.py check 后选用 --genre survey、review、interview 或 engineering。访谈可重复传 --transcript 指定逐字稿。复核有效分母、反例和引语上下文。eval_suite.py benchmark 用合成样例按类别比对误报与漏报。
- compat_harness.py --summary 只做静态包检查、字符估算与应用探测。--export-prompts 可导出六项会话测试。实测需在目标宿主记录技能选择、读入文件、实际输出和失败项。用 compat_harness.py --observations 记录.json 核对单个客户端的六次会话观察记录。顶层含 host、version 和 scenarios。scenarios 以导出的 id 为键，每项含 triggered（布尔）、files（本技能实际读取的相对路径数组）、output_ok（布尔）及 evidence（实际成果或会话记录位置）。缺任一场景会报未通过。

如需单独做文风/标点/一致性体检，可运行：

```sh
python scripts/manuscript.py "稿件.docx" --summary
python scripts/manuscript.py "稿件.docx" --terms terms.json
```

覆盖五类高频问题：① **学术表达与去套话**（空泛开头、营销/公文套词、过强断言、口语、高频模板过渡词）；② **中英文标点与排版坏味**（中文混用半角标点、直引号、手工空格缩进、连续空行凑页、标题尾标点）；③ **术语一致性**（同词英文大小写混用如 `MySQL`/`Mysql`、常见中文误字变体，及可选 `--terms` 锁定/禁用术语表）；④ **图表编号连续性与先引后见**；⑤ **提交卫生**（占位符残留、未清理修订/批注、作者元数据与本地路径泄露）。

引文双向对账与 GB/T 7714 核验见 [引文规范](citation.md)（`scripts/cite.py`）。

## 3. 证据盘点工具

所有命令限本次授权范围；`evidence.py doi` 会向 Crossref 查询 DOI，`cite.py verify-online` 会向 Crossref 提交 DOI 或向 OpenAlex 提交题名。离线或未经授权时跳过这两项。输出含源码与日志路径，先脱敏再留存。

- `python scripts/evidence.py index 项目目录 > index.json`：按相对路径列出源码、SQL、图片、日志和 Notebook 的摘要值、符号行号及单元输出类型，自动跳过隐藏目录、符号链接和构建产物。索引仅用于定位，须实际阅读实现。
- `python scripts/evidence.py notebook 文件.ipynb 新目录`：仅提取已有文本、错误和 PNG 输出；须核对执行顺序与当前代码，不可宣称已重跑。
- `python scripts/evidence.py doi 10.1038/nature14539`（亦支持传入完整 `https://doi.org/...` 链接）：查询 Crossref 元数据，仍需继续核读原文。

## 4. 域、脚注、行内格式、原生公式与插图

- **自动编号与交叉引用**：新稿题注、公式和文献用 SEQ、书签、REF 域。图表 `lead` 须含 `{ref}`，正文与表格单元格均可用 `{fig:1}`、`{tab:1}`、`{eq:1}` 及 `[1]`、`[1, 3]`、`[1-3]` 引用；脚注用 `{fn:1}` 或图表 `footnote` 整数（顶层 `footnotes` 数组从 1 编号不重复）。
- **安全行内格式与列表块**：正文、题注、图表注释、分析与表格单元格均支持 `{sup:2}`（上标）、`{sub:i}`（下标）、`{it:p}`（斜体，如 *p* 值、拉丁学名或 *et al.*）及行内原生 OMML 公式 `{math:\alpha+\beta_i}`；有序/无序列表可用 `{"list":["要点一","要点二"],"ordered":true}`；代码块可选加 `"caption":"代码1 ..."`；表格可选加 `"align":["left","right","center"]` 控制各列对齐。
- **严格 LaTeX 公式编译、多行/分段/特殊字体与源码无损保留**：推荐直接写 `{"latex": "..."}`（支持多行对齐 `aligned`/`align*`/`gather`/`split`、分段函数 `cases`/`dcases`/`rcases`、数学集合与特殊字体 `\mathbb`/`\mathcal`/`\mathfrak`/`\mathscr`/`\mathsf`/`\mathtt`/`\boldsymbol`、分式/二项式 `\binom`/根式/求和积分/矩阵/自适应括号 `\left...\right` 与顶标）。内置**严格语法检查**（未知命令检测与拼写建议、花括号/`\left...\right`/环境/括号匹配、缺参、重上下标）与**过宽公式预警**；任一公式转换失败均 **Fail-Closed 阻止定稿**。所有公式原始 LaTeX/AST 源码自动无损保留在 `.docx` 的 `customXml/cdp_formulas.xml` 中，可随时用 `run.py formula check <draft.json|paper.md>` 预检或 `run.py formula extract <report.docx>` 还原原始源码。同时完整兼容结构化 `{"math": ...}` 与旧 `equation` 语法。
- **四级降级专业学术绘图（6 大类图）**：`python scripts/run.py diagram <spec.json|spec.mmd|spec.svg> --out <目录>`（兼容旧位置参数 `diagram.py spec.json out_dir [font]`）支持：① 分层系统架构图（`layers`，同步产出 `.drawio` + 300 DPI PNG）；② E-R 实体关系图（`er`）；③ 流程图/状态机/调用图（`flow`/`state`/`callgraph`，支持正交路由与回路）；④ 学术统计图（`bar`/`grouped_bar`/`line`/`scatter`/`box`，含误差棒与黑白打印灰度可辨纹样）；⑤ 声明式 `.svg` 300 DPI 光栅化；⑥ 离线 `.mmd` Mermaid 渲染（`flowchart`/`sequenceDiagram`/`erDiagram`/`stateDiagram`）。按本机环境自动四级降级（SVG+Chrome/Edge CDP → Matplotlib → 增强 Pillow → 矢量 SVG）。
