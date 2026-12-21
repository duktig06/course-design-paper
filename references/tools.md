# 生成接口

以下由智能体执行，路径相对技能包。缺依赖见[运行条件](runtime.md)。固定模板、指定原表及已有稿按[副本编辑](workbench.md)处理。仅新建且版式可表达时使用本接口。未指定的字段按本次文种选择。generic 的 --type 可填文献综述、实验报告、问卷调查、实证论文、访谈、案例、建模或开题报告等，初始提纲可按实际题目调整。

## 草稿状态与证据

- stage 显式填 plan、draft 或 complete。缺失或未知值只算待核验。仅在内容完整、证据核实和审阅后使用 complete。旧 JSON 可生成初稿，升级定稿须补齐记录。生成器的主章从一级标题开始，无标题短文用文字或单独排版，论点和引文定位使用主章实际可见的文字，不用摘要、附录或致谢代替。
- claims 为主要论点数组，text 逐字取自一个正文段落，evidence 写可复核位置，basis 取 run、source、literature、provided 或 derivation。run 另填 input、output；literature 须在同段有引文，建议另填 `cite_ids`（如 `[1, 2]`）精确绑定对应文献编号。
- sources 与 references 同序等长。title 须出现于著录，claim 须在含该编号的正文段落，locator 写页码、图表或小节，本地文件用 local 和 quote，馆藏标识用 local_id，在线原文用 url，详见[引文规范](citation.md)。核读原文后才将 checked 从 pending 改为 fulltext。自动核对本地摘录、数值及位置，论证强度需核读。
- 本次要求用 [teacher](teacher.md)。通用或 teacher 封面显式填 document_type，如“实验报告”“文献综述”“毕业论文”，省略沿用旧称“课程设计报告”。通用稿不预设字数。明确双边硬限制可用 body_target（如 [3000,4500]）和 target_reason（要求出处）；teacher 只用 rules 中的 words，单侧界限用 null，不补造另一端。

## 生成

1. 完整生成优先使用 `python scripts/preview.py draft.json new-check`。需要 LibreOffice 可执行文件在 PATH 或设置环境变量 SOFFICE，另需 pypdfium2。指定未存在的输出目录。逐页读取页脚并按标题书签出现顺序多轮回填，交叉核对实际目录末列和正文页码。生成 layout.json、audit.json、check.pdf 及每页 PNG。检查通过后有 report.docx，发现校验错误时只保留 draft.docx 并返回1。若生成或分页阶段报错，先修正原因再用新目录重跑。对外只交付最终 Word。审阅输出的 review 和图像。此方式不通过 LibreOffice 另存覆盖 Word。若预览环境缺字体、目录书签提取不全或不稳定，改用 Word 更新，切勿猜页码。
2. 简化命令 `python scripts/report.py draft.json report.docx` 同样会多轮渲染，不保留中间预览，校验错误时不写目标文件。无预览工具时仅可用 `python scripts/report.py draft.json draft.docx --draft-only` 生成待核验稿，目标不能已存在。包含原生目录和页码域，初始目录页码可能空白，须在 Word 中完整更新。若改动内容重新计算页码。未渲染的文件须注明状态。
3. preview 已执行审查，先查 audit.json 的 body.chapters、errors、review 及相关证据。需要单独复核时运行 `python scripts/audit.py new-check/report.docx --draft draft.json --layout new-check/layout.json --summary`，检查 A4、分节、正文样式、引用位置、表格线、批注、审阅、外部资源、课程部分硬性要求。errors 非空返回1。查看 body.units、body.chapters、body.excluded_repeats 和 review。发现错误时把命令中的 report.docx 换成 draft.docx。去掉 --summary 可看完整记录。分页同时绑定草稿与 Word，换规则、图片、内容或排版须重新预览。layout.json 记录文档摘要值和 table_pages，核对每页全宽横线数是否为表数的三倍，检查竖线、虚线及跨页。该检测针对内置版式和 LibreOffice 的矢量线。其他引擎或不同绘制方式需要人工检查。每次改 Word 均须重做预览，不能沿用旧记录。外来模板或样式被改写的 Word 只用 `python scripts/audit.py input.docx` 做基础筛查，另查其具体规范。审查工具不删除元数据，不验证文献真伪，不会自动嵌入字体。

## JSON 草稿

以下为接口片段，不能当作提交内容。示例中的文件及数值都要替换。

```json
{
  "profile":"generic",
  "document_type":"实验报告",
  "stage":"draft",
  "claims":[{"text":"正文段落","basis":"provided","evidence":"实际材料位置"}],
  "sources":[{"title":"完整著录","local":"原件标识","locator":"原文页码","claim":"正文段落","checked":"pending"}],
  "title":"项目实际题目",
  "meta":{"course":"课程名","school":"","college":"","name":"","id":"","major":"","class":"","teacher":"","rank":"","date":""},
  "blocks":[
    {"h":"1　任务与设计"},
    {"h":"1.1　问题描述","level":2},
    "正文段落，用实际依据撰写。引用过的文献按顺序标注[1]。",
    {"figure":"查询结果界面","file":"shots/result.png","width":13,"lead":"查询过程如{ref}所示。","note":"交代实际输入条件。","analysis":"依据画面说明结果与局限。"},
    {"table":"查询测试结果","lead":"预期和实测结果见{ref}。","widths":[2,3,3],"rows":[["输入","预期","实测"],["测试值","期望值","实际输出"]],"analysis":"结合各列实际差异解释原因。"}
  ],
  "references":["原文核对过的完整著录，省略开头的编号"],
  "appendix":[{"h":"附录"},{"code":"经核实的关键代码及注释"}]
}
```

- profile 取 generic 或 teacher。高校格式规则预设见 [高校预设](presets.md)（支持 `init_draft.py --preset hutb-thesis` 等），详细自定义字段见 [教师要求](teacher.md)。姓名和学号用字符串，未知留空。
- toc 默认开。toc_depth 取 1～3，默认 3。show_total 默认关闭，开启时用本节 SECTIONPAGES。按本次要求覆盖。margins 为上、下、左、右厘米数。摘要用 abstract、keywords（字符串数组）、abstract_en、keywords_en；如需中英文摘要独立成页及罗马数字页码，在 `teacher.rules` 中设 `abstract_layout:"separate"`、`abstract_page_num:"roman"`、`toc_page_num:"roman_restart"`。前置声明页可放顶层 `front_pages`（`[{"title":"...","lines":["..."]}]`），或用 `template.py --merge-front` 直接保留学校官方封面与声明页。目录由实际标题生成，标题务必完整含编号，同名条目按独立书签区分。内置程序不会自动代写缺失章节。可用 {"page":true} 使下一段另起页。
- blocks 和 appendix 按序处理。普通字符串为正文，h 的 level 为1到3。figure 与 table 必须有带 {ref} 的 lead 及非空 analysis；可用 note，按实际条件说明。当 `appendix_numbering` 设为 `"prefix"` 或 `"alpha"` 时，附录中的图表与公式自动独立编号（`附图1`/`附表1`/`附式(1)` 或 `图A-1`/`表A-1`/`式(A-1)`），正文可用 `{app_fig:1}`/`{app_tab:1}`/`{app_eq:1}` 引用。figure 必须是草稿目录下的本地图片，width 为厘米。table 的 rows 包含表头及至少一条数据，各行等长，widths 为列宽权重，可选 align（每列 left/center/right）。默认 `"citation_style": "numeric"` 识别正文 [1]、[1-3]、[1,3] 上标引用；设为 `"author-year"` 则输出无编号悬挂缩进的著者-出版年文献表。代码用 code 块，不能将数组下标当作正文引文。reference_title 可覆盖文献章节名。
- **语义标签自动交叉引用（LaTeX 启发）**：图、表、公式、标题块均可添加 `"label": "arch"`，正文/题注/分析中用 `{fig:arch}`、`{tab:perf}`、`{eq:loss}`、`{sec:method}` 引用，编译时自动按序解析为真实编号（含附录独立编号），增删章节或图表后无需手动改号；未定义或重复标签会 Fail-Closed 拦截。
- **可计算数据绑定（Quarto 启发）**：顶层可选 `"data_bindings": {"acc": {"file": "results/metrics.json", "path": "accuracy", "format": "{:.2f}%", "sha256": "..."}, "perf_tbl": {"file": "results/bench.csv"}}`。正文用 `{{acc}}` 注入，表格用 `"from_binding": "perf_tbl"` 自动填充 `rows`；提取 CSV 单个值时需同时指定 `row` 和 `col`，从 0 开始，表头算第一行，忽略全空行。文件必须在草稿目录内。填写 `sha256` 可锁定已核对的文件版本，内容变化后需要重新核对。
- **自动排版防御**：默认启用图注绑定（`keep_with_next`）、章节标题防页尾孤立、插图按版心宽高自动缩放（`max_height` 可调）、超 12 行长表自动跨页拆分并重复表头（或显式设 `allow_split: true/false`）、单行过宽公式预警、孤行控制（`widowControl`）与页尾大面积留白检测（`preview.py` 输出 `layout_suggestions`）。
- 脚注、图表引用、行内格式（`{sup:}`/`{sub:}`/`{it:}`/`{math:}`）、列表块（`{"list":[...]}`）、严格校验的 LaTeX 多行/分段/集合公式（`{"latex":"..."}`，自动保留源码至 `customXml/cdp_formulas.xml`）及结构化 OMML 公式见[专项工具](workbench.md)。也可先用 Markdown 撰写再用 `python scripts/init_draft.py --from-md paper.md [--preset hutb-thesis] --output draft.json` 一键转为标准草稿 JSON。pages 与 body_pages 留给预览器。生成后可用 `compliance_report.py report.docx --draft draft.json --format md` 输出格式要求与实测结果逐项对比报告。
