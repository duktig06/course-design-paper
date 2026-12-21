# 引文与参考文献规范

本次任务书、学院或目标期刊指定体例优先。以下工具按指定版本检查常见格式问题，仍须对照正式标准和本次要求复核。可选 **GB/T 7714-2015**、**GB/T 7714-2025**及顺序编码制/著者-出版年制，供核验与导入使用。

## 自动化核验与导入工具

默认离线。只有显式调用 verify-online 或 doi 才联网，按授权查询公开书目信息。

- **双向引文对账 + GB/T 7714 校验**（支持 `.docx`、`.md`、`.txt` 和本工具的草稿 `.json`，以下均在技能根目录执行）：
  ```sh
  python scripts/run.py cite audit "稿件.docx" --style auto --standard gbt2015
  ```
  `--style` 可选 `auto`、`numeric`（顺序编码 `[1]`、`[1-3]`）、`author-year`（著者-出版年 `(张三, 2023)` / `Smith et al. (2022)`）；`--standard gbt2015` 或 `--standard gbt2025` 可检查国标著录格式。对 APA 或 IEEE 文件指定 `--standard apa7` 或 `--standard ieee`，只核对引文对应关系和重复项，著录细节需人工复核。草稿 JSON 中的 `citation_format` 可指定默认体例。国标模式自动检查孤立引文（正文引了但文献表缺失）、未引文献（文献表有但正文未引）、顺序编码首次出现乱序、重复条目及 GB/T 7714 格式缺陷。
- **从 Zotero / EndNote / CNKI / 万方 / Scholar 导出文件导入**（支持 `.bib`、`.ris`、EndNote `.enw`、CNKI RefWorks `.txt`、CSL `.json`，自动解码 BibTeX LaTeX 转义）：
  ```sh
  python scripts/run.py cite import "refs.bib" --standard gbt2015
  ```
  自动生成可直接粘贴进草稿的 `references` 列表与等长 `sources` 骨架。所有导入条目默认 `checked: "pending"`，必须核读原文并补齐 `locator` 与 `claim` 后才可改为 `fulltext`。支持在草稿 JSON 顶层设 `"citation_style": "author-year"` 生成无编号悬挂缩进的著者-出版年制 Word 文献表（默认 `"numeric"` 顺序编码制）。
- `python scripts/cite.py verify-online "稿件.docx"` 有 DOI 时查询 Crossref，无 DOI 时向 OpenAlex 发送题名。分别核对标识、题名、首作者、年份。退出码 0 表示本次条目字段匹配，1 表示元数据冲突或登记库未找到 DOI，2 表示空书目、网络问题或待人工核对。译名、版本、姓名顺序、在线发表年与纸刊年须查出版记录。
- `python scripts/evidence.py verify-source "原文.pdf" "关键原句"` 可查本地 PDF、DOCX、TXT、MD，忽略空白，原句至少 6 个非空字符。扫描件与跨页引语需另核。文件用 local 填草稿目录内的相对路径，附 quote。需要锁定版本可填 sha256。pdf_page 为可选的 PDF 物理页，从 1 开始，locator 另记出版页码。
- 仅有馆藏标识用 local_id，线上原件用 url。人工核读后再填 fulltext。缺本地文件或摘录不符会报错。相符的本地摘录用于比对数字和单位，人工复核指标对象、分母及语义。由原始数值计算的结论用 derivation 记录公式与输入，保留来源引用。
- **DOI 元数据核验**（支持纯 DOI 或 `https://doi.org/...` 链接，仅显式调用时联网查询 Crossref，不上传正文）：
  ```sh
  python scripts/evidence.py doi 10.1038/nature14539
  ```
- **论点级精确引文绑定**：在生成稿 JSON 的 `claims` 中，文献型论点（`basis: "literature"`）建议显式填写 `cite_ids`（如 `"cite_ids": [1, 3]`），审计器会核查该论点所在段落确切引用了对应编号，防止同段多引张冠李戴。

## 个人文献库、BibTeX 双向流转、一键切换格式与反向查询

通过 `run.py bib`（`scripts/biblib.py`）或 `run.py cite` 子命令支持跨论文复用文献与全周期追踪：

- **跨论文复用个人文献库**：`run.py bib init my_lib.json` 创建本地文献库，`run.py bib import my_lib.json refs.bib --tag RAG` 增量导入（自动解析 `cite_key`/arXiv/版本/PDF 路径并按 DOI/题名去重），`run.py bib search my_lib.json --query "RAG"` 检索，`run.py bib export-draft my_lib.json --keys zhang2024 smith2023 --style gbt2015` 一键拉取到任意新论文草稿或 `session` 文献池。
- **BibTeX 双向导入与导出**：`run.py cite export-bib draft.json --output refs.bib`（或对 `my_lib.json` 导出）将结构化题录或已有草稿中的可识别字段导出为 `.bib` 文件。
- **六种引用格式一键切换**：支持 `gbt2015`、`gbt2025`、`gbt-ay`（国标著者-出版年）、`apa7`、`ieee`、`mla9`。执行 `run.py cite switch draft.json --to apa7 --output draft_apa.json` 即可同步重排文献表、更新 `citation_style` 并改写正文与论点中的可识别引文标记。建议保留 `bib_records` 和原稿，转换后逐一核对含页码、叙述式引用及同姓同年条目。作者和年份不足以唯一确定文献时请先消歧。MLA 支持转换，未提供自动验收。
- **同一文献不同版本识别**：`run.py bib detect-versions my_lib.json`（及 `cite.py audit` 自动提示）自动识别 arXiv 预印本与正式发表版（`preprint_vs_published`）、不同版次（`edition_variant`）或重复 DOI，推荐保留正式发表版。
- **PDF 关联与页码-证据绑定**：`run.py bib link-pdf my_lib.json zhang2024 papers/z2024.pdf --locator "第104页" --pdf-page 5 --quote "原文关键句"` 绑定本地 PDF（记录 SHA-256 与页数）并即时核验页码与原句；`run.py bib verify-evidence my_lib.json` 一键重验全部 PDF 哈希与摘录。
- **反向引用查询（Backlinks）**：`run.py cite backlinks draft.json [--ref 1|cite_key]`（同样支持 `session` 目录、`.docx`、`.md`）查出每篇文献被哪些章节、哪些段落、哪些 `claims` 论点引用及证据核验状态，增删章节前可快速评估影响。

## GB/T 7714 著录核对要点

1. **常见文献类型标识**（须用半角方括号）：期刊 `[J]`、专著 `[M]`、会议录/论文集 `[C]`、学位论文 `[D]`、报告 `[R]`、标准 `[S]`、专利 `[P]`、报纸 `[N]`、电子资源加 `/OL`（如 `[J/OL]`、`[EB/OL]`）。
2. **责任者（作者）**：不超过3人全部列出，超过3人保留前3人后中文加 `, 等`，英文加 `, et al.`（`et` 后不加点）；英文作者一般“姓全大写/首字母大写在前、名缩写不加点在后”（如 `SMITH J`）。
3. **关键要素模板**：
   - 期刊 `[J]`：`作者. 题名[J]. 刊名, 出版年, 卷(期): 起止页码.`（页码用半角短横线 `-`，禁用 `~` 或 `—`）。
   - 专著 `[M]`：`作者. 书名[M]. 版本项. 出版地: 出版者, 出版年: 引文页码.`
   - 电子资源 `[EB/OL]`：`作者. 题名[EB/OL]. (更新日期)[引用日期]. 获取路径.`
4. **2025 新国标差异提示**：若院系或期刊采用 GB/T 7714-2025，重点核对电子资源/期刊的永久标识符（DOI/PID）著录，以及著者-出版年制中出版年位置与标点细节。
5. **真实性底线**：题录、摘要、BibTeX 导入记录和搜索片段只能核对书目信息，**不能**支撑具体实验数值、机制推论或因果结论；找不到的文献绝不凭记忆补全。
