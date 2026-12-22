# 更新日志

本文件记录 `course-design-paper` 各版本的主要变更。

## [v2.0.0] - 2026-12-22

### 架构重构与极致性能（M1 ～ M2）
- **真模块化架构与严格代码规范**：将核心引擎完整下沉至 `scripts/cdp/`（`context.py`、`builder/`、`render/`、`visual/`、`audit/`、`ooxml/`），展开历史单行分号压缩写法并收紧 `pyproject.toml` Ruff 规则（移除 `E401/E701/E702` 豁免，全仓 0 错误），顶层 `scripts/*.py` 保持 100% 向后兼容薄入口。
- **进程内统一调度与 `DocxContext` 单次解析复用**：重构 `scripts/run.py` 在目标解释器内直接进程内调用全链路（消灭每次 `build` 冷启动 4～5 个子进程）；新增 `DocxContext` 单次解压缓存 ZIP/XML/`Document` 与 O(1) 样式索引，让 `run.py check` 5 阶段质检合并为 1 次解析，28 页论文质检提速 **4.3x**。
- **极致构建与渲染提速**：实现智能单轮分页（`toc=False` 彻底省掉 pass 2，`show_total=True` 通过轻量 XML 原地补丁更新 `SECTIONPAGES` 缓存；`toc=True` 结合结构分页提示词 1 轮收敛）、持久化文件锁 LibreOffice UserProfile 池、忽略易变时间戳的内容寻址磁盘 PDF 缓存（默认 500 MB LRU）、插图零冗余重编码缓存、线程安全多线程并行 PNG 导出管线、`--fast`/`--no-images`/`--no-cache` 选项及 Windows Word/WPS COM 会话跨 pass 复用。

### 零指纹人工级 Word 与全量排版修复（M3 ～ M4）
- **零工具指纹纯净输出**：移除 `core_properties.identifier` / `version` 工具标记与非原生 `ReportBody` / `ReportCode` 自定义样式，全面回归原生 `Normal` / `Heading 1~3` / `TOC 1~3`；`run.py build` 默认执行无损元数据脱敏（支持 `--no-sanitize` 关闭）。
- **克制 `keep_with_next` 与 7 项实测排版修复**：取消图前/表前 `lead` 句强制绑定，将表格自动跨页阈值下调至 6 行（`tblHeader` + `cantSplit`）；解耦表格表头居中与表体多列 `align`（新增 `header_align`）；参考文献默认左对齐消除 URL 拉散；支持前段已引图/表时省略 `lead`；`note` 前缀幂等去重；新增自定义 `cover_fields`、可配置 `code` 样式（柔和浅灰底纹与超宽行提示）与老格式 `.doc` 模板透明自动转换。
- **有界版面自愈（Auto-Fit）与 Contact Sheet 视觉巡检**：新增 5 类 PDF 视觉瑕疵检测器（`large_bottom_whitespace` / `justified_stretch` / `orphan_heading` / `table_header_wrap` / `overflow_or_clip`）、默认开启的至多 2 轮有界版面自愈（`--auto-fit` / `--no-auto-fit`）与 2×3 红框标注 **`contact-sheet-*.png`** 拼图巡检（将 Agent 视觉验收 Token 消耗降低 80%+）。

### 零依赖视觉引擎与质检降噪（M5 ～ M6）
- **纯 Python 原生 Chrome/Edge CDP 截图引擎（`run.py capture`）**：仅用标准库实现 RFC 6455 WebSocket + CDP 客户端，跨平台自动探测本机 Chrome/Edge（彻底解除 Node.js + Playwright 强依赖），支持 2x Retina、`clipSelector`、`fullPage`、敏感信息自动 DOM 打码与 `--serve-cmd` + `--copy-work` 一键隔离拉起回收，输出 `figures.json`。
- **四级降级 6 大类学术绘图引擎（`run.py diagram`）**：统一支持 `layers`、`er`（E-R 图）、`flow`/`state`/`callgraph`（正交路由与回路）、学术统计图（`bar`/`grouped_bar`/`line`/`scatter`/`box` 含误差棒与灰度纹样）、声明式 `.svg` 与离线 `.mmd` Mermaid 300 DPI 渲染。
- **质检降噪与补盲**：`manuscript.py` 豁免文件扩展名/代码标识符避免术语大小写误报并检测连续重复图表引导；`evidence.py` 豁免标准号与算法名数字（`GB/T 7714-2015`、`RFC 9110`、`SHA-256`、`FIPS 180-4` 等）；`check_all.py` 自动关联同目录匹配哈希的 `layout.json`。

## [v1.3.0] - 2026-12-22

### 出版级细节与生态完善（T-21 ～ T-27）
- **高校模板合并加固（T-21）**：`merge_front` / `merge_back` 补齐 `word/numbering.xml` 编号定义合并、安全外部 `http(s)` 超链接保留，并新增 `--merge-dry-run` 预检诊断报告。
- **批注修订覆盖扩展（T-22）**：`template.py` 安全区段修订覆盖扩展至表格单元格、页眉页脚及 `word/footnotes.xml` / `word/endnotes.xml` 脚注区。
- **公式引擎深度强化（T-23）**：`native.py` 补齐 `\limits` / `\nolimits` 到 OMML `limLoc`（`undOvr` / `subSup`）的真实映射、修复 `\mathbf{\alpha}` / `\boldsymbol{\beta}` 等希腊符号嵌套解析，并为 `FormulaError` 补充源码行号与上下文片段。
- **审稿降误报与学科自定义（T-24）**：`manuscript.py` 对统计检验语境（如 `p < 0.05`、置信区间、图表引用）豁免“显著提升”误杀，支持 `.cdp-lint.json` 规则开关与自定义白名单，并输出 `error` / `warning` / `style_hint` 严重度分级。
- **学术绘图与数据绑定拓展（T-25 / T-26）**：`diagram.py` 在本机装有 `matplotlib` 时优先启用 300 DPI 高清/SVG 后端（支持误差棒与散点图），无 `matplotlib` 时平滑回退 Pillow；`cite.py verify-online` 新增 `CDP_CITE_CACHE` 本地缓存与瞬时错误指数退避重试；`data_bindings` 扩展原生 `.xlsx` 与只读 SQLite（单条 `SELECT`）绑定。
- **社区化建设（T-27）**：新增 `ROADMAP.md` 与 `.github/ISSUE_TEMPLATE/preset_request.yml` 高校预设贡献模板。

## [v1.2.0] - 2026-12-22

### 核心体验跃升与闭环能力
- **Markdown-First 一键编译流（T-18）**：`scripts/init_draft.py` 支持 YAML Frontmatter、Markdown 图片属性（`{width=12 note="..." lead="..." analysis="..."}`）以及同目录 `evidence.json` / `refs.bib` 自动整合；`run.py build paper.md --out ...` 可直接从 Markdown 编译出通过 `complete` 门禁的可编辑 Word 与验收报告。
- **课设代码自运行与实测截图闭环（T-20）**：新增 `scripts/runner.py`（`run.py exec`）记录命令、退出码、耗时、脱敏日志与 SHA-256 生成 `run-evidence.json`；升级 `scripts/capture.cjs` 增加 `plan.json` Schema 校验、`waitForUrl` 就绪探测、步骤重试、敏感文本自动遮罩及自动输出 `figures.json`；新增可选 `examples/Dockerfile.sandbox` 隔离模板。
- **Windows Word/WPS COM 分页后端与 `preview.py` 加固（T-13 / T-14）**：新增 `scripts/win_com.py` 支持无 LibreOffice 时在 Windows 通过 Word/WPS COM 导出 PDF；`preview.py` 改为动态读取页面高度、逐行锚定图表题注、书签全半角空白归一化并新增渲染哈希缓存。

### 架构、预设生态与工程质量
- **声明式高校预设库与万字压力基准（T-19）**：将格式规则抽离为 `presets/*.json` + `presets/schema.json` 自动校验，新增中南大学（`csu-thesis`）、武汉大学（`whu-thesis`）、南京大学（`nju-thesis`）3 套公开参考预设与 `run.py extract --as-preset-pr` 脚手架；新增 `tools/stress_bench.py`（17,200+ 字 / 28 页全量压测基准：Tier 2 0.27s，Tier 3 5.06s）。
- **模块化子包与结构化诊断（T-15 / T-16）**：新增 `pyproject.toml`（含 ruff/mypy/pytest 配置）、`scripts/cdp/` 领域子包（`ooxml/validate|extract|revise|merge`、`formula`、`citation`、`audit`、`render`、`presets`）、`scripts/diagnostics.py` 统一结构化错误、`scripts/requirements.lock` 与 `--minimal` 最小安装档（含安装失败自动回滚）。
- **三层测试架构与 CI 矩阵升级（T-17）**：拆分 `tests/unit/`（< 2s 快测）、`tests/integration/` 与 `tests/slow/`，`run.py selftest` 默认跑快测、`--full` 跑全量回归；CI 矩阵覆盖 Python 3.10–3.13、Linux Tier 3 压测与 Windows 清空 `PYTHONUTF8` 中文路径实测。

## [v1.1.1] - 2026-12-22

### 安全、跨平台与可靠性修复
- **安全加固**：修复 `scripts/citation_tokens.py` 中 `data_bindings` 的 `format` 字符串注入与超宽填充内存 DoS 风险，改为严格单匿名占位符白名单校验。
- **Windows UTF-8 与环境探测加固**：`scripts/setup_env.py` 所有子进程显式使用 UTF-8 编码与 `PYTHONUTF8=1`；`scripts/doctor.py` 统一 stderr UTF-8 重配，新增 Windows 注册表与多盘符 LibreOffice 探测、`python3.14` 候选、过滤 `WindowsApps` 商店空壳，并真实检测 Playwright 可用性。
- **消除句柄泄漏与 `ResourceWarning`**：显式关闭 `cite.py` 中 `HTTPError` 以及 `preview.py` / `sources.py` 中 `pypdfium2` 的 `textpage` 与 `page` 句柄，`python -W error::ResourceWarning scripts/selftest.py` 零警告全绿。
- **清除私人课设死代码**：`audit.py`、`check_all.py` 的 `--profile` 合法值修正为 `generic` / `teacher`，彻底删除 `cloud` / `data` / `program` / `image` 遗留分支。

### 交付透明度、CLI 体验与自动发版
- **Tier 2 / Tier 3 透明度**：`run.py build` 同时输出 `detected_tier` 与 `effective_tier`（`--draft-only` 诚实返回 `2`），去重重复警告，并在未分页的 `compliance-report.md` 顶部插入醒目警示横幅。
- **CLI 与隐私清理增强**：`run.py build` 新增 `--overwrite`、`--auto-version` 与 `--report-name`（默认 `compliance-report.md`）；新增 `run.py sanitize` 一键清理 DOCX 作者/扩展属性、图片 EXIF 与本地用户路径痕迹；`bib backlinks` 收敛至主入口 `cite backlinks`。
- **单一版本源与自动发版**：新增 `scripts/_version.py` 并在 `tools/package_release.py` 校验 `SKILL.md`、核心脚本、`docs/index.html` 与 `bug_report.yml` 版本同步；新增 `.github/workflows/release.yml` 在推送 `v*` 标签时自动打包发布 `.zip` 与 `.sha256`。
- **资产瘦身与样张修复**：重新生成四类接口图文完全一致的 `docs/assets/preview.png`；头图压缩为 84 KB 的 `examples/banner.jpg`；移除重复二进制并将发行包精简至 < 300 KB；`docs/index.html` 移除 Google Fonts 外链改为系统字体栈。

## [v1.1.0] - 2026-12-21

### 引文、构建和使用体验
- 修复组合引文转回编号时丢失条目的问题。转换时检查越界编号与歧义，保留行内数学公式和代码。著者年份制按同段的作者和年份核对指定来源。
- APA、IEEE 稿件可单独核对引文与题录的对应关系。外部 DOCX 可使用 `--standard apa7` 或 `--standard ieee`，具体著录格式仍需人工复核。
- 文献版本识别预先整理每条题录的标识、作者和题名，合并同组原因，避免为每一对记录重复解析。
- 修正草稿覆盖显式验收规则的问题。指定 `--preset` 时按该预设对照，`--rules` 覆盖对应字段，原草稿仍用于检查生成和证据一致性。样式比较补查西文字体、对齐方式和固定行距与倍数行距的冲突。损坏的 Word 文件会返回结构错误并停止正文检查。
- 综合检查共用同一份草稿、数据绑定和审计结果，直接输出 Markdown 验收报告。CSV 保留单元格中的换行，拒绝缺失、负数或越界的行列索引。
- 模板参数组合有误时在创建输出目录前提示。环境自检现在计入格式验收结果。构建、环境检查和分页共用环境探测逻辑，打包与静态检查共用文件清单。
- 首页新增项目图标和 13 秒示例动图，展示 Word 正文和验收结果。补齐克隆、安装、运行与贡献步骤，说明未分页及合并模板时的验收范围。发行包保留图片原始字节。

### 公开分发规范、跨版本兼容与文档升级
- **修复 Python 3.10 / 3.11 语法兼容问题**：消除 `scripts/biblib.py` 与 `scripts/native.py` 中 4 处仅 Python 3.12+ 支持的 f-string 表达式内反斜杠写法，并在 `scripts/selftest.py` 新增全仓库 Python 3.10 语法兼容回归测试。
- **提升可发现性与元数据完整度**：将 `SKILL.md` 的 `description` 升级为中英双语且明确排除不适用场景（控制在 300 字符内），在 frontmatter 补齐 `compatibility` 与 `metadata.dependencies` 依赖清单，统一消除文档中容易误复制的 `"/技能目录/..."` 占位路径。
- **统一 ASCII `kebab-case` 文件命名**：将 `使用说明.md`、`网页AI通用提示词.md`、`examples/验收报告.md` 重命名为 `user-guide.md`、`web-ai-prompt.md`、`examples/compliance-report.md`，彻底消除旧版命令行 `unzip` 在跨平台解压中文文件名时的乱码风险，并同步更新 `.gitignore`、`package_release.py` 与 `compat_harness.py`。

### 架构升级与深度优化（公式引擎、个人文献库、自动排版防御与省 Token 工作流）
- **严格 LaTeX 公式引擎与源码无损保留（`scripts/native.py`、`report.py`、`audit.py`）**：
  - 新增严格语法校验（`FormulaError` + `validate_latex`）：检测未知命令（附 `difflib` 拼写修正建议）、花括号/`\left...\right`/环境/括号不匹配、缺失必选参数与重复上下标；任意块级或行内公式失败均 Fail-Closed 阻止定稿。
  - 完整支持多行与对齐公式（`aligned`/`align`/`align*`/`gather`/`split`/`eqnarray`/`multline` 映射至原生 OMML `<m:eqArr>` + `<m:aln/>`）、分段函数（`cases`/`dcases`/`rcases` 左对齐矩阵）、数学集合与特殊字体（`\mathbb`/`\mathcal`/`\mathfrak`/`\mathscr`/`\mathsf`/`\mathtt`/`\boldsymbol` 等）及 `\binom`/`\overset`/`\underset`/`\underline`/`\not`。
  - 新增单行公式版心宽度估算与过宽拆行提示；所有生成公式的原始 LaTeX/AST 源码自动无损保留在 `.docx` 标准 `customXml/cdp_formulas.xml` 部件中，支持 `run.py formula check` 预检与 `run.py formula extract` 反向还原。
- **跨论文个人文献库与引文全周期工具（`scripts/biblib.py`、`scripts/cite.py`）**：
  - 新增本地可复用个人文献库（`run.py bib init/import/search/export-draft`），支持 BibTeX 双向导入与标准 `.bib` 导出（`export-bib`）。
  - 支持 6 种学术引用格式一键切换（`gbt2015`/`gbt2025`/`gbt-ay`/`apa7`/`ieee`/`mla9`，同步改写文献表与正文引文标记）。
  - 新增同一文献不同版本识别（`detect-versions`，自动检出 arXiv 预印本与正式发表版、版次变体及重复 DOI 并推荐保留正式版）。
  - 支持文献条目与本地 PDF 文件绑定（记录 SHA-256、页数及页码-原句证据锚点并支持一键重验 `verify-evidence`），以及章节/段落/论点级别的反向引用查询（`backlinks`）。
- **七项自动排版防御与智能布局检测（`scripts/report.py`、`audit.py`、`preview.py`）**：
  - 实现图片与题注强制绑定（`keep_with_next`+`keep_together`）、章节标题防页尾孤立、图片按版心宽度与高度双重自动缩放、超 12 行长表自动跨页拆分并重复表头（`w:tblHeader`+`w:cantSplit`，短表保持整表同页）、单行公式过宽预警、全样式显式开启孤行控制（`widowControl`），以及 PDF 渲染期页尾孤立标题与页尾大面积留白自动检测（`layout_suggestions`）。
- **LaTeX / Pandoc / Typst / Quarto 启发式架构与省 Token 优化**：
  - **模板继承（`teacher.extends`）**：支持直接继承内置预设并深度合并局部样式差异（如仅覆写 `body.exact`），大幅减少配置冗余与上下文 token 消耗。
  - **语义标签自动交叉引用**：支持块级 `label` 与 `{fig:label}`/`{tab:label}`/`{eq:label}`/`{sec:label}` 编译期自动编号，增删章节与图表不再破坏交叉引用。
  - **可计算数据绑定（`data_bindings`）**：支持正文 `{{metric}}` 与表格 `from_binding` 直接读取本地 JSON/CSV 实验结果并做 SHA-256 防篡改核验。
  - **可定位结构化诊断与省 Token 入口**：`audit.py`、`check_all.py --compact` 与 `run.py build --compact` 输出带 `code`/`location`/`fix_hint` 的精简诊断；`session.py check-chapter` 支持单章增量校验，无需反复读入全稿。

### 核心修复与质量升级
- **修复 Tier 2（无 LibreOffice）主链路死结**：`report.py --draft-only` 在 `stage == 'complete'` 时改为标记 `DraftNoPagination`（仅 `stage != 'complete'` 才标记 `Draft`），`audit.py` 与 `check_all.py` 将无 LibreOffice 导致的未缓存目录页码转为人工复核警告而非阻断错误，使 Windows / Tier 2 环境运行 `build examples/complete.json` 正常返回 `ok: true`；未完成初稿（如 `quickstart.md`）仍严格 Fail-Closed 拦截。
- **修复改名目录运行自测报错**：`compat_harness.py` 将目录名与 `SKILL.md` 的 `name` 不一致从阻断错误降级为警告（`warnings`），避免用户解压 GitHub 自动源码包（如 `course-design-paper-main`）时 `selftest.py` 误报失败。
- **强化正文纯净度与去 AI 味规范**：在 `SKILL.md`、`references/writing.md` 与 `web-ai-prompt.md` 中明确隔离辅助台账与论文本体，禁止硬凑多余章节与机械清单体；`scripts/manuscript.py` 新增过程元信息泄漏（`[证据...]`、`对应评分项`、Emoji、Markdown 残留）、正文异常局部加粗、机械清单体及扩展 AI 套话自动检测。
- **提升核心审计模块可读性**：为 `scripts/audit.py`、`scripts/evidence.py`、`scripts/cite.py` 补充 Python 类型标注、模块与函数文档字符串，并展开压缩单行代码。
- **修复 CI 徽章与补全端到端构建验证**：主工作流 `.github/workflows/ci.yml` 聚焦 Linux（Tier 3）与 Windows（Tier 2）并新增真实 `run.py build` 冒烟验证；将排队较长的 macOS 检查拆分为独立工作流 `.github/workflows/macos-check.yml`（按需及 `v*` 标签触发）。

### 文档与工程优化
- 统一 `agents/openai.yaml` 的展示名称为「课设与论文助手」。
- 新增 `CONTRIBUTING.md`（含高校公开格式预设贡献规范）与 `CHANGELOG.md`。

## [v1.0.0] - 2026-12-21

### 首次公开发布
- 提供完整的中文课设与论文写作 Agent Skill（`SKILL.md`、`references/`）及配套 Python CLI 工具（`scripts/run.py` 等）。
- 支持三层架构：通用排版与质检引擎 + 5 套内置公开格式规则预设（`gb-thesis`、`hutb-thesis`、`hutb-design`、`hutb-annual`、`hutb-course`）+ 用户自备模板提取（`extract`）与原封面融合（`--merge-front`）。
- 支持 Markdown 转可编辑 Word、GB/T 7714 引文与题录双向核对、三线表与原生公式、LibreOffice 分页预览及逐项格式验收报告（`compliance_report.py`）。
- 内置完整合成样例、网页 AI 通用提示词、跨平台 CI（Linux / macOS / Windows）及可复现的发布打包校验脚本（`tools/package_release.py`）。
