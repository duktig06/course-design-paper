# 课设与论文助手使用说明

先按 [README](README.md) 安装。下面示例可直接改成自己的任务。无法自动发现技能的客户端，可以手动指明技能文件路径和本次所需资料。首次需要生成 Word 时，Agent 会先运行 `setup_env.py --check` 自动检测环境并按需降级或提示授权安装依赖。

## 第一次运行与排错

使用本页功能时请下载同一版本的源码和文档。[历史发行包](https://github.com/duktig06/course-design-paper/releases)的命令和文件名可能有差异，请参考各自包内的 README。若下载的是 GitHub 自动生成的 Source code，请将解压后的顶层目录改名为 `course-design-paper`。打开终端进入能看到 `SKILL.md` 和 `scripts` 的目录，按 README 配置环境。只在网页里试用时，直接复制 [web-ai-prompt.md](web-ai-prompt.md)。

先运行完整合成样例，再导入未完成的 Markdown，比较两次输出。下文用 `python` 表示 Python 3.10+，在 macOS / Linux 上可换成 `python3`，Windows 上可换成 `py -3`。

```sh
python scripts/run.py build examples/complete.json --out sample-final
python scripts/run.py init --from-md examples/quickstart.md --type 实验报告 --output sample.json
python scripts/run.py build sample.json --out sample-draft
```

| 看到的现象 | 怎么处理 |
| --- | --- |
| 第一次出现 `ok: true` | 打开 `output_docx` 指向的文档和 `验收报告.md`。已自动分页时是 `report.docx`，未分页时是 `draft.docx`。两种情况都要检查人工复核项。 |
| 第二次出现 `ok: false`，有 `draft.docx` | 示例原文只含正文，导入后缺少论点与依据的对应关系。对照 [complete.json](examples/complete.json) 的 `claims` 阅读 `blocking_errors`。请为自己的每条结论补上可查依据并审阅全文，不能只改阶段标记。 |
| 两次都有草稿但提示目录页码未缓存 | 检查 `setup --check` 的能力层级。缺少分页条件时可用 Word 或 WPS 更新整个目录、逐页核对，或安装 LibreOffice 和中文字体后重新生成。 |
| 找不到 Python 或 Word 依赖 | 用 `python3 --version` 或 `py -3 --version` 核对版本。按[运行条件](references/runtime.md)创建独立环境，确认运行目录正确。 |
| 输出路径已存在 | 指定新的输出文件名或目录，保留上次结果供比较。 |
| 模板合并后页码变化 | `验收报告.md` 对应合并前正文。合并副本另做结构检查，请在最终副本中更新域、核对分节和签署页面。 |

正式任务请将原文、草稿和输出保存在仓库外，用带引号的绝对路径调用 `scripts/run.py`。下方简写的脚本均位于 `scripts/`。先通过 `python scripts/run.py presets list` 查找预设，或用 `python scripts/run.py extract "学校模板.docx" --output rules.json` 提取样式，再对照院系通知逐项确认。

## 怎样提问

**提交课设代码、论文与学校模板，自动运行截图并按规范配图注**

> 这是我的课程设计源码目录 `./project`、论文初稿 `./draft.md` 和学院 Word 模板 `./学校模板.docx`。请在隔离环境中运行项目并对核心界面或实验输出自动脱敏截图，按论文规范以图片形式嵌入对应章节，自动配齐正文先引后见引用、规范图号图题、交代输入条件的 `注：...` 图注与图后分析，最后保留学校原封面输出可编辑 Word 和逐项格式验收报告。

**按自备模板排版毕业论文**

> 请按照湖南工商大学2026届本科毕业论文要求排版，使用我上传的学校模板，完成正文、独立中英文摘要、目录、三线表、参考文献、附录独立编号和分页检查；保留模板中的学校封面和声明页，最后输出逐项格式验收报告。

**提取高校模板样式**

> 这是我们学校的本科毕业论文空白模板和格式通知，请先提取模板里的页边距、分节、页眉、标题和目录样式，核对与最新通知有无冲突，确认后再按该规则生成正文并保留原封面。

**只做选题与计划（无需 Python，网页 AI 也可直接用）**

> 我想研究校园二手交易中的信息过期问题。只有题目和评分表。请列出两个可操作的问题、变量、所需记录与可能的反例。不要填实验结果。

**写综述或实证论文**

> 根据我给的论文原文，按研究问题、样本、方法和限制做证据表。每条结论标出页码。只有摘要时标为待核验，区分相关与因果。

**审阅和改稿**

> 只读原稿，先列出导师意见与段落位置。只在副本中修订，并给出修改对照表。需要我补材料的地方保留批注。

**控制上下文用量**

> 先读技能入口和本次需要的小节。质检只给摘要。续写前读取简报、目标章节和必要的来源，不重发全稿。先报告锁定指标冲突，再合并。

## 从草稿到定稿

1. **环境检查（首次）**：运行 `setup_env.py --check` 查看当前能力层级（Tier 0–3）；若缺 Python 依赖且需要生成 Word，运行 `setup_env.py --install --venv .venv --verify` 创建独立环境并自检。
2. **模板提取或选择预设**：有本校模板时用 `template.py "学校模板.docx" --extract-rules` 提取版式；也可直接用 `init_draft.py --preset hutb-thesis`（或 `gb-thesis` 等）初始化，或 `--from-md paper.md --preset hutb-thesis` 导入 Markdown 初稿。
3. **长稿续写**：真实资料和工作文件都放在项目外。长稿用 `session.py brief 工作区 --compact` 获取进度，按章补写，核实合并后的编号和关键数值。见[续写说明](references/workbench.md)。
4. **生成、融合原封面与分页预览**：依据 [生成接口](references/tools.md) 补充正文、证据与文献。有 LibreOffice 时用 `preview.py draft.json check-out` 多轮渲染回填目录与页码；无 LibreOffice 时自动降级为 `report.py draft.json draft.docx --draft-only` 并在 Word/WPS 中“更新整个目录”。需要保留学校官方封面/声明页时，使用 `template.py "学校模板.docx" --merge-front "check-out/report.docx" --output "融合封面版.docx"`。
5. **综合质检与逐项格式验收报告**：运行 `check_all.py` 并附加 `--compliance-md "验收报告.md"`，或对合并前的正文单独运行 `compliance_report.py "check-out/report.docx" --draft draft.json --layout check-out/layout.json --format md`，逐项核对通过项、未通过项及待人工核查项（如封面/声明签署、最终打印版复核）。批注清理和接受修订仅用于确认后的副本。

## 验证其他客户端

在技能根目录运行 `python -B -X utf8 scripts/compat_harness.py --export-prompts`。对每个客户端分别开启六次独立会话，记录是否触发、读了哪些技能文件、输出是否符合要求及观察依据。包括普通编程不应触发的场景。记录格式见[专项工具](references/workbench.md)。

按客户端分别运行 `python -B -X utf8 scripts/compat_harness.py --observations 记录.json`。记录保存在私有工作目录。结果依赖观察者填写的证据。未测的客户端保留未测状态。

## 升级与卸载

关闭相关任务，备份自己的改动与续写目录，再移走技能文件夹。更新时使用干净目录，重新运行静态检查和离线测试。不要把个人项目或私有模板放进公开版。

## 万字长论文实测耗时基准（v2.0.0）

运行 `python3 tools/stress_bench.py --with-preview` 可在本地复现 17,200+ 字、28 页（含 3 图、4 表、3 组多行对齐 OMML 公式、独立中英文罗马页码摘要与附录）完整学位论文的端到端压测。实测参考（Apple Silicon / Python 3.12 / LibreOffice）：

| 阶段 | v1.3.0 基线 | v2.0.0 实测 | 说明 |
| --- | ---: | ---: | --- |
| Tier 2 纯生成可编辑 `.docx`（28 页） | `0.261 s` | **`0.239 s`** | 原生样式零指纹、OMML 公式、三线表与多节页码 |
| `run.py check` 统一质检（CLI） | `1.449 s` | **`0.350 s`** | **4.14×**（`DocxContext` 单次解析复用 + 进程内调度） |
| Tier 3 无目录单轮构建（`toc=False, show_total=True`） | `6.696 s` | **`2.352 s`** | **2.85×**（单轮分页 + 原地补丁 `SECTIONPAGES` 缓存） |
| Tier 3 全量冷构建（带目录 + 5 张 Contact Sheet + Auto-Fit） | `6.696 s` | **`4.941 s`** | 首次冷渲染含视觉异常检测、有界自愈与默认脱敏 |
| Tier 3 温缓存增量构建 / `--fast` 拼图模式 | `6.696 s` | **`1.220 s`** / **`1.119 s`** | **5.49×～5.98×**（Profile 池 + 内容寻址 PDF 缓存） |
