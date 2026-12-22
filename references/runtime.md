# 运行条件、首次自动配置与多端降级机制

基础写作、选题、开题、大纲与纯文本审稿**无需 Python 或外部软件**；完整的 Word 自动化、模板提取、分页预览与截图能力按环境自动分层启用。

## 1. 首次运行自动配置流程（面向非技术用户）

首次执行涉及 Word、模板提取、Excel 评分表或自动分页的任务时，Agent 应主动接管环境检查与配置，**让用户只需提供论文需求和授权**：

```text
安装 Skill → Agent 运行 setup_env.py --check 探测 OS / Python / 依赖 / 字体 / LibreOffice
    ↓
缺 Python 依赖？ → 告知用户将创建的独立 .venv 路径与待装包清单，取得授权后运行 setup_env.py --install --verify
    ↓
自动生成合成测试 Word 并校验 OOXML 与格式验收（有 LibreOffice 时同时验证分页）
    ↓
按实测能力层级（Tier 0–3）开始正式写作与排版；受限环境自动降级，绝不中断纯文本/可用功能
```

标准环境检查与配置命令（在技能根目录执行；纯标准库，兼容 Python 3.8+，绝不修改系统全局 Python）：

```sh
# 1) 只读探测：输出 OS、Python 版本、依赖包、中文字体、LibreOffice、能力层级 (Tier) 与分系统安装建议
python3 scripts/run.py setup --check

# 2) 取得用户授权后，在技能或任务目录创建独立 .venv、安装依赖并用合成 Word 自检（可选 --with-excel 加装 openpyxl）
python3 scripts/run.py setup --install --venv ".venv" --verify

# 3) 已有环境快速核验
python3 scripts/run.py doctor
```

- **权限与安全边界**：未显式传入 `--install` 时 `setup_env.py` 严格只读。对于需要系统包管理器或管理员权限的软件（如 LibreOffice、Linux 中文字体），仅返回对应平台的推荐命令（macOS `brew install --cask libreoffice` 或直接从 [LibreOffice 官网](https://www.libreoffice.org/download/download-libreoffice/) 下载 Apple Silicon/Intel `.dmg` 拖入 `/Applications`；Windows `winget install TheDocumentFoundation.LibreOffice`；Linux `apt-get install libreoffice-writer fonts-noto-cjk`），不擅自提权；用户选择暂不安装时自动以 **Tier 2** 运行。

## 2. 不同能力 Agent 自动适配与分层降级矩阵

| 层级 | 运行环境条件 | 自动启用能力 | 降级与交付说明 |
| --- | --- | --- | --- |
| **Tier 0（纯文本 / 网页 AI）** | 无本地终端或无文件写入权限 | 选题、开题、大纲、分章写作、润色、基于贴入材料的逻辑/内容审稿、GB/T 7714 格式核对 | 分章交付带出处标记的 Markdown 正文、文献表及逐条 Word 手工排版/批注操作清单；绝不把纯文本改名为 `.docx` |
| **Tier 1（仅 Python 标准库）** | 有终端和 Python 3.10+，但无法安装第三方包（离线/受限沙盒） | Tier 0 + `init_draft.py`（含 `--preset`/`--from-md`）、`presets.py`、`cite.py`（md/bib/ris）、`manuscript.py`（md/txt）、`session.py`、`eval_suite.py` | 产出合法 `draft.json`、Markdown 终稿与引用/文风体检报告，并列出待在本地装包或 Word 中完成的步骤 |
| **Tier 2（Python + 核心依赖）** | 已装 `python-docx`、`lxml`、`Pillow`（缺 LibreOffice） | Tier 1 + `report.py --draft-only` 生成完整可编辑 Word（三线表、OMML 公式、独立摘要罗马页码、目录、页眉、附录独立编号、圈码脚注）、`template.py`（批注/修订/模板提取 `--extract-rules`/保留原封面 `--merge-front`）、`check_all.py`、`compliance_report.py` | 交付待核验稿并输出逐项格式验收报告，明确提醒用户在 Microsoft Word / WPS 中“更新整个目录”与检查分页 |
| **Tier 3（完整自动化）** | Tier 2 + `pypdfium2` + LibreOffice/WinCOM + 中文字体 | Tier 2 + `preview.py` 智能单轮/缓存分页、有界版面自愈（`--auto-fit`）、Contact Sheet 2×3 拼图巡检、PDF/并行 PNG 渲染、三线表矢量核验 | 交付零指纹 `report.docx`、`contact-sheet-*.png` 与逐项格式验收报告；提交前仍建议在最终打印设备的 Microsoft Word / WPS 中复核 |

可选扩展依赖：读取 Excel 评分表需 `openpyxl`（`--with-excel`）；统计图表高清后端可选 `matplotlib`；Web 实测截图与 SVG/Mermaid 300 DPI 绘图已内置**零依赖纯 Python 原生 Chrome/Edge CDP 引擎**（`run.py capture` / `run.py diagram`，自动探测本机 Chrome/Edge，不再强依赖 Node.js + Playwright；保留 `capture.cjs` 作为可选后端）。缓存默认位于 `~/.cache/course-design-paper`（Windows `%LOCALAPPDATA%/course-design-paper/cache`，可用 `CDP_CACHE_DIR` 或 `--no-cache` 控制）。

### 常见客户端与 Harness 适配说明

不同 Agent 宿主的能力差异较大，统一通过**单一入口 `scripts/run.py`**（自动寻址 `.venv`/Python 3.10+、强制 UTF-8 防 Windows GBK 乱码）与**便携提示词 `web-ai-prompt.md`**适配：

- **本地全能 Agent（Codex / Antigravity / Claude Code / Gemini CLI / OpenCode / Cursor）**：支持加载技能目录、读写本地文件与执行脚本。优先调用 `python scripts/run.py setup --check` 与 `python scripts/run.py build ...`；有 LibreOffice 时达 **Tier 3**，无 LibreOffice 时自动降级 **Tier 2**。
- **国产/轻量本地 Harness（WorkBuddy / DeepSeekHarness / Cline / Roo Code 等）**：只要具备文件读写与终端命令执行权限，即可将本目录加入技能/规则路径或在首轮指明 `SKILL.md`。强烈建议统一调用 `python scripts/run.py`（无需手动激活虚拟环境或记 `-B -X utf8`），并用 `run.py build --compact` 一键串联生成、封面融合、质检与格式验收，减少多步调用出错率并节省上下文 token。
- **网页 AI 与无终端客户端（豆包 / DeepSeek 网页版 / Kimi / ChatGPT 网页版等）**：不依赖技能文件夹协议，直接复制或上传仓库根目录的 [web-ai-prompt.md](../web-ai-prompt.md) 即可按 **Tier 0** 产出高标准 Markdown 正文、证据表与 Word 手工排版清单；如平台自带 Python 代码沙盒且允许装包，亦可按需升级到 Tier 2。
- **诚实说明**：各客户端版本迭代快，仓库内的静态检查不代替实机验证；最终论文分数不仅取决于排版自动化，还取决于研究问题、真实实验/数据质量与作者本人对原文的核查。实机六场景测试方法见[使用说明](../user-guide.md)。

## 3. 标准命令入口（推荐统一通过 `run.py` 调用）

`scripts/run.py` 为纯标准库入口，兼容 Python 3.8+ 与 Windows PowerShell/CMD/macOS/Linux，会自动寻找 `.venv` 或 Python 3.10+ 并统一 UTF-8 编码；以下均在技能根目录执行（跨目录调用时替换为完整路径并加引号）：

```sh
# 1) 首次环境探测与经授权的独立虚拟环境配置 + 合成 Word 自检
python scripts/run.py setup --check
python scripts/run.py setup --install --venv ".venv" --verify

# 2) 查看高校格式预设 / 从任意高校 Word 模板提取格式规则
python scripts/run.py presets list
python scripts/run.py extract "学校模板.docx" --output extracted_rules.json

# 3) 生成草稿 JSON（支持 --preset 与 --from-md）
python scripts/run.py init --preset hutb-thesis --title "题目" --cohort "2026届" --output draft.json
python scripts/run.py init --from-md "初稿.md" --preset hutb-thesis --no-cover --output draft.json

# 4) 一键完整构建流水线（全进程内调度 + 持久化缓存 + 自动脱敏 + Auto-Fit 版面自愈 + Contact Sheet 拼图）
python scripts/run.py build "draft.json" --out "check-out" --template "学校模板.docx" --keep-front --keep-back --fast --compact

# 5) 单独调用某项工具（零依赖截图 / 6类学术绘图 / 公式校验 / 文献库 / 综合质检 / 格式验收）
python scripts/run.py capture plan.json shots --serve-cmd "python app.py" --cwd ./proj --copy-work
python scripts/run.py diagram arch.mmd --out ./figs
python scripts/run.py formula check "draft.json"
python scripts/run.py bib backlinks "draft.json"
python scripts/run.py check "check-out/report.docx" --draft "draft.json" --compact
python scripts/run.py compliance "check-out/report.docx" --preset hutb-thesis --format md
```

## 4. 轻量 / 弱 Agent 分步防错策略

在上下文较短、工具调用稳定性较弱或无本地终端的客户端中，**禁止一次性尝试端到端生成整篇万字论文并排好版**，改按四步拆解：
1. **先定边界**：识别学校/学院/年级/文种，读任务书与材料，输出“章节大纲 + 评分映射表 + 缺失证据清单”。
2. **先用脚手架**：有终端时运行 `init_draft.py`（配合 `--preset` 或 `--from-md`）生成合法 JSON，再逐章填充内容，避免手拼键名。
3. **统一过闸**：生成或修改后运行 `check_all.py --summary` 与 `compliance_report.py --format md`，按 `next_actions` 与未通过项逐条局部修复，不伪造证据。
4. **受限自动降级**：无终端或装包失败时立即按第 2 节降级矩阵交付对应层级成果，清楚说明未执行项。

Windows 终端重定向可能改编码，必要时用 Python `subprocess` 以 UTF-8 写入文件。命令退出非零时区分依赖缺失、规则未通过与工具故障，绝不把未执行步骤算作通过。

## 5. Windows Word / WPS COM 分页后端与一键更新域操作卡

- **自动 COM 后端（Windows 可选）**：未安装 LibreOffice 时，`preview.py` 与 `doctor.py` 会自动探测本机 Microsoft Word（`Word.Application`）或 WPS（`KWPS.Application`）COM 自动化接口，自动更新目录域并导出 PDF，继续复用 `pypdfium2` 完成 Tier 3 分页与三线表核验（可设 `CDP_WIN_COM=0` 禁用）。
- **无自动化环境手动更新域操作卡**：
  1. 在 Microsoft Word 或 WPS 中打开 `draft.docx`；
  2. 按 `Ctrl+A` 全选正文，按 `F9`（笔记本为 `Fn+F9`）更新全部交叉引用、图表编号域与目录；
  3. 弹窗选择 **「更新整个目录」**；
  4. 切换到「打印预览」逐页检查页眉、页码与三线表边框后保存。
- **Word 一键全量更新域 VBA 宏（含页眉/页脚/目录/图表域）**：
```vba
Sub UpdateAllFieldsAndTOC()
    Dim s As Section, hf As HeaderFooter, toc As TableOfContents
    ActiveDocument.Fields.Update
    For Each toc In ActiveDocument.TablesOfContents
        toc.Update
    Next toc
    For Each s In ActiveDocument.Sections
        For Each hf In s.Headers: hf.Range.Fields.Update: Next hf
        For Each hf In s.Footers: hf.Range.Fields.Update: Next hf
    Next s
    MsgBox "已更新全文域、目录与页眉页脚，请进入打印预览复核。", vbInformation
End Sub
```
