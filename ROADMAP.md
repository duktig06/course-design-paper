# Roadmap · 演进路线图

本项目围绕中文课程设计、实验报告与学位论文的「真实取证 → 规范写作 → 可编辑 Word 排版 → 逐项验收」闭环持续演进。

## 已完成里程碑

- **v1.0.0**：开放 Agent Skill + 离线 Python 工具链、三层合规架构、GB/T 7714 核查与逐项验收报告。
- **v1.1.0**：严格 LaTeX → 原生 OMML 公式引擎、跨论文个人文献库、6 种引文标准切换、七项排版防御与正文纯净度审计。
- **v1.1.1**：`data_bindings` 格式化安全白名单、Windows UTF-8 与探测加固、零 `ResourceWarning`、Tier 2 透明度警示横幅、一键元数据脱敏 `run.py sanitize`、发行包瘦身与自动发版 CI。
- **v1.2.0**：`Markdown-First` 一步编译流、课设代码自运行证据闭环 `runner.py` + `capture.cjs` 增强、声明式高校预设库 `presets/*.json`（8 套预设）+ `--as-preset-pr`、Windows Word/WPS COM 分页后端、`pyproject.toml` + `scripts/cdp/` 模块化子包与三层测试体系。
- **v1.3.0**：模板合并补齐编号/安全超链接与 `--merge-dry-run` 预检、脚注/表格批注修订扩展、公式 `\limits`/`\nolimits` 与 `\mathbf{\alpha}` 嵌套支持、审稿统计语境降误报与 `.cdp-lint.json`、可选 Matplotlib 300 DPI 学术图表后端、在线引文缓存退避与 `.xlsx`/只读 SQLite 数据绑定。
- **v2.0.0**：真模块化 `cdp/` 架构 + 进程内统一调度 + `DocxContext` 单次解析复用（质检提速 4.3x）；智能单轮分页 + 持久化 LibreOffice Profile 池 + 内容寻址磁盘 PDF 缓存 + 并行 PNG 导出（温构建提速 7x～10x）；零工具指纹原生 Word 输出 + 默认自动脱敏 + 7 项实测排版修复 + `.doc` 透明转换；5 类视觉瑕疵检测 + 有界版面自愈（Auto-Fit）+ 2×3 Contact Sheet 拼图巡检（视觉 Token 降 80%+）；零依赖纯 Python Chrome/Edge CDP 实测截图与 6 大类四级降级学术绘图引擎。

## 后续规划（欢迎社区共建）

- **高校公开预设扩充**：通过 [高校预设贡献模板](.github/ISSUE_TEMPLATE/preset_request.yml) 与 `run.py extract --as-preset-pr` 覆盖更多本科与研究生院公开规范（严守不夹带校徽/官方原表原则）。
- **跨段落复杂批注与多作者协同修订**：进一步增强复杂表格合并单元格与跨节批注的定位鲁棒性。
- **更多脱敏实战案例**：补充 Web 全栈课设、机器学习实验报告与经管实证论文的端到端脱敏复现样例。
