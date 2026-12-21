# 更新日志

本文件记录 `course-design-paper` 各版本的主要变更。

## [Unreleased]

### 文档与工程优化
- `README.md` 新增多客户端（Codex / Antigravity / Claude Code / Cursor）安装路径说明、动态版本徽章及解压提示。
- 统一 `agents/openai.yaml` 的展示名称为「课设与论文助手」。
- 新增 `CONTRIBUTING.md`（含高校公开格式预设贡献规范）与 `CHANGELOG.md`。
- GitHub Actions 工作流（`.github/workflows/ci.yml`）新增并发任务自动取消与 `pip` 依赖缓存。

## [v1.0.0] - 2026-12-21

### 首次公开发布
- 提供完整的中文课设与论文写作 Agent Skill（`SKILL.md`、`references/`）及配套 Python CLI 工具（`scripts/run.py` 等）。
- 支持三层架构：通用排版与质检引擎 + 5 套内置公开格式规则预设（`gb-thesis`、`hutb-thesis`、`hutb-design`、`hutb-annual`、`hutb-course`）+ 用户自备模板提取（`extract`）与原封面融合（`--merge-front`）。
- 支持 Markdown 转可编辑 Word、GB/T 7714 引文与题录双向核对、三线表与原生公式、LibreOffice 分页预览及逐项格式验收报告（`compliance_report.py`）。
- 内置完整合成样例、网页 AI 通用提示词、跨平台 CI（Linux / macOS / Windows）及可复现的发布打包校验脚本（`tools/package_release.py`）。
