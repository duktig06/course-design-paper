# 课设与论文助手

[![跨平台检查](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml/badge.svg)](https://github.com/duktig06/course-design-paper/actions/workflows/ci.yml) [![最新版本](https://img.shields.io/github/v/release/duktig06/course-design-paper)](https://github.com/duktig06/course-design-paper/releases/latest) · Python 3.10+ · [MIT](LICENSE)

**把中文论文初稿变成可编辑的 Word，并看清哪些地方还没通过检查。** 用课程要求或学校模板核对版式，逐条比对正文引文和文末题录，生成能对照阅读的验收报告。也可以只用它整理选题、做证据表或审阅已有稿件。

[下载安装包](https://github.com/duktig06/course-design-paper/releases/download/v1.0.0/course-design-paper-v1.0.0.zip) · [使用说明](使用说明.md) · [网页 AI 提示词](网页AI通用提示词.md) · [反馈问题](https://github.com/duktig06/course-design-paper/issues/new/choose)

## 先看一个例子

同样三条记录，按文件名或按内容去重，最后都剩两条。保留下来的记录相同吗？[完整样例](examples/complete.json)把输入、比较规则和推导依据写在一起。生成的 Word 用一张三线表说明差别，验收报告则检查表格、正文、目录和页码。

<table>
<tr><th width="52%">Word 正文实测预览</th><th>验收报告摘录</th></tr>
<tr><td><img src="examples/preview.png" alt="两种去重规则的三线表和实验结论"></td>
<td valign="top">

**本例实测** · 3 页，正文从第 1 页编号

| 检查项 | 结果 |
| --- | --- |
| 纸张 | A4 |
| 正文 | 12 pt，1.5 倍行距 |
| 表格 | 三线表 |
| 目录 | 3 个条目与页码相符 |
| 自动检查 | 10 项通过，0 项未通过 |
| 人工复核 | 封面 |

[查看完整验收报告](examples/验收报告.md)

</td></tr>
</table>

## 选择一种用法

**在网页 AI 中试用** · 复制[通用提示词](网页AI通用提示词.md)，再粘贴已脱敏的任务要求。可以直接获得提纲、证据清单和修改建议。网页端能否生成文件取决于所用平台。

**在本地 Agent 客户端中使用** · 下载 [Release](https://github.com/duktig06/course-design-paper/releases/latest) 中的安装包（建议用系统自带图形解压工具解压，避免部分旧版命令行 `unzip` 无法正确显示中文文件名），将完整的 `course-design-paper` 文件夹放入对应客户端的技能目录（已有同名版本请先备份），然后开启新会话或直接指定 [SKILL.md](SKILL.md) 路径：

| 客户端 | 推荐技能目录 | 示例调用 |
| --- | --- | --- |
| **Codex / Antigravity** | `~/.agents/skills/course-design-paper/` | `$course-design-paper ...` 或直接提问 |
| **Claude Code** | `~/.claude/skills/course-design-paper/` | `/course-design-paper ...` 或直接提问 |
| **Cursor** | `.cursor/skills/course-design-paper/` | 对话中提及技能或指定 `SKILL.md` |
| **其他 Agent Skills 客户端** | 对应技能根目录下的 `course-design-paper/` | 确认存在 `course-design-paper/SKILL.md` |

> $course-design-paper 请对照我提供的评分表和初稿，列出每条要求对应的段落、证据缺口和改法。保留原件，只在副本中修订。生成 Word 后，告诉我哪些格式已核对、哪些仍要在打印预览中确认。

**在终端生成 Word** · 在解压后的项目根目录执行。请使用 Python 3.10 或更高版本，macOS 和 Linux 上可将 `python` 换成 `python3`，Windows 可用 `py -3`。第二行会在当前目录创建或复用独立环境并安装依赖。

```sh
python scripts/run.py setup --check
python scripts/run.py setup --install --venv .venv --verify
python scripts/run.py build examples/complete.json --out demo-check
```

打开 `demo-check/验收报告.md`，再看终端的 `output_docx`。有 LibreOffice、中文字体及完整依赖时，本例可生成 `report.docx`、`check.pdf` 和逐页预览图。缺少分页条件时会生成 `draft.docx`，并提示页码尚未核验。重跑请换一个新输出目录。

## 换成自己的材料

| 我想做什么 | 从这里开始 |
| --- | --- |
| 导入 Markdown，了解初稿为什么被拦截 | [示例原文](examples/quickstart.md) · [操作与排错](使用说明.md) |
| 对照学校模板、保留原封面、检查评分项 | [模板工具](references/workbench.md) · [教师要求](references/teacher.md) |
| 使用中文学位论文或湖南工商大学格式预设 | [五个内置预设与适用范围](references/presets.md) |
| 检查 GB/T 7714 引文、未引文献或题录顺序 | [引文规范](references/citation.md) · [证据核查](references/evidence.md) |
| 处理公式、图表、分节页码、附录和长稿 | [生成接口](references/tools.md) · [写作方法](references/writing.md) |
| 排查依赖或确认当前客户端能做什么 | [运行条件](references/runtime.md) · [质量检查](references/quality.md) |

仓库不含校徽、学校原表或官方模板。请自备有权使用的副本，按当届院系通知复核。复杂分节、文本框和签署页需人工比对。引文匹配也不能证明原文支持论点。请遵守课程的 AI 使用要求，并核实数据与来源。

## 验证与反馈

```sh
python scripts/run.py selftest
python scripts/run.py compat --summary
python scripts/eval_suite.py benchmark
```

最后一条需要使用已安装依赖的解释器。自动化测试使用合成样例，客户端实测方法见[使用说明](使用说明.md)。提 Issue 时请提供最小复现，删除学号、姓名、真实论文和本地路径。贡献高校预设或代码见 [CONTRIBUTING.md](CONTRIBUTING.md)，版本变更见 [CHANGELOG.md](CHANGELOG.md)，联网查询与私密报告见 [SECURITY.md](SECURITY.md)。

**English** · An Agent Skill and Python toolkit for Chinese academic writing. Build editable DOCX files, cross-check citations, and compare document formatting against course or university requirements.
