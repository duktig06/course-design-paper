# 参与贡献

欢迎提交 Bug 修复、文档改进以及**各高校公开格式规则预设**。提交前请先阅读以下边界与检查要求。

## 报告问题与提交改动

- 先搜索 [Issues](https://github.com/duktig06/course-design-paper/issues)。报告问题时附上系统、Python 和项目版本、最小复现命令、预期与实际结果。涉及隐私或安全的问题请按 [安全说明](SECURITY.md) 处理。
- 从自己的 Fork 新建分支，每个 PR 聚焦一项改动。说明改动原因、关联的 Issue 和实际跑过的检查。涉及输出格式时，请附合成样例的前后对照。
- Python 代码使用 4 个空格缩进，函数与变量使用 `snake_case`，保持 Python 3.10 兼容。修复缺陷时在 `scripts/selftest.py` 添加回归用例，命令变更同步更新文档。

## 必须遵守的公开边界

本仓库采用**三层架构（通用引擎 / 公开格式规则 / 用户自备素材）**，请务必遵守：

- **禁止提交**任何高校的校徽、校名图片、官方空白 Word 模板、诚信声明/版权授权书/评审表原件。
- **禁止提交**真实学生论文、姓名、学号、导师联系方式、本地绝对路径或 API 密钥。
- 所有示例、测试用例与 Issue 复现均须使用**完全合成的脱敏数据**。

## 贡献新的高校格式预设

如果你希望新增本校的课程设计、学年论文或毕业论文格式预设，请按以下步骤操作：

1. **确认公开出处**：准备好学校教务处或研究生院公开发布的格式规范链接及适用范围（学校、培养层次、年级/届别、文种、不适用的专业类型）。
2. **编写规则配置**：参考 `presets/gb-thesis.json` 与 `presets/hutb-*.json` 预设，可直接运行 `python scripts/run.py extract "学校模板.docx" --as-preset-pr --preset-id myuni-thesis --school "示例高校" --output presets/myuni-thesis.json` 生成脱敏草稿，再核对仅保留公开的页边距、字体字号、行距、标题层级、目录、页眉页脚、三线表与附录编号配置（受 `presets/schema.json` 校验）。
3. **补充文档说明**：在 `references/presets.md` 的内置预设表格中补充对应预设 ID、适用范围与需要用户自备的素材清单。
4. **同步白名单（如有新文件）**：本仓库 `.gitignore` 采用显式允许列表。若新增文件，需同步更新 `.gitignore` 与 `scripts/compat_harness.py` 中的 `PACKAGE_FILES`。打包脚本也读取这份清单。

## 本地验证步骤

提交 Pull Request 前，请在仓库根目录执行以下检查，确保全部通过：

```sh
ruff check scripts tests tools
python scripts/run.py setup --check
python scripts/run.py presets validate
python scripts/run.py compat --summary
python scripts/run.py selftest --full
python scripts/eval_suite.py benchmark
python tools/package_release.py --out /tmp/cdp-dist-check
```

若本机已安装 LibreOffice 与中文字体，请额外运行分页渲染检查：

```sh
python tools/smoke_render.py
```

提交前请确认工作区干净，未将测试输出目录、虚拟环境或个人文档带入暂存区。
