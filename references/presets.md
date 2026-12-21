# 三层架构与高校格式规则预设

公开版采用**三层解耦架构**，既保留高校排版适配能力，又避免公开分发学校原始素材：

| 层次 | 职责 | 内容位置 |
| --- | --- | --- |
| 通用论文引擎 | 写作方法、证据核查、引文对账、OMML 公式、三线表、多节页码与质检 | `scripts/report.py`、`audit.py`、`preview.py`、`check_all.py` |
| 学校格式规则 | 依据公开规范或模板提取的纯配置规则（字号、字体、行距、目录、页眉页脚、表注、附录编号） | `scripts/presets.py` + `template.py --extract-rules` |
| 用户自备素材 | 校徽、官方封面、诚信声明、版权授权书、空白评审表、AI 使用说明表等原件 | 仅存于用户本地任务目录，绝不随公开包分发 |

## 内置公开规则预设

查看全部预设：`python3 -B -X utf8 scripts/presets.py list`

| 预设 ID | 适用范围 | 关键排版特性 | 用户自备素材 |
| --- | --- | --- | --- |
| `hutb-thesis` | 湖南工商大学普通中文本科毕业论文 | A4，边距 30/25/30/20 mm；宋体小四固定22磅；黑体四号加粗一级标题、宋体小四加粗二级标题；中英文摘要独立成页+罗马数字连续页码；目录黑体三号加粗标题+一二级加粗固定22磅+罗马数字重编号；正文“第X页 共X页”+指定页眉；三线表五号宋体+小五号表注；附录图表 `图A-1`/`表A-1` 独立编号；按页圈码脚注 | 正式封面、诚信声明、版权授权书、2026届 AI 使用说明表 |
| `hutb-design` | 湖南工商大学普通中文本科毕业设计 | 同 `hutb-thesis`，正文下限 15000 字 | 同上 |
| `hutb-annual` | 湖南工商大学学年论文 | A4，边距 30/25/30/20 mm；宋体四号固定24磅；无默认目录；正文下限 4000 字、文献 ≥ 5 条 | 正式封面、末页空白评审表 |
| `hutb-course` | 湖南工商大学课程设计报告 | 同 `hutb-annual`，层次编号 `1.`/`1.1`/`1.1.1` | 正式封面、课程原表与评审表 |
| `gb-thesis` | 通用中文学位论文（任意高校起点） | 独立中英文摘要罗马页码、独立目录、固定22磅正文、三线表、附录独立编号 | 本校正式封面、声明与授权书 |

## 标准使用流程（以任意高校毕业论文为例）

1. **识别范围与核对最新规范**：先确认 `(学校, 学院/专业, 培养层次, 年级/届别, 文种, 语种/类别)`。切勿将普通中文毕业论文预设套给艺术设计类、外语专业、研究生或继续教育。
2. **优先提取用户上传模板格式**：若用户上传了本校 `.docx` 模板，先运行：
   ```sh
   python3 -B -X utf8 scripts/template.py "学校模板.docx" --extract-rules --output extracted_rules.json
   ```
   核对提取的页边距、分节、页眉、各级标题与目录样式；有冲突时记录 `teacher.decisions` 或 `teacher.unresolved`。
3. **初始化草稿（支持直接从 Markdown 导入）**：
   ```sh
   python3 -B -X utf8 scripts/init_draft.py --preset hutb-thesis --title "论文题目" --cohort "2026届" --output draft.json
   # 或直接导入 Markdown 并套用预设（配合 --no-cover 准备融合学校官方封面）
   python3 -B -X utf8 scripts/init_draft.py --from-md paper.md --preset hutb-thesis --no-cover --output draft.json
   ```
4. **融合用户自备官方封面与声明页（如上传了学校模板）**：
   生成正文稿后，用 `template.py --merge-front` 将学校模板的前置封面与声明页原样保留到新副本开头（自动重映射图片关系并强制 OOXML 校验，不改动原模板）：
   ```sh
   python3 -B -X utf8 scripts/template.py "学校模板.docx" --merge-front "check-out/report.docx" --output "融合封面版.docx"
   ```
5. **输出逐项格式验收对比报告**：
   ```sh
   python3 -B -X utf8 scripts/compliance_report.py "融合封面版.docx" --draft draft.json --layout check-out/layout.json --format md
   ```
