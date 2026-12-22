# 项目运行与证据

## 运行前

从项目说明、依赖锁、启动脚本、入口、路由、数据模型、测试和示例输入找出最短可复现实验。先核对本地命令会做什么，不执行未审查的远程脚本、系统修改、生产库迁移或部署。使用独立工作副本、临时目录、回环地址、测试账户与专用数据库。避免连接真实支付、发信、云写入或清空数据。必要的外部写入另行确认。缺失凭据不要从其他项目或个人配置中寻找。仅收集本次任务所需内容，不回传到 Skill 作者或分发站点。

## 选择证据

- 临时记录每项测试的输入、预期、实际、结论、证据路径、版本及环境。覆盖正常流程、关键边界和异常恢复，选最有解释力的画面。使用构造数据应标为测试样例，实测指在这组输入上真实执行得到的输出。
- Web / GUI 课设**默认要求真实运行截图**：经用户授权后根据真实框架、锁文件和文档在隔离副本启动回环服务，优先用本包内置的**零依赖 Python Chrome/Edge CDP 截图引擎** `python scripts/run.py capture plan.json shots --serve-cmd "..." --cwd ./proj --copy-work`（自动探测本机 Chrome/Edge，2x Retina 高清、支持 `clipSelector` 精准裁剪与敏感文本/DOM 自动打码，收尾自动终止服务并输出可直接嵌入草稿的 `figures.json`），不得仅放抽象架构图充数。后台或数据库功能可通过本地测试、接口响应和查询前后差异核验。避免拍下连接字符串或登录凭据。
- 桌面项目运行真实窗口，用可用的电脑操作能力截图应用窗口并避开个人资料。CLI 项目编译、记录标准输出和退出码，有终端界面时截取真实窗口，否则保留原始输出并排为代码或表格。图像处理需保留原图、具体参数、输出及指标，展示相同区域和尺度。不能用重新绘制的界面充当实测。
- 图表优先用 `python scripts/run.py diagram <spec.json|spec.mmd|spec.svg> --out <dir>`（四级降级：SVG+CDP 300 DPI → Matplotlib → 增强 Pillow 灰度纹样 → 矢量 SVG），支持分层架构图（`layers`）、E-R 图（`er`）、流程图/状态机/调用图（`flow`/`state`/`callgraph`）、学术统计图（`bar`/`grouped_bar`/`line`/`scatter`/`box`，含误差棒与灰度纹样）、SVG 与离线 Mermaid。系统图依据源代码与调用关系，勿凭项目名补全。图像采集先排除密钥、真实账号、姓名、绝对路径、头像及无关标签页，逐张复查。
- 运行失败时先定位环境或数据缺口，使用已有测试、合法样例和用户提供的运行记录，说明来源。项目自身缺陷如实报告，未经要求不要改代码以制造通过结果。若课程要求截图且没有证据，说明缺哪一步。
- 收尾按本次记录的进程和目录精确清理。确保报告重新打开后仍能独立显示所有图片。

## 零依赖网页截图工具（Python CDP 默认，Playwright 可选）

默认使用 `python scripts/run.py capture plan.json shots`（纯 Python 标准库 RFC 6455 WebSocket + 本机 Chrome/Edge CDP，零 Node.js 依赖；可用 `--serve-cmd "..." --cwd ./proj --copy-work` 一键在隔离副本拉起服务、等待就绪、截图并自动回收子进程；亦可用 `--backend playwright` 调用 `capture.cjs`）。只支持受信任本机回环服务（`127.0.0.1` / `localhost` / `[::1]`）。支持 `goto`/`click`/`fill`/`select`/`wait`/`expect`/`shot`、`viewport`、`deviceScaleFactor`（默认 2.0）、`clipSelector`、`fullPage` 与敏感信息自动 DOM 打码，自动产出 `figures.json`。示意如下：

```json
{"url":"http://127.0.0.1:8080/","viewport":{"width":1280,"height":800},"deviceScaleFactor":2.0,"steps":[
  {"action":"fill","selector":"#query","value":"8"},
  {"action":"click","selector":"#search"},
  {"action":"wait","selector":"#result"},
  {"action":"expect","selector":"#result","text":"下标 2"},
  {"action":"shot","clipSelector":"main","name":"result.png","mask":[".account"]}
]}
```

还支持 select 的 value 选项。shot 省略 selector 截取视口；mask 为选择器列表，必要时先等待敏感元素出现并确认遮挡。expect 核对可见节点内的文字，异步项目应等待对应结果再断言。仅使用新截图文件名。也可使用其他适合当前项目的工具。
