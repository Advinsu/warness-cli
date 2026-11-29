# Warness CLI

Warness 是 RPC 优先的本地单用户、多客户端 Agent Harness，同时覆盖办公交付（文档解析、Excel 分析、文稿与企业 PPT 模板）与代码/通用工作区任务。完整设计见 [架构设计](ARCHITECTURE.md) 与 [项目交接](PROJECT_HANDOFF.md)。

## 环境与启动

- 运行时：Node.js 24.19+（直接运行 TypeScript），进入本目录执行 `npm ci`。
- 办公 Worker（按需）：Python 3，完整读写与渲染功能建议安装 `pip install -r workers/office/requirements.txt`（可选环境变量 `WARNESS_PYTHON` 指定解释器；公式重算与 PPT 转 PDF 需本机安装 LibreOffice `soffice`）。

PowerShell 中启动共享服务：

```powershell
$env:WARNESS_TOKEN = [guid]::NewGuid().ToString('N')
npm start -- serve
```

默认地址为 `ws://127.0.0.1:47831`，可用 `WARNESS_PORT` 指定端口、`WARNESS_HOME` 指定状态目录（默认 `~/.warness`）。

## 常用 CLI 命令

```powershell
# 零模型本地检查 Excel/CSV/Word/PPT 结构（无需启动模型或服务）
npm start -- inspect .\销售明细.xlsx

# 发现全部 RPC 方法与 Schema
npm start -- discover

# 工作区、会话、发消息与持续订阅事件流
npm start -- call workspace.create '{"path":"D:/project/ai"}'
npm start -- call session.create '{"workspaceId":"替换为工作区 ID"}'
npm start -- call message.send '{"sessionId":"替换为会话 ID","profileId":"office","requestId":"msg-001","content":"按区域汇总确认收入","toolPacks":["core","office"],"skills":["operating-review"]}'
npm start -- watch 替换为运行ID --after 0 --json

# 直接调用统一工具注册表（零模型）
npm start -- tool list
npm start -- tool describe office.workbook.inspect
npm start -- tool invoke office.workbook.inspect '{"workspaceId":"替换为工作区 ID","params":{"relPath":"销售明细.xlsx"}}'
```

Windows shell 如遇 JSON 引号转义问题，可使用 `@params.json` 或 `-` 从标准输入传入参数。

## 客户端配置模型

启动时模型列表为空，调用 `model.configure` 注册连接配置后在 `message.send` 或 `context.compact` 中指定 `profileId`（密钥仅驻留内存，重启后重新提交即可）：

```json
{"jsonrpc":"2.0","id":2,"method":"model.configure","params":{"id":"office","protocol":"openai-completions","baseUrl":"https://inference.example.invalid/v1","modelId":"your-model","contextWindow":32768,"maxTokens":4096,"apiKey":"provided-by-client"}}
```

## 实时订阅、回滚与评测

- 实时推送：`events.subscribe` 返回 `subscriptionId`，随后推送 `events.notification` 通知；断连后可用最后处理成功的 `cursor` 重新订阅或调用 `events.read` 补读。
- 检查点与回滚：使用 `checkpoint.create`、`rollback.preview`、`rollback.apply` 支持纯对话回滚（自动保留旧后缀分支）与带外部编辑冲突保护的产物回滚；`context.inspect` / `context.compact` 支持无损历史摘要压缩。
- 质量评测：三组对照评测方案与 30 样本模板见 [evals/README.md](evals/README.md)。

## 文件写入与办公验收

数据库版本 5 在同一事务保存版本、待写入磁盘的操作及可选的请求回执。服务启动时比较旧哈希、目标哈希和磁盘内容，恢复尚未完成的写入。外部改动与记录冲突时会保留文件。第三方重试 artifact.write 时应复用 requestId 与相同参数。

message.send 省略 toolPacks 时可使用办公、澄清和目录查看工具。显式空数组启用纯聊天。office.verify 的 PPT 结果在 details.checks 中分别报告结构、PDF 渲染、渲染文本和人工审阅。自动检查通过需要 python-pptx、LibreOffice 和 PDF 文本提取器（支持 -bbox-layout 的 pdftotext 或 Python 包 PyMuPDF）；检查器核对渲染文本并检查文本行重叠。人工审阅单独记录。工作簿聚合返回实际使用的 python 引擎。

## 模板制稿

通过 message.send 发送演讲目的、模板和附件的工作区相对路径，可在 skills 中指定 presentation-authoring。office.archive.inspect 可列出压缩包条目并只读取指定文本片段；office.ppt.compose 根据模型逐页决定的内容与版式，复用样页的母版、版式和背景。referenceSlide 从 1 起算，retainShapes 可选择样页中需要复制的装饰（索引从 0 起算）。输出为独立、可编辑的 PPTX，图文页保留图片原始比例。

预设版式包括封面、分栏、流程、横向条目、图文、矩阵、原生表格和转场。模型选择版式并可提供讲者备注和页末重点。版式按相对坐标布局，字号按模板有效画幅缩放。分栏、条目和图文最多 4 项，矩阵与流程最多 6 项，表格为 2 至 4 列、最多 5 行正文，单次最多 80 页。这些限额用于控制投屏密度和工具响应大小。ZIP 清单最多返回 250 项，每次最多读取 6 个文本成员，各 8 KiB。

office.ppt.preview 通过 LibreOffice 和 PyMuPDF 返回指定页的 PNG 预览（宽 1100 像素）。客户端可直接调用。视觉模型注册时可显式设置 supportsImages=true，使模型也能通过此工具看版式。纯文本模型走 office.verify 读取结构、渲染文本和重叠检查结果。
连接已有服务后可直接运行：`warness ppt PROFILE WORKSPACE "演讲目的与制稿要求" 模板.pptx 材料.docx`。该入口创建会话并跟踪运行，输出的 runId 可用于断线续读。

## 运行记录、工作区约定与局部换图

- SQLite v6 为新运行保存模型工作记录，聊天列表仍显示对话消息。run.items.list 按运行分页列出工作项与供应商 usage；run.items.read 按 itemId、offset 读取原始 JSON，每页 8192 个字符。旧数据库升级后原消息可用，早期运行缺失的工具参数和中间 token 用量无法补录。
- 自动上下文投影在模型请求前（包括工具返回后）检查预算。使用 UTF-8 字节数除以 2 作为 token 估计，预留至多半窗给输出。过大的工具结果投影为上下文引用，保留 1024 字符预览；模型可用 context.read_item 查当前运行或分支可见的原记录。较早的完整调用组可摘要，显式 context.compact 仍保留持久化摘要。供应商报告上下文溢出时至多额外尝试一次，将输入预算缩至 70%。事件 context.budget 说明该次决策。评测的 usage 统计主运行模型响应；辅助摘要成本需另计。
- 基础提示来自 prompts/base-v2.md；可选的 .warness/rules.md 放品牌与术语约定，每次发消息重新加载。当普通 RPC 请求明确提到 PPT 或幻灯片，自动选择 presentation-authoring。显式 skills 优先，空数组关闭自动选择。run.configuration 记录提示哈希、规则路径、实际加载的 Skill 和工具包。
- 先用 office.ppt.objects 读取指定页，取得 deckHash、slideId 和 objectId，再调 office.ppt.replace_picture，传入同一个 deckHash、页 ID、图片对象 ID 和 imageRelPath。在原路径创建新版本；并发修改返回冲突，保留文字、注释、版面位置、裁切和其他页。图片源路径与内容哈希随图片对象保存。旧稿返回未知来源，客户端仍可通过图片哈希核对素材。坐标为 OOXML 的 EMU；嵌套组合内使用组合坐标。文本概览截取前 240 字符。
- office.ppt.compose 的 requiredImages 只传用户明确要求使用的图片；成品按内容哈希核对。其他素材按用途选取。图片页可以只有图片、标题与图注。

### ZIP 图谱与视觉素材

支持图片输入的模型可在 model.configure 中显式设置 supportsImages=true，随后可以调用 office.image.preview 查看素材和 office.ppt.preview 查看渲染页。应先用已知图片验证模型端点的实际识别能力。

office.graph.inspect 读取 ZIP 内 graph.json 的节点、关系、候选节点 ID 和限制。包内有多个同名成员时用 member 显式定位。office.graph.render 以 overview 生成根节点关系和节点总量，以 local + focusId 生成真实邻接关系和可用的原文引文。生成的 PNG 带 ZIP 成员来源，可通过 office.ppt.compose 的 imageRelPath 插入。工具按归档流读取 JSON，无需解压和执行页面脚本。

figure 是单图证据版式：保留母版和可选图注，将正文留给一张等比完整图。office.image.crop 从预览过的截图派生局部 PNG，使用 0 到 1 的归一化边界，并在版本元数据中记录原图和裁切范围。office.ppt.review_pages 在一次转换里返回 1 至 5 张指定页的 1100 像素宽预览；图像能力已启用的模型收到按页编号排列的图片。

office.ppt.audit 可在模型运行内调用同一视觉端点发起独立审稿，使用选定页的实际渲染图和简短的听众／目的说明。审稿上下文从空状态开始，输出具体页码与修正建议，由主 Agent 判断并改稿。单次审阅最多 5 页，最多 6000 输出 token，用于限制审稿成本。

Agent 调用 compose 的 replacePages 时使用已登记的稿件及其最新磁盘版本。已登记稿件可原地更新，写入前校验哈希，以防正在修订的文件已被改动。首次从模板制稿应省略 replacePages。

image 版式可选 imageMarkers，在等比显示的图片上添加可编辑编号，并与旁边的 items 按顺序对应。坐标采用 0 至 1 的图片相对比例，最多四个；圆点宽度为页高的 4.5%，用于兼顾模板缩放和投屏辨识。图片裁到局部时，以派生图的可见区域为坐标基准。

视觉审稿批量选页只渲染一次，模型按单页审查，每组最多并行两页。每条结果带原始页码与审阅状态，单页失败时保留其他页的结果。
