# Warness 项目交接

更新于 2026-11-28（Asia/Shanghai）。项目根目录为 `D:\project\ai\cli`。**交接文档规划的全部 4 个阶段（实时事件与客户端契约、会话检查点/分支/压缩、产物版本与文件回滚、办公与通用工具链及评测框架）代码均已编写完成**，当前处于等待审阅与端到端联调验收的阶段。

## 产品约定

Warness 面向本地单用户、多客户端，同时服务于企业办公交付（文档解析、资料整理、Excel 分析、文稿和 PPT 制作）与代码/通用工作区任务。简单查询可直接零模型调用本地工具，复杂交付才启动模型和渲染器。CLI 和第三方客户端共享公共 JSON-RPC 2.0 服务，桌面端可独立完成工作区、会话、消息、实时追踪、分支/检查点、压缩、文件回滚与工具调用。

采用 Node.js 24、TypeScript、SQLite（`node:sqlite`）、Pi Agent Core。模型地址、模型 ID、凭据及上下文限制全部由客户端通过 RPC 配置；全新安装可以在没有模型时工作。办公能力按需拉起 Python worker（`workers/office/worker.py`），企业风格、口径与开发规范交给按需加载的 Skill，计算与验收均为与 Pi 解耦的独立确定性工具。

## 已有实现与证据

| 入口 | 接手时要知道的行为 |
| --- | --- |
| `src/main.ts` | CLI 提供 `serve`、`stdio`、`discover`、`call`、`watch`（`--after`、`--json`）、零模型本地 `inspect FILE` 以及 `tool list/describe/invoke`。WebSocket 与 stdio 共用连接级通知与断开清理上下文；WebSocket 慢客户端缓冲超 `1 MiB` 时以 `1008 SLOW_CLIENT` 断开，客户端凭 `cursor` 重连续读 |
| `src/client.ts` | 独立 WebSocket JSON-RPC 客户端（仅依赖 `ws`）：按请求 `id` 匹配响应，单独处理服务端通知，内置 `subscribeRun` 支持按 `cursor` 去重与早到通知缓冲 |
| `src/store.ts` | 事务化版本迁移（当前 `PRAGMA user_version = 4`）：保留原有 6 表，新增 `branches`、`branch_messages`、`checkpoints`、`compactions`、`rollback_plans`、`artifacts`、`artifact_versions`、`batch_ops`、`batch_op_items`、`computation_results`、`verification_records`。旧库自动按原顺序将历史已完成消息回填至默认 `main` 分支。`atomic()` 事务提交后统一派发事件，`ROLLBACK` 丢弃 |
| `src/artifacts.ts` | 内容寻址 Blob 仓（`WARNESS_HOME/blobs`）、严格工作区路径限制（防御 `..`、跨卷、符号链接与 Windows 目录联接）、同目录临时文件原子替换、首次覆写未追踪文件时自动以版本 0 快照保护原稿、带外部手改冲突检测的文件回滚与批量整理（预览/应用/撤销） |
| `src/service.ts` | 已注册 **38 个 RPC 方法**：系统发现（`system.initialize`、`rpc.discover`）、工作区与会话（`workspace.create/list/get`、`session.create/list/get/fork`、`branch.list`）、检查点/回滚/压缩（`checkpoint.create/list`、`rollback.preview/apply`、`context.inspect/compact`）、模型与运行（`model.configure/list/remove`、`message.send/list`、`run.get/list/cancel/respond`）、实时事件（`events.read/subscribe/unsubscribe`）、产物与整理（`artifact.write/list/get/read/versions`、`fs.organize.preview/apply/undo`）、工具/Skill/血缘/验收（`tool.list/describe/invoke`、`skill.list/load`、`result.list/get`、`verification.list`） |
| `src/model.ts` | 支持 OpenAI Chat Completions 流式推理、统一工具调用转发（`tool.started`/`tool.completed`）与上下文压缩摘要生成（`summarizeText`）；凭据仅驻留内存 |
| `src/tools.ts` | 与 Pi 解耦的统一工具注册表，按 `core`（`run.ask_user`）、`coding`（`fs.list/read/edit/search`）、`office`（`office.workbook.inspect/read_range/aggregate`、`office.word.extract`、`office.ppt.inspect_template/render`、`office.brief.generate`、`office.verify`）分包管理；同时服务于 `tool.invoke` 与 Pi Agent 工具调用 |
| `src/office_worker.ts`、`workers/office/worker.py` | 按需懒启动的 Python 办公 worker（newline-delimited JSON-RPC）。支持 `openpyxl`/`duckdb`/`python-docx`/`python-pptx`（并提供 stdlib zip/XML 降级读取），支持公式/缓存值/LibreOffice 重算核查与 PPT 越界/标题截断/渲染检查；依赖清单见 `workers/office/requirements.txt` |
| `src/skills.ts`、`skills/` | 按任务按需加载内置与工作区 `.warness/skills/` Markdown Skill，已内置 `operating-review.md` 与 `coding-workflow.md` |
| `evals/` | 30 样本三组对照评测框架（`README.md`、`tasks.example.json`、`runner.ts`），含留出集标记、硬错误清单与二次修改成本测试项 |

## 阶段完成状态与待验证清单

> 本次全部依据源码静态核对完成（严格遵守“未主动要求时不自行构建或测试、不使用 Git”的协作约定）。以下运行态验收项待审阅后统一执行：

1. **阶段 1（已完成实现，待联调验收）**：双客户端中途接入 `events.subscribe` / `watch`、断线按 `cursor` 续读与 `events.read` 一致性、`requestId` 幂等与同会话并发 `SESSION_BUSY`、stdio 与 WebSocket 同契约。
2. **阶段 2（已完成实现，待联调验收）**：旧版 v0 SQLite 自动迁移、三轮后回滚到第二轮且保留旧第三轮分支可查、`rollback.apply` 幂等与冲突拦截、`context.compact` 压缩前后来源可定位及失败保留原上下文。
3. **阶段 3（已完成实现，待联调验收）**：生成初稿 → 二版修改 → 外部手工修改（如 PowerPoint 保存）→ `rollback.preview` 识别外部编辑 → `rollback.apply` 返回 `EXTERNAL_EDIT_CONFLICT` 保住外部编辑；批量整理预览/应用/撤销。
4. **阶段 4（已完成实现，待真实样本与模型验收）**：`npm start -- inspect 销售.xlsx` 零模型列出工作表；安装 `workers/office/requirements.txt` 后跑通“销售明细 Excel + 财务口径 Word → 可追溯简报 + 真实企业 PPT 模板（含第 4 页局部修改）”及 30 样本三组对照评测。

## 协作要求

1. **用户体验**。默认保护用户原稿（未追踪原稿首次写入前快照为版本 0；PPT 渲染基于模板写入副本），新增硬编码已统一记录在 `ARCHITECTURE.md`。
2. **开发体验**。未主动要求时不自行构建或测试；不使用 Git 进行代码回滚；优先无头调试。
3. **AI Agent 使用体验**。全部方法均可通过 `rpc.discover` 与 `tool.describe` 发现完整 Schema，错误码与事件游标结构化稳定。
