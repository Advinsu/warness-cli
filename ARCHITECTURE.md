# Warness 架构设计

## 模块化工程结构

Warness 采用分层、高内聚的模块化工程架构，将存储、运行时、统一工具包、JSON-RPC 服务端/客户端、CLI 交互与 Python Office Sidecar 彻底解耦，避免单文件膨胀：

```text
cli/
├── src/
│   ├── main.ts                     # CLI 轻量级入口路由
│   ├── cli/                        # 命令行子模块 (serve, config, chat, commands, shared)
│   ├── rpc/                        # JSON-RPC 2.0 协议路由、客户端与领域处理器
│   │   ├── client.ts               # WebSocket JSON-RPC 客户端与事件流去重订阅
│   │   ├── types.ts                # 协议 Schema、错误目录与共享查询上下文
│   │   ├── service.ts              # 服务装配与批处理分发
│   │   └── handlers/               # 按领域拆分的 RPC 处理器 (workspace, rollback, context, run, events, artifact)
│   ├── runtime/                    # 智能体运行时内核
│   │   ├── agent-runner.ts         # Pi Agent Core 调度、动态工具热挂载、断点续跑消息修复
│   │   ├── context-budget.ts       # 上下文 Token 预算投影与滚动前缀摘要
│   │   ├── policy.ts               # 动态 toolPacks 路由、联网搜图门控与任务计划账本格式化
│   │   └── skills.ts               # 内置与工作区 .warness/skills 懒加载器
│   ├── store/                      # 持久化与原子产物层
│   │   ├── db.ts                   # SQLite WAL 存储与事务迁移 (Schema v7: 含 task_plans 与 runs.configJson)
│   │   ├── paths.ts                # 工作区边界校验、符号链接/联接防护与原子文件替换
│   │   ├── artifacts.ts            # 内容寻址 Blob 仓、v0 原稿保护与幂等写入回执
│   │   └── organize.ts             # 带外部手改冲突检测的文件回滚与批量整理
│   └── tools/                      # 统一工具注册表 (同时支撑 RPC tool.invoke 与 Agent 调用)
│       ├── types.ts                # 工具契约与上下文定义
│       ├── registry.ts             # 工具注册、动态包过滤与只读探索子集投影
│       ├── core.ts                 # 核心能力: run.ask_user, context.read_item, task.plan, task.explore, office.enable
│       ├── coding.ts               # 研发能力: fs.list, fs.read, fs.write, fs.edit, fs.search, shell.exec
│       └── office/                 # 办公三件套与视觉工具 (worker-client, workbook, document, media, presentation)
└── workers/office/                 # Python 办公渲染与核验 Sidecar
    ├── worker.py                   # 轻量级 stdio JSON-RPC 分发器 (21 个处理器)
    ├── common/utils.py             # 颜色空间、字宽度量、单元格解析与 LibreOffice 探测
    ├── workbook/                   # Excel 读写、聚合、原生公式排版生成 (compose_xlsx) 与重算验收 (verify_xlsx)
    ├── document/                   # Word 提取/内嵌图导出、正式报告生成 (word_ops)、ZIP 检视与图谱渲染
    ├── visual/                     # 图片预览/裁切、去水印联网搜图 (web_images) 与出版级图表 (chart_render)
    └── ppt/                        # 母版 DNA 自动提取、SlideCanvas 排版上下文、4 类版式引擎与双层 QA 审稿
```

## 核心全能与办公增强机制

1. **动态工具包路由（零稀释研发体验）**：未显式指定 `toolPacks` 时，`policy.ts` 根据用户意图自动选择精简研发包 `['core', 'coding']` 或全套办公包 `['core', 'coding', 'office']`；精简模式下暴露 `office.enable` 支持运行中途按需热挂载办公工具。
2. **完整研发闭环（`coding` 包）**：支持 `fs.write`（受产物版本层保护的新建/覆写）与 `shell.exec`（严格限定工作区目录、超时与输出截断的编译/测试执行）。
3. **长任务护栏（`core` 包 & `run.resume`）**：
   - `task.plan`：持久化在 SQLite `task_plans` 表的里程碑账本，自动注入每轮系统提示，跨压缩不丢失。
   - `task.explore`：隔离上下文的只读子代理，调研多文件/多表后仅向主对话返回精炼结论与来源锚点。
   - `run.resume`：基于 `runs.configJson` 与 `run_items` 自动修复中断前的工具调用链，支持网络波动或中断后原地续跑。
4. **办公三件套全栈产出与验收（`office` 包）**：覆盖 `.xlsx`（`office.workbook.compose` + LibreOffice 公式重算 + `office.verify`）、`.docx`（`office.word.compose` 正式排版与血缘附录）与 `.pptx`（`office.ppt.compose` 母版风格继承、多元构图、联网/本地配图与 `office.ppt.audit` 视觉审稿）。
