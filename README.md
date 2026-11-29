# Warness CLI

**Warness** 是一个面向私有化/内网与容器环境的**全能型工作区 Agent Harness**，在保持完整软件工程研发能力（代码阅读、模块编写、命令行构建与测试验证）的基础上，重点强化了**专业办公全栈交付能力**（Excel 原生公式建模与重算、Word 正式报告排版、高管级 PPT 自动制稿与视觉回归审稿）。

> 架构与模块分层设计详见 [ARCHITECTURE.md](ARCHITECTURE.md)。

---

## 为什么选择 Warness（核心优势）

1. **内网可控 + 国产大模型，办公交付质量不输海外顶级 Harness**
   - 专为**企业内网 / 离线私有化部署**打造，原生适配任意 OpenAI 兼容端点（DeepSeek、Qwen、GLM、Kimi 等国产及私有化模型均可无缝接入），支持 `WARNESS_OFFLINE=1` 与显式禁网搜图门控，数据全程留在本地。
   - 通过**确定性程序计算 + 排版几何引擎 + 双层自动化回归验收**（Excel 公式重算校验、PPT 母版 DNA 提取与越界/孤字/空卡检测、双层视觉审稿），把国产大模型在复杂办公三件套（Excel / Word / PPT）上的交付稳定性与版面精致度拉齐至不输海外一线商业 Harness 的水准。
2. **极简 JSON-RPC 2.0 接入，第三方系统无需自研 Agent Runtime**
   - Warness 将完整的 Agent 运行时（多轮工具循环、上下文 Token 预算与滚动摘要压缩、SQLite 持久化会话分支/回滚、内容寻址产物版本管理、长任务里程碑账本、断点续跑与流式事件推送）封装为标准的 **WebSocket / stdio JSON-RPC 2.0 服务**。
   - 任何企业内部系统（Web 平台、OA / ERP、飞书/钉钉/企微机器人、桌面客户端）只需几行 RPC 调用即可立刻拥有完整的 AI 研发与办公交付能力，**完全无需自己维护复杂的 Agent Runtime、工具编排或文件防损坏逻辑**。
3. **研发与办公兼得，互不稀释**
   - 纯编程任务自动启用精简 `['core', 'coding']` 工具集，不塞入冗余的办公工具 Schema；一旦进入办公场景则自动加载全套三件套与视觉引擎，并支持运行中途按需热挂载。

---

## 效果预览

### 1. 终端交互体验（Codex CLI / Claude Code 风格）

开箱即用：进入任意项目目录直接运行 `warness` 即可挂载当前目录为工作区；首次启动自动检测 `HN_BASE_URL` / `HN_APIKEY` 环境变量并引导配置，对话中支持折叠式思考过程（`/thinking`）与紧凑工具调用反馈。

![Warness CLI 交互演示](docs/assets/cli-demo.jpg)

### 2. 高管级演示文稿自动制稿（原生图表 + 时间轴 + 多维版式）

支持零手改直接基于企业模板生成可编辑 `.pptx`，自动匹配标题字号与卡片留白，集成原生可编辑柱状图/环形图、明细表、里程碑时间轴与自动几何/渲染回归检查。

![年度经营复盘 PPT 效果预览](docs/assets/ppt-annual-report.jpg)

### 3. 母版基因自适应 & 多样化图文构图

自动提取任意 `.pptx` 模板的主辅色板、深浅色极性、圆角/直角几何风格与页眉 Logo 避让区；支持多图杂志画廊（`gallery`）、宽幅横图（`top_banner`）、非对称 Bento（`bento`）、全出血大片悬浮信息坞（`overlay`）与 240 DPI 出版级数据图并列对比。

![深色母版自适应与多样化构图预览](docs/assets/ppt-dark-visuals.jpg)

---

## 核心特性

- **动态工具包路由（编程与办公互不干扰）**：纯研发请求自动启用精简 `['core', 'coding']` 工具集（避免数千 tokens 的办公 Schema 稀释上下文）；遇到表格、文档或汇报任务自动挂载 `office` 工具包，运行中途也可通过 `office.enable` 热挂载。
- **完整研发闭环**：内置 `fs.list`、`fs.read`、`fs.write`、`fs.edit`、`fs.search` 与 `shell.exec`，所有文件写入自动经过内容寻址产物版本层（SHA-256 快照 + `v0` 原稿保护 + 外部手改冲突检测）。
- **办公三件套同源交付**：
  - **Excel (`.xlsx`)**：`office.workbook.inspect` / `aggregate` / `compose` + LibreOffice 无头公式重算与 `office.verify(kind="workbook")` 校验。
  - **Word (`.docx`)**：`office.word.extract`（支持导出内嵌高清图）与 `office.word.compose`（章节编号、高亮结论框、斑马纹表格、内嵌图表及 `resultIds` 数据血缘附录）。
  - **PowerPoint (`.pptx`)**：母版 DNA 提取、18 种可编辑版式、联网去水印搜图（支持显式禁用门控）、出版级 Matplotlib 图表与双层视觉审稿（`office.ppt.audit`）。
- **长任务护栏与断点续跑**：
  - `task.plan`：SQLite 持久化里程碑账本，跨轮次、跨上下文压缩持续注入提示。
  - `task.explore`：隔离上下文只读探索子代理，避免海量原始文件撑爆主对话窗口。
  - `run.resume`：保留中断前已完成的工具调用记录，支持失败或超时后原地续跑（CLI 输入 `/resume` 或 `warness resume <RUN_ID>`）。

---

## 快速开始

### 环境要求

- **Node.js**：`>= 24.19.0`（直接运行 TypeScript）
- **Python 3.10+**（办公工具按需拉起）：安装 `pip install -r workers/office/requirements.txt`
- **LibreOffice (`soffice`)**（可选，用于 Excel 公式重算与 PPT 转 PDF/PNG 渲染验收）

### 本地启动（单命令即开即用）

```powershell
# 1. 安装依赖
npm ci
pip install -r workers/office/requirements.txt

# 2. 可选：全局链接 warness 命令，之后在任意目录直接输入 warness 即可启动
npm link

# 3. 进入你的工作区目录并启动（首次进入若未设置环境变量会引导配置）
cd D:\你的项目或文档目录
warness
```

也可以预先通过环境变量传入接口信息，零交互直达对话页：

```powershell
$env:HN_BASE_URL = "https://your-openai-compatible-endpoint/v1"
$env:HN_APIKEY   = "your-api-key"
$env:HN_MODEL    = "your-model-id"   # 可选，不填会自动探测 /models 列表
warness
```

### Docker 容器运行（推荐用于全权限命令行与办公渲染）

仓库已内置 [Dockerfile](Dockerfile) 与 [docker-compose.yml](docker-compose.yml)（预装 Node 24、Python 虚拟环境、LibreOffice、Poppler 与 Noto/文泉驿中文字体）：

```bash
export WARNESS_TOKEN="your-secret-token"
export HN_BASE_URL="https://your-endpoint/v1"
export HN_APIKEY="your-api-key"

docker compose up -d --build

# 进入容器并在挂载目录 /workspace 中启动交互式对话
docker exec -it -w /workspace warness warness
```

---

## 极简 RPC 接入第三方系统（免自研 Agent Runtime）

启动 `warness serve`（或使用 `warness stdio` 管道模式）后，第三方业务系统只需通过标准 **JSON-RPC 2.0** 即可直接托管全部 Agent 生命周期，服务端自动处理工具循环、上下文压缩、文件版本保护与断线续读：

```ts
// 1. 建立 WebSocket 连接（携带 Bearer WARNESS_TOKEN）
// 2. 注册模型连接（凭据仅驻留内存，支持任意国产/内网 OpenAI 兼容接口）
await rpc('model.configure', {
  id: 'default',
  protocol: 'openai-completions',
  baseUrl: 'http://192.168.100.44:8000/v1',
  modelId: 'deepseek-v4.1-flash',
  contextWindow: 128000,
  maxTokens: 8192,
  supportsImages: true,
  apiKey: 'your-internal-key'
});

// 3. 绑定工作区与会话，发起任务（无需自己写工具调用循环或上下文管理）
const ws   = await rpc('workspace.create', { path: '/workspace/q4-review' });
const sess = await rpc('session.create',   { workspaceId: ws.id, title: 'Q4 经营复盘' });
const run  = await rpc('message.send',     {
  sessionId: sess.id,
  profileId: 'default',
  requestId: 'req-001',
  content: '读取销售明细.xlsx 并基于企业模板生成汇报 PPT 与正式 Word 报告'
});

// 4. 实时订阅流式输出（thinking.delta / tool.started / text.delta / run.completed）
await rpc('events.subscribe', { runId: run.runId, afterCursor: 0 });
```

> 可随时调用 `rpc.discover` 自动获取全部 48 个 RPC 方法的完整 JSON Schema、错误码与通知协议，便于前后端或任意语言 SDK（Python / Go / Java / TypeScript）快速对接。

---

## 对话内常用快捷指令

| 指令 | 说明 |
| --- | --- |
| `/thinking [compact\|full\|off]` | 不带参数查看上一轮完整思考；带参数切换折叠摘要（默认）/ 全量展开 / 隐藏 |
| `/plan` | 查看当前会话持久化的长任务里程碑账本 |
| `/resume` | 从最近一次中断或失败的步骤原地续跑 |
| `/model [名称]` | 快速切换当前会话使用的模型 ID |
| `/config` | 重新配置 `HN_BASE_URL`、`HN_APIKEY` 或视觉能力开关 |
| `/compact` | 压缩历史上下文并生成可追溯摘要 |
| `/new` | 在当前工作区开启全新会话 |
| `/exit` | 退出 CLI |

## 其他子命令

```bash
warness inspect ./sales.xlsx                    # 零模型本地查看 Excel/Word/PPT/ZIP 结构
warness ppt default ./workspace "汇报要求" a.pptx  # 单次命令行生成并跟踪 PPT 任务
warness resume <RUN_ID>                         # 命令行断点续跑指定任务
warness serve                                   # 启动后台 WebSocket JSON-RPC 2.0 守护进程
warness discover                                # 列出全部 RPC 方法与 JSON Schema
warness tool list                               # 查看统一工具注册表
```

---

## 目录结构

```text
├── docs/assets/          # README 展示截图
├── prompts/              # 通用系统提示词 (base-v2.md)
├── skills/               # 领域规范 Skill (coding-workflow / operating-review / presentation-authoring)
├── src/
│   ├── main.ts           # CLI 轻量入口
│   ├── cli/              # 交互终端、ASCII 横幅、首次配置引导、Claude 风格流式渲染与双模传输
│   ├── rpc/              # JSON-RPC 2.0 协议分发、WebSocket 客户端与领域处理器
│   ├── runtime/          # Pi Agent 调度、上下文预算投影、动态 toolPacks 路由与 Skill 加载
│   ├── store/            # SQLite WAL 存储 (Schema v7)、路径安全与内容寻址原子产物层
│   └── tools/            # 统一工具注册表 (core / coding / office)
├── workers/office/       # Python 办公 Sidecar (Excel / Word / PPT / 视觉图表 / 联网配图)
├── evals/                # 自动化评测框架与样例集
├── Dockerfile            # 开箱即用的容器镜像定义
└── docker-compose.yml    # 容器编排配置
```

## License

详见 [LICENSE](LICENSE)。
