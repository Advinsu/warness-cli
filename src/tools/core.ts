// Core 基础工具包：用户澄清 (`run.ask_user`)、历史项分页重读、任务账本 (`task.plan`)、只读调研子代理及 `office.enable` 热解锁。
import { z } from 'zod';
import { registerContainerFileTools } from './container-files.ts';
import { readSessionPlan, type PlanItem } from '../runtime/policy.ts';
import { ToolError, type ToolContext, type ToolDeps } from './types.ts';

const planItemSchema = z.strictObject({
  id: z.string().trim().min(1).max(40),
  title: z.string().trim().min(1).max(240),
  status: z.enum(['pending', 'in_progress', 'done', 'blocked']).default('pending'),
  note: z.string().max(400).optional()
});

function resolveSessionId(db: ToolDeps['db'], ctx: ToolContext): string {
  if (ctx.sessionId) return ctx.sessionId;
  if (ctx.runId) {
    const row = db.prepare('SELECT sessionId FROM runs WHERE id=?').get(ctx.runId) as { sessionId: string } | undefined;
    if (row?.sessionId) return row.sessionId;
  }
  throw new ToolError(-32004, 'SESSION_REQUIRED');
}

function summarizePlan(items: PlanItem[]) {
  return {
    total: items.length,
    done: items.filter(i => i.status === 'done').length,
    inProgress: items.filter(i => i.status === 'in_progress').length,
    pending: items.filter(i => i.status === 'pending').length,
    blocked: items.filter(i => i.status === 'blocked').length
  };
}

export function registerCoreTools(deps: ToolDeps) {
  const { db, register } = deps;
  registerContainerFileTools(deps);
  if (process.env.WARNESS_PLATFORM_OFFICE === '1') register({
    name: 'workspace.publish',
    pack: 'core',
    description: '正式交付文件时调用。使用 container.write 或 shell.exec 将最终文件写入绝对路径 /workspace/outputs/ 下，再用此工具发布。fs.write 的相对路径基于 /workspace/work，收到成功回执后在回复中用 Markdown 下载链接引用 downloadUrl。临时文件无需发布。',
    paramsSchema: z.strictObject({
      path: z.string().regex(/^(?:\/workspace\/)?outputs\/.+/).describe('outputs/ 下已存在的最终文件'),
      artifactName: z.string().trim().min(1).max(160).optional()
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      if (!ctx.publish) throw new ToolError(-32004, 'ACTIVE_RUN_REQUIRED');
      return ctx.publish(p.path.replace(/^\/workspace\//, ''), p.artifactName);
    }
  });
  register({
    name: 'run.ask_user',
    pack: 'core',
    description: '当存在会影响最终交付结论的歧义时，向用户提出具体澄清问题并等待回复',
    paramsSchema: z.strictObject({
      question: z.string().trim().min(1),
      options: z.array(z.string().trim().min(1)).optional()
    }),
    resultSchema: z.strictObject({ answer: z.string() }),
    async execute(p, ctx) {
      if (!ctx.askUser) throw new ToolError(-32031, 'CLARIFICATION_UNSUPPORTED');
      const answer = await ctx.askUser(p.question, p.options);
      return { answer };
    }
  });

  register({
    name: 'context.read_item',
    pack: 'core',
    description: 'Read a page of a saved work item from this run or its visible branch history.',
    paramsSchema: z.strictObject({
      itemId: z.number().int().positive(),
      offset: z.number().int().nonnegative().default(0)
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      if (!ctx.runId) throw new ToolError(-32004, 'RUN_REQUIRED');
      // 权限边界：仅允许读取当前 run 自身或所属分支可见历史上的 run_items，防止跨会话越权访问
      const row = db.prepare(`SELECT i.id,i.payload
        FROM run_items i JOIN runs active ON active.id=?
        WHERE i.id=? AND (i.runId=active.id OR EXISTS(
          SELECT 1 FROM branch_messages bm JOIN messages m ON m.id=bm.messageId
          WHERE bm.branchId=active.baseBranchId AND m.runId=i.runId AND m.role='assistant'))`).get(ctx.runId, p.itemId);
      if (!row) throw new ToolError(-32004, 'NOT_FOUND');
      // 剥离大体积 base64 图像数据，引导模型按需重新调用预览工具，防止再次撑爆上下文
      const payload = JSON.stringify(JSON.parse(String(row.payload)), (_key, value) =>
        value?.type === 'image' && typeof value.data === 'string'
          ? { type: 'image', mimeType: value.mimeType, reopenWith: 'Use the original image or slide preview tool with the source identified in details.' }
          : value
      );
      return { id: row.id, size: payload.length, text: payload.slice(p.offset, p.offset + 8192) };
    }
  });

  register({
    name: 'task.plan',
    pack: 'core',
    description: '管理跨轮次、跨上下文压缩持久化的任务里程碑账本（Todo Plan）。复杂编程重构或多步办公交付应先用 set 建立步骤，每完成一步用 update 更新状态，防止长任务遗漏步骤或提前结束。',
    paramsSchema: z.strictObject({
      action: z.enum(['get', 'set', 'update']).default('get'),
      items: z.array(planItemSchema).max(24).optional().describe('Required for set (replaces full list) or update (merges matching item ids and appends new ids).')
    }),
    resultSchema: z.strictObject({
      sessionId: z.string(),
      updatedAt: z.number().int().nullable(),
      summary: z.strictObject({
        total: z.number().int(),
        done: z.number().int(),
        inProgress: z.number().int(),
        pending: z.number().int(),
        blocked: z.number().int()
      }),
      items: z.array(planItemSchema)
    }),
    async execute(p, ctx) {
      const sessionId = resolveSessionId(db, ctx);
      const current = readSessionPlan(db, sessionId);
      if (p.action === 'get') {
        return { sessionId, updatedAt: current.updatedAt, summary: summarizePlan(current.items), items: current.items };
      }
      if (!p.items || p.items.length === 0) {
        throw new ToolError(-32602, 'PLAN_ITEMS_REQUIRED');
      }
      let nextItems: PlanItem[];
      if (p.action === 'set') {
        nextItems = p.items;
      } else {
        const map = new Map(current.items.map(it => [it.id, it]));
        for (const patch of p.items) {
          const prev = map.get(patch.id);
          map.set(patch.id, prev ? { ...prev, ...patch } : patch);
        }
        nextItems = Array.from(map.values());
      }
      const now = Date.now();
      db.prepare(
        'INSERT INTO task_plans(sessionId, itemsJson, updatedAt) VALUES(?,?,?) ON CONFLICT(sessionId) DO UPDATE SET itemsJson=excluded.itemsJson, updatedAt=excluded.updatedAt'
      ).run(sessionId, JSON.stringify(nextItems), now);
      return { sessionId, updatedAt: now, summary: summarizePlan(nextItems), items: nextItems };
    }
  });

  register({
    name: 'task.explore',
    pack: 'core',
    description: '启动隔离上下文的只读子代理（Sub-Agent）并发调研大量源码目录、长文档或多张数据表，返回带文件路径/行号/单元格锚点的精炼结论，避免大量原始文件内容撑爆主对话上下文窗口。',
    paramsSchema: z.strictObject({
      goal: z.string().trim().min(4).max(1200).describe('Clear research question and specific facts/anchors to bring back.'),
      paths: z.array( z.string().trim().min(1) ).max(12).default([]).describe('Optional candidate directories or files to inspect first.')
    }),
    resultSchema: z.strictObject({ findings: z.string() }),
    async execute(p, ctx) {
      if (!ctx.runExploreSubAgent) {
        throw new ToolError(-32031, 'SUBAGENT_EXPLORE_UNAVAILABLE');
      }
      const findings = await ctx.runExploreSubAgent(p.goal, p.paths);
      return { findings };
    }
  });

  register({
    name: 'office.enable',
    pack: 'core',
    description: '当会话以精简编程模式启动，但中途发现需要读取或生成 Excel(.xlsx)、Word(.docx)、PPT(.pptx) 或商务图表时，调用此工具动态挂载全套 office.* 工具包。',
    paramsSchema: z.strictObject({
      reason: z.string().max(200).optional()
    }),
    resultSchema: z.strictObject({
      enabled: z.boolean(),
      unlockedTools: z.array(z.string())
    }),
    async execute(_p, ctx) {
      if (!ctx.enableToolPack) {
        return { enabled: false, unlockedTools: [] };
      }
      const unlockedTools = ctx.enableToolPack('office');
      return { enabled: true, unlockedTools };
    }
  });
}
