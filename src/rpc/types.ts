// JSON-RPC 协议类型、Zod 参数/结果 Schema、错误码目录以及数据库通用查询辅助。
import { randomUUID } from 'node:crypto';
import type { DatabaseSync } from 'node:sqlite';
import { z } from 'zod';
import type { Profile } from '../runtime/agent-runner.ts';
import type { StoreHandle } from '../store/db.ts';
import type { ArtifactManager } from '../store/organize.ts';
import type { OfficeWorkerClient } from '../tools/office/worker-client.ts';
import type { ToolRegistry } from '../tools/registry.ts';

export class Fault extends Error {
  code: number;
  data?: unknown;
  constructor(code: number, message: string, data?: unknown) {
    super(message);
    this.code = code;
    this.data = data;
  }
}

export interface ConnectionContext {
  notify: (method: string, params: unknown) => boolean;
  onClose: (cleanup: () => void) => () => void;
}

export const EVENT_NOTIFICATION_METHOD = 'events.notification';

export const id = z.string().trim().min(1);
export const empty = z.strictObject({});
export const runParams = z.strictObject({ runId: id });
export const paging = {
  afterCursor: z.number().int().nonnegative().default(0),
  limit: z.number().int().min(1).max(500).default(100)
};

export const workspaceResult = z.strictObject({ id, path: z.string() });
export const sessionResult = z.strictObject({ id, workspaceId: id, title: z.string(), activeBranchId: z.string().nullable() });
export const branchResult = z.strictObject({
  id,
  sessionId: id,
  parentBranchId: z.string().nullable(),
  parentMessageId: z.string().nullable(),
  headMessageId: z.string().nullable(),
  title: z.string(),
  archived: z.boolean(),
  createdAt: z.number().int()
});
export const checkpointResult = z.strictObject({
  id,
  sessionId: id,
  branchId: id,
  headMessageId: z.string().nullable(),
  label: z.string(),
  createdAt: z.number().int()
});
export const runStatus = z.enum(['running', 'completed', 'cancelled', 'failed', 'interrupted']);
export const runResult = z.strictObject({
  id,
  sessionId: id,
  requestId: id,
  profileId: id,
  status: runStatus,
  baseBranchId: z.string().nullable().optional(),
  baseHeadMessageId: z.string().nullable().optional()
});
export const runListItem = z.strictObject({
  cursor: z.number().int().positive(),
  id,
  sessionId: id,
  requestId: id,
  profileId: id,
  status: runStatus
});
export const profileResult = z.strictObject({
  supportsImages: z.boolean().optional(),
  id,
  protocol: z.literal('openai-completions'),
  baseUrl: z.string(),
  modelId: z.string(),
  contextWindow: z.number().int().positive(),
  maxTokens: z.number().int().nonnegative(),
  ready: z.boolean()
});
export const messageItem = z.strictObject({
  cursor: z.number().int().positive(),
  id,
  runId: id,
  role: z.enum(['user', 'assistant']),
  content: z.string()
});
export const eventKind = z.enum([
  'run.started',
  'run.resumed',
  'run.configuration',
  'context.budget',
  'thinking.delta',
  'thinking.done',
  'text.delta',
  'tool.started',
  'tool.completed',
  'team.member.started',
  'team.member.completed',
  'team.member.failed',
  'team.member.cancelled',
  'team.message.queued',
  'workspace.publish_requested',
  'workspace.publish_resolved',
  'run.clarification_required',
  'run.clarification_received',
  'run.completed',
  'run.cancelled',
  'run.failed',
  'run.interrupted'
]);
export const eventItem = z.strictObject({
  cursor: z.number().int().positive(),
  runId: id,
  kind: eventKind,
  data: z.record(z.string(), z.unknown())
});
export const eventNotificationParams = z.strictObject({
  runId: id,
  subscriptionId: id,
  cursor: z.number().int().positive(),
  kind: eventKind,
  data: z.record(z.string(), z.unknown())
});
export const anyObject = z.record(z.string(), z.unknown());

export const errorCatalog = [
  { code: -32700, message: 'PARSE_ERROR' },
  { code: -32600, message: 'INVALID_REQUEST' },
  { code: -32601, message: 'METHOD_NOT_FOUND' },
  { code: -32602, message: 'INVALID_PARAMS' },
  { code: -32602, message: 'INVALID_TOKEN_LIMIT' },
  { code: -32603, message: 'INTERNAL_ERROR' },
  { code: -32004, message: 'NOT_FOUND' },
  { code: -32010, message: 'DIRECTORY_REQUIRED' },
  { code: -32011, message: 'REQUEST_ID_CONFLICT' },
  { code: -32012, message: 'MODEL_NOT_CONFIGURED' },
  { code: -32013, message: 'SESSION_BUSY' },
  { code: -32014, message: 'SUBSCRIPTION_UNSUPPORTED' },
  { code: -32015, message: 'BRANCH_HEAD_CONFLICT' },
  { code: -32016, message: 'COMPACTION_FAILED' },
  { code: -32017, message: 'INVALID_RUN_STATE' },
  { code: -32020, message: 'PATH_OUTSIDE_WORKSPACE' },
  { code: -32021, message: 'ARTIFACT_HASH_CONFLICT' },
  { code: -32022, message: 'EXTERNAL_EDIT_CONFLICT' },
  { code: -32023, message: 'TARGET_ALREADY_EXISTS' },
  { code: -32030, message: 'WORKSPACE_REQUIRED' },
  { code: -32031, message: 'CLARIFICATION_UNSUPPORTED' },
  { code: -32032, message: 'EDIT_TARGET_NOT_FOUND' },
  { code: -32033, message: 'SHELL_EXEC_FAILED' },
  { code: -32050, message: 'OFFICE_WORKER_ERROR' }
] as const;

export function extractMessageText(content: unknown): string {
  if (typeof content === 'string') return content;
  if (Array.isArray(content)) {
    return content
      .map(part => (part && typeof part === 'object' && (part as { type?: unknown }).type === 'text' && typeof (part as { text?: unknown }).text === 'string')
        ? (part as { text: string }).text
        : '')
      .join('');
  }
  return '';
}

export interface MethodDef {
  schema: z.ZodType;
  resultSchema: z.ZodType;
  errors: readonly { code: number; message: string }[];
  notification?: { method: string; params: z.ZodType };
  invoke: (params: unknown, conn?: ConnectionContext) => unknown;
}

export type AddMethodFn = <S extends z.ZodType>(
  name: string,
  schema: S,
  resultSchema: z.ZodType,
  handler: (params: z.output<S>, conn?: ConnectionContext) => unknown,
  meta?: { errors?: readonly { code: number; message: string }[]; notification?: { method: string; params: z.ZodType } }
) => void;

export interface RpcContext {
  db: DatabaseSync;
  atomic: StoreHandle['atomic'];
  event: StoreHandle['event'];
  onEvent: StoreHandle['onEvent'];
  schemaVersion: StoreHandle['schemaVersion'];
  artifacts: ArtifactManager;
  officeWorker: OfficeWorkerClient;
  toolRegistry: ToolRegistry;
  secrets: Map<string, string>;
  running: Map<string, AbortController>;
  pendingClarifications: Map<string, { resolve: (answer: string) => void; reject: (error: Error) => void }>;
  subscriptions: Map<string, { conn: ConnectionContext; cleanup: () => void }>;
  add: AddMethodFn;
  required: (sql: string, value: string) => Record<string, unknown>;
  workspace: (id: string) => { id: string; path: string };
  session: (id: string) => { id: string; workspaceId: string; title: string; activeBranchId: string | null };
  branch: (id: string) => {
    id: string; sessionId: string; parentBranchId: string | null; parentMessageId: string | null;
    headMessageId: string | null; title: string; archived: number; createdAt: number;
  };
  run: (id: string) => {
    id: string; sessionId: string; requestId: string; profileId: string;
    status: string; baseBranchId: string | null; baseHeadMessageId: string | null; configJson: string | null;
  };
  getProfileAndKey: (profileId: string) => { profile: Profile; key: string };
  ensureActiveBranch: (sessionId: string) => ReturnType<RpcContext['branch']>;
  getBranchMessages: (branchId: string) => Array<{ seq: number; cursor: number; id: string; runId: string; role: string; content: string }>;
  workHistory: (runId: string) => string[];
  buildContextHistory: (branchId: string) => {
    transcript: string;
    totalMessages: number;
    uncoveredMessages: Array<{ seq: number; cursor: number; id: string; runId: string; role: string; content: string }>;
    activeCompaction: {
      id: string; sessionId: string; branchId: string; headMessageId: string | null;
      coveredFromMessageId: string | null; coveredToMessageId: string | null; coveredCount: number;
      profileId: string; summary: string; sources: string[]; confirmedRules: string[]; createdAt: number;
    } | null;
  };
}

export function createLookupHelpers(db: DatabaseSync, atomic: StoreHandle['atomic'], secrets: Map<string, string>) {
  function required(sql: string, value: string) {
    const row = db.prepare(sql).get(value) as Record<string, unknown> | undefined;
    if (!row) throw new Fault(-32004, 'NOT_FOUND');
    return row;
  }
  const workspace = (v: string) => required('SELECT id, path FROM workspaces WHERE id=?', v) as { id: string; path: string };
  const session = (v: string) => required('SELECT id, workspaceId, title, activeBranchId FROM sessions WHERE id=?', v) as {
    id: string; workspaceId: string; title: string; activeBranchId: string | null;
  };
  const branch = (v: string) => required(
    'SELECT id, sessionId, parentBranchId, parentMessageId, headMessageId, title, archived, createdAt FROM branches WHERE id=?', v
  ) as {
    id: string; sessionId: string; parentBranchId: string | null; parentMessageId: string | null;
    headMessageId: string | null; title: string; archived: number; createdAt: number;
  };
  const run = (v: string) => required(
    'SELECT id, sessionId, requestId, profileId, status, baseBranchId, baseHeadMessageId, configJson FROM runs WHERE id=?', v
  ) as {
    id: string; sessionId: string; requestId: string; profileId: string;
    status: string; baseBranchId: string | null; baseHeadMessageId: string | null; configJson: string | null;
  };
  function getProfileAndKey(profileId: string): { profile: Profile; key: string } {
    const row = db.prepare('SELECT config FROM profiles WHERE id=?').get(profileId);
    const key = secrets.get(profileId);
    if (!row || !key) throw new Fault(-32012, 'MODEL_NOT_CONFIGURED');
    return { profile: JSON.parse(String(row.config)) as Profile, key };
  }
  function ensureActiveBranch(sessionId: string) {
    const s = session(sessionId);
    if (s.activeBranchId) return branch(s.activeBranchId);
    const branchId = randomUUID();
    const now = Date.now();
    atomic(() => {
      db.prepare('INSERT INTO branches(id,sessionId,parentBranchId,parentMessageId,headMessageId,title,archived,createdAt) VALUES(?,?,NULL,NULL,NULL,?,0,?)')
        .run(branchId, sessionId, 'main', now);
      db.prepare('UPDATE sessions SET activeBranchId=? WHERE id=?').run(branchId, sessionId);
    });
    return branch(branchId);
  }
  function getBranchMessages(branchId: string) {
    return db.prepare(`
      SELECT bm.seq, m.rowid AS cursor, m.id, m.runId, m.role, m.content
      FROM branch_messages bm JOIN messages m ON m.id = bm.messageId
      WHERE bm.branchId = ? ORDER BY bm.seq
    `).all(branchId) as Array<{ seq: number; cursor: number; id: string; runId: string; role: string; content: string }>;
  }
  // 将历史 run_items 投影为供下轮对话引用的轻量工具轨迹：
  // 跳过纯文本 assistant 消息（已落在 messages 表），并将超 8KB 或含图的 toolResult 折叠为 context.read_item 指针。
  function workHistory(runId: string) {
    const rows = db.prepare('SELECT id,payload FROM run_items WHERE runId=? ORDER BY id').all(runId);
    const projected: string[] = [];
    for (const row of rows) {
      const raw = String(row.payload);
      const msg = JSON.parse(raw);
      if (msg.role === 'assistant' && !msg.content.some((part: any) => part.type === 'toolCall')) continue;
      if (msg.role === 'toolResult') {
        delete msg.details;
        if (raw.length > 8192 || msg.content.some((part: any) => part.type === 'image')) {
          msg.content = [{
            type: 'text',
            text: JSON.stringify({
              runId, itemId: row.id,
              preview: msg.content.find((part: any) => part.type === 'text')?.text?.slice(0, 1024),
              readWith: 'context.read_item'
            })
          }];
        }
      }
      projected.push(JSON.stringify(msg));
    }
    return projected;
  }
  // 拼装分支上下文：若存在落在当前分支上的最新压缩摘要，则只注入该摘要及之后的未覆盖消息，避免重放全量历史。
  function buildContextHistory(branchId: string) {
    const msgs = getBranchMessages(branchId);
    const compactions = db.prepare('SELECT * FROM compactions WHERE branchId=? ORDER BY createdAt DESC').all(branchId) as Array<any>;
    const seqByMsg = new Map(msgs.map(m => [m.id, Number(m.seq)]));
    let activeComp: { compaction: any; coveredSeq: number } | null = null;
    for (const c of compactions) {
      if (!c.coveredToMessageId) continue;
      const coveredSeq = seqByMsg.get(String(c.coveredToMessageId));
      if (coveredSeq !== undefined) {
        activeComp = {
          compaction: {
            id: String(c.id), sessionId: String(c.sessionId), branchId: String(c.branchId),
            headMessageId: c.headMessageId ? String(c.headMessageId) : null,
            coveredFromMessageId: c.coveredFromMessageId ? String(c.coveredFromMessageId) : null,
            coveredToMessageId: String(c.coveredToMessageId),
            coveredCount: Number(c.coveredCount), profileId: String(c.profileId), summary: String(c.summary),
            sources: JSON.parse(String(c.sources)) as string[],
            confirmedRules: JSON.parse(String(c.confirmedRules)) as string[],
            createdAt: Number(c.createdAt)
          },
          coveredSeq
        };
        break;
      }
    }
    const uncovered = activeComp ? msgs.filter(m => Number(m.seq) > activeComp!.coveredSeq) : msgs;
    const historyEntries: string[] = [];
    if (activeComp) {
      const comp = activeComp.compaction;
      const summaryBlock = [
        '【历史上下文摘要】', comp.summary,
        comp.confirmedRules.length ? `已确认业务口径：${comp.confirmedRules.join('；')}` : '',
        comp.sources.length ? `来源：${comp.sources.join('、')}` : ''
      ].filter(Boolean).join('\n');
      historyEntries.push(JSON.stringify({ role: 'user', content: summaryBlock, timestamp: comp.createdAt }));
    }
    for (const m of uncovered) {
      if (m.role === 'assistant') historyEntries.push(...workHistory(m.runId));
      historyEntries.push(m.content);
    }
    return {
      transcript: '[' + historyEntries.join(',') + ']',
      totalMessages: msgs.length,
      uncoveredMessages: uncovered,
      activeCompaction: activeComp?.compaction ?? null
    };
  }
  return { required, workspace, session, branch, run, getProfileAndKey, ensureActiveBranch, getBranchMessages, workHistory, buildContextHistory };
}
