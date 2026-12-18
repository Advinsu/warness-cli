// 工作区、会话、分支列表以及模型 Profile 配置（含内存级密钥托管）的 RPC 处理器。
import { randomUUID } from 'node:crypto';
import { realpathSync, statSync } from 'node:fs';
import { z } from 'zod';
import { mountsSchema } from '../../tools/workspace-mcp.ts';
import { profileParams } from '../../runtime/agent-runner.ts';
import {
  branchResult,
  empty,
  Fault,
  id,
  profileResult,
  sessionResult,
  workspaceResult,
  type RpcContext
} from '../types.ts';

export function registerWorkspaceAndModelHandlers(ctx: RpcContext) {
  const { db, atomic, secrets, add, required, workspace, session } = ctx;

  add('workspace.configureMcp', z.strictObject({ workspaceId: id, tools: mountsSchema }),
    z.strictObject({ count: z.number() }), p => {
      workspace(p.workspaceId);
      ctx.toolRegistry.configureMcp(p.workspaceId, p.tools);
      return { count: p.tools.length };
    });

  add('workspace.create', z.strictObject({ path: id }),
    workspaceResult.extend({ supportsSkillIntent: z.boolean().optional(), supportsTeam: z.boolean().optional() }), ({ path }) => {
    let canonical: string;
    try {
      // 使用 native realpath 统一规范化大小写与符号链接/Junction，保证同一目录不会重复建工作区
      canonical = realpathSync.native(path);
      if (!statSync(canonical).isDirectory()) throw Error();
    } catch {
      throw new Fault(-32010, 'DIRECTORY_REQUIRED');
    }
    db.prepare('INSERT INTO workspaces VALUES(?,?) ON CONFLICT(path) DO NOTHING').run(randomUUID(), canonical);
    const row = required('SELECT id, path FROM workspaces WHERE path=?', canonical);
    return process.env.WARNESS_PLATFORM_OFFICE === '1' ? { ...row, supportsSkillIntent: true, supportsTeam: true } : row;
  }, { errors: [{ code: -32010, message: 'DIRECTORY_REQUIRED' }] });

  add('workspace.list', empty, z.array(workspaceResult), () =>
    db.prepare('SELECT id, path FROM workspaces ORDER BY rowid').all()
  );

  add('workspace.get', z.strictObject({ workspaceId: id }), workspaceResult, p => workspace(p.workspaceId), {
    errors: [{ code: -32004, message: 'NOT_FOUND' }]
  });

  add('session.create', z.strictObject({ workspaceId: id, title: id.default('新会话') }), sessionResult, p => {
    workspace(p.workspaceId);
    const sessionId = randomUUID();
    const branchId = randomUUID();
    const now = Date.now();
    atomic(() => {
      db.prepare('INSERT INTO sessions(id,workspaceId,title,activeBranchId) VALUES(?,?,?,NULL)').run(sessionId, p.workspaceId, p.title);
      db.prepare('INSERT INTO branches(id,sessionId,parentBranchId,parentMessageId,headMessageId,title,archived,createdAt) VALUES(?,?,NULL,NULL,NULL,?,0,?)')
        .run(branchId, sessionId, 'main', now);
      db.prepare('UPDATE sessions SET activeBranchId=? WHERE id=?').run(branchId, sessionId);
    });
    return session(sessionId);
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('session.list', z.strictObject({ workspaceId: id }), z.array(sessionResult), p => {
    workspace(p.workspaceId);
    return db.prepare('SELECT id, workspaceId, title, activeBranchId FROM sessions WHERE workspaceId=? ORDER BY rowid').all(p.workspaceId);
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('session.get', z.strictObject({ sessionId: id }), sessionResult, p => session(p.sessionId), {
    errors: [{ code: -32004, message: 'NOT_FOUND' }]
  });

  add('branch.list', z.strictObject({ sessionId: id }), z.array(branchResult), p => {
    session(p.sessionId);
    return db.prepare('SELECT id, sessionId, parentBranchId, parentMessageId, headMessageId, title, archived, createdAt FROM branches WHERE sessionId=? ORDER BY createdAt')
      .all(p.sessionId)
      .map(r => ({ ...r, archived: Boolean(r.archived), createdAt: Number(r.createdAt) }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('model.configure', profileParams, profileResult, ({ apiKey, ...config }) => {
    if (config.maxTokens > config.contextWindow) throw new Fault(-32602, 'INVALID_TOKEN_LIMIT');
    // SQLite 仅持久化非敏感模型参数，apiKey 严格保留在进程内存 secrets Map 中不落盘
    db.prepare('INSERT INTO profiles VALUES(?,?) ON CONFLICT(id) DO UPDATE SET config=excluded.config')
      .run(config.id, JSON.stringify(config));
    secrets.set(config.id, apiKey);
    return { ...config, ready: true };
  }, { errors: [{ code: -32602, message: 'INVALID_TOKEN_LIMIT' }] });

  add('model.list', empty, z.array(profileResult), () =>
    db.prepare('SELECT id, config FROM profiles').all().map(row => ({
      ...JSON.parse(String(row.config)),
      ready: secrets.has(String(row.id))
    }))
  );

  add('model.remove', z.strictObject({ id }), z.strictObject({ removed: z.boolean() }), p => {
    const removed = db.prepare('DELETE FROM profiles WHERE id=?').run(p.id).changes;
    secrets.delete(p.id);
    return { removed: Boolean(removed) };
  });
}
