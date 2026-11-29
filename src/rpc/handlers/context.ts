// 上下文体检 (`context.inspect`)、任务账本查询 (`plan.get`) 与历史摘要压缩 (`context.compact`) RPC 处理器。
import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import { summarizeText } from '../../runtime/agent-runner.ts';
import { readSessionPlan } from '../../runtime/policy.ts';
import { anyObject, extractMessageText, Fault, id, type RpcContext } from '../types.ts';

export function registerContextHandlers(ctx: RpcContext) {
  const { db, atomic, add, session, branch, getProfileAndKey, ensureActiveBranch, workHistory, buildContextHistory } = ctx;

  add('context.inspect', z.strictObject({ sessionId: id, branchId: id.optional() }), anyObject, p => {
    session(p.sessionId);
    const targetBranch = p.branchId ? branch(p.branchId) : ensureActiveBranch(p.sessionId);
    if (targetBranch.sessionId !== p.sessionId) throw new Fault(-32004, 'NOT_FOUND');
    const built = buildContextHistory(targetBranch.id);
    const plan = readSessionPlan(db, p.sessionId);
    return {
      sessionId: p.sessionId,
      branchId: targetBranch.id,
      headMessageId: targetBranch.headMessageId,
      totalMessages: built.totalMessages,
      uncoveredMessageCount: built.uncoveredMessages.length,
      estimatedTokens: Math.ceil(built.transcript.length / 3),
      activeCompaction: built.activeCompaction,
      taskPlan: plan.items
    };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('plan.get', z.strictObject({ sessionId: id }), anyObject, p => {
    session(p.sessionId);
    const plan = readSessionPlan(db, p.sessionId);
    return {
      sessionId: p.sessionId,
      updatedAt: plan.updatedAt,
      items: plan.items
    };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('context.compact', z.strictObject({
    sessionId: id,
    branchId: id.optional(),
    profileId: id,
    sources: z.array(z.string()).default([]),
    confirmedRules: z.array(z.string()).default([]),
    instructions: z.string().optional()
  }), anyObject, async p => {
    session(p.sessionId);
    if (db.prepare("SELECT id FROM runs WHERE sessionId=? AND status='running'").get(p.sessionId)) {
      throw new Fault(-32013, 'SESSION_BUSY');
    }
    const { profile, key } = getProfileAndKey(p.profileId);

    const targetBranch = p.branchId ? branch(p.branchId) : ensureActiveBranch(p.sessionId);
    if (targetBranch.sessionId !== p.sessionId) throw new Fault(-32004, 'NOT_FOUND');
    const expectedHead = targetBranch.headMessageId;
    const built = buildContextHistory(targetBranch.id);
    if (!built.uncoveredMessages.length) {
      return { compacted: false, reason: 'NO_UNCOVERED_MESSAGES', activeCompaction: built.activeCompaction };
    }

    const lines: string[] = [];
    if (built.activeCompaction) lines.push(`[已有摘要] ${built.activeCompaction.summary}`);
    for (const m of built.uncoveredMessages) {
      if (m.role === 'assistant') lines.push(...workHistory(m.runId));
      lines.push(`[${m.role}#${m.id}] ${extractMessageText(JSON.parse(m.content).content)}`);
    }

    const controller = new AbortController();
    let summary: string;
    try {
      summary = await summarizeText(profile, key, lines.join('\n'), p.instructions, controller.signal);
      if (!summary) throw new Error('EMPTY_SUMMARY');
    } catch {
      throw new Fault(-32016, 'COMPACTION_FAILED');
    }

    const mergedSources = Array.from(new Set([...(built.activeCompaction?.sources ?? []), ...p.sources]));
    const mergedRules = Array.from(new Set([...(built.activeCompaction?.confirmedRules ?? []), ...p.confirmedRules]));
    const coveredFrom = built.activeCompaction?.coveredFromMessageId ?? built.uncoveredMessages[0].id;
    const coveredTo = built.uncoveredMessages[built.uncoveredMessages.length - 1].id;
    const coveredCount = (built.activeCompaction?.coveredCount ?? 0) + built.uncoveredMessages.length;
    const compactionId = randomUUID();
    const now = Date.now();

    return atomic(() => {
      // 摘要生成期间不持有数据库锁，落库前做乐观锁校验，防止分支已推进导致覆盖范围错位
      const current = branch(targetBranch.id);
      if ((current.headMessageId ?? null) !== (expectedHead ?? null)) {
        throw new Fault(-32015, 'BRANCH_HEAD_CONFLICT');
      }
      db.prepare(
        'INSERT INTO compactions(id,sessionId,branchId,headMessageId,coveredFromMessageId,coveredToMessageId,coveredCount,profileId,summary,sources,confirmedRules,createdAt) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)'
      ).run(compactionId, p.sessionId, targetBranch.id, expectedHead, coveredFrom, coveredTo, coveredCount, p.profileId, summary, JSON.stringify(mergedSources), JSON.stringify(mergedRules), now);
      return {
        compacted: true,
        id: compactionId,
        sessionId: p.sessionId,
        branchId: targetBranch.id,
        headMessageId: expectedHead,
        coveredFromMessageId: coveredFrom,
        coveredToMessageId: coveredTo,
        coveredCount,
        summary,
        sources: mergedSources,
        confirmedRules: mergedRules,
        createdAt: now
      };
    });
  }, {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32012, message: 'MODEL_NOT_CONFIGURED' },
      { code: -32013, message: 'SESSION_BUSY' },
      { code: -32015, message: 'BRANCH_HEAD_CONFLICT' },
      { code: -32016, message: 'COMPACTION_FAILED' }
    ]
  });
}
