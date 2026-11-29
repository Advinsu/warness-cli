// 检查点、分支派生 (`session.fork`) 与两阶段回滚 (`rollback.preview` / `rollback.apply`) RPC 处理器。
import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import {
  anyObject,
  branchResult,
  checkpointResult,
  Fault,
  id,
  type RpcContext
} from '../types.ts';

export function registerRollbackHandlers(ctx: RpcContext) {
  const { db, atomic, artifacts, add, required, session, branch, ensureActiveBranch, getBranchMessages } = ctx;

  add('checkpoint.create', z.strictObject({ sessionId: id, label: z.string().trim().min(1).default('检查点') }), checkpointResult, p => {
    const activeBranch = ensureActiveBranch(p.sessionId);
    const checkpointId = randomUUID();
    const now = Date.now();
    db.prepare('INSERT INTO checkpoints(id,sessionId,branchId,headMessageId,label,createdAt) VALUES(?,?,?,?,?,?)')
      .run(checkpointId, p.sessionId, activeBranch.id, activeBranch.headMessageId, p.label, now);
    return {
      id: checkpointId,
      sessionId: p.sessionId,
      branchId: activeBranch.id,
      headMessageId: activeBranch.headMessageId,
      label: p.label,
      createdAt: now
    };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('checkpoint.list', z.strictObject({ sessionId: id }), z.array(checkpointResult), p => {
    session(p.sessionId);
    return db.prepare('SELECT id, sessionId, branchId, headMessageId, label, createdAt FROM checkpoints WHERE sessionId=? ORDER BY createdAt')
      .all(p.sessionId)
      .map(r => ({ ...r, createdAt: Number(r.createdAt) }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('session.fork', z.strictObject({
    sessionId: id,
    fromBranchId: id.optional(),
    fromMessageId: id.optional(),
    title: z.string().trim().min(1).default('派生分支'),
    activate: z.boolean().default(true)
  }), branchResult, p => {
    session(p.sessionId);
    if (p.activate && db.prepare("SELECT id FROM runs WHERE sessionId=? AND status='running'").get(p.sessionId)) {
      throw new Fault(-32013, 'SESSION_BUSY');
    }
    const sourceBranch = p.fromBranchId ? branch(p.fromBranchId) : ensureActiveBranch(p.sessionId);
    if (sourceBranch.sessionId !== p.sessionId) throw new Fault(-32004, 'NOT_FOUND');
    const sourceMsgs = getBranchMessages(sourceBranch.id);
    let targetSeq = sourceMsgs.length;
    if (p.fromMessageId) {
      const found = sourceMsgs.find(m => m.id === p.fromMessageId);
      if (!found) throw new Fault(-32004, 'NOT_FOUND');
      targetSeq = Number(found.seq);
    }
    const prefix = sourceMsgs.filter(m => Number(m.seq) <= targetSeq);
    const newHead = prefix.length ? prefix[prefix.length - 1].id : null;
    const newBranchId = randomUUID();
    const now = Date.now();
    atomic(() => {
      db.prepare('INSERT INTO branches(id,sessionId,parentBranchId,parentMessageId,headMessageId,title,archived,createdAt) VALUES(?,?,?,?,?,?,0,?)')
        .run(newBranchId, p.sessionId, sourceBranch.id, newHead, newHead, p.title, now);
      const ins = db.prepare('INSERT INTO branch_messages(branchId,seq,messageId) VALUES(?,?,?)');
      prefix.forEach((m, idx) => ins.run(newBranchId, idx + 1, m.id));
      if (p.activate) {
        db.prepare('UPDATE sessions SET activeBranchId=? WHERE id=?').run(newBranchId, p.sessionId);
      }
    });
    const created = branch(newBranchId);
    return { ...created, archived: Boolean(created.archived), createdAt: Number(created.createdAt) };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }, { code: -32013, message: 'SESSION_BUSY' }] });

  add('rollback.preview', z.strictObject({
    sessionId: id,
    checkpointId: id,
    scope: z.enum(['conversation', 'artifacts', 'all']).default('conversation')
  }), anyObject, p => {
    const s = session(p.sessionId);
    const activeBranch = ensureActiveBranch(p.sessionId);
    const cp = required('SELECT id, sessionId, branchId, headMessageId, label, createdAt FROM checkpoints WHERE id=?', p.checkpointId) as {
      id: string; sessionId: string; branchId: string; headMessageId: string | null; label: string; createdAt: number;
    };
    if (cp.sessionId !== p.sessionId) throw new Fault(-32004, 'NOT_FOUND');
    const msgs = getBranchMessages(activeBranch.id);
    let targetSeq = 0;
    if (cp.headMessageId) {
      const found = msgs.find(m => m.id === cp.headMessageId);
      if (!found) throw new Fault(-32015, 'BRANCH_HEAD_CONFLICT');
      targetSeq = Number(found.seq);
    }
    const affectedMessages = p.scope === 'artifacts'
      ? []
      : msgs.filter(m => Number(m.seq) > targetSeq).map(m => ({ id: m.id, runId: m.runId, role: m.role }));
    const artifactItems = p.scope === 'conversation'
      ? []
      : artifacts.previewArtifactRollback(s.workspaceId, Number(cp.createdAt));

    const planId = randomUUID();
    const now = Date.now();
    const planPayload = {
      scope: p.scope,
      checkpointId: cp.id,
      branchId: activeBranch.id,
      expectedHeadMessageId: activeBranch.headMessageId,
      targetHeadMessageId: p.scope === 'artifacts' ? activeBranch.headMessageId : cp.headMessageId,
      affectedMessages,
      artifacts: artifactItems,
      hasExternalEditConflict: artifactItems.some(i => i.externalEditDetected)
    };
    db.prepare(
      'INSERT INTO rollback_plans(id,sessionId,branchId,targetCheckpointId,expectedHeadMessageId,targetHeadMessageId,scope,planJson,status,resultJson,createdAt,appliedAt) VALUES(?,?,?,?,?,?,?,?,?,NULL,?,NULL)'
    ).run(planId, p.sessionId, activeBranch.id, cp.id, activeBranch.headMessageId, planPayload.targetHeadMessageId, p.scope, JSON.stringify(planPayload), 'previewed', now);
    return { planId, ...planPayload };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }, { code: -32015, message: 'BRANCH_HEAD_CONFLICT' }] });

  add('rollback.apply', z.strictObject({ planId: id }), anyObject, p => {
    const planRow = required('SELECT * FROM rollback_plans WHERE id=?', p.planId) as {
      id: string; sessionId: string; branchId: string; targetCheckpointId: string;
      expectedHeadMessageId: string | null; targetHeadMessageId: string | null;
      scope: 'conversation' | 'artifacts' | 'all'; planJson: string; status: string; resultJson: string | null;
    };
    // 幂等重放：已应用过的回滚计划直接返回初次执行结果
    if (planRow.status === 'applied' && planRow.resultJson) {
      return JSON.parse(planRow.resultJson);
    }
    if (db.prepare("SELECT id FROM runs WHERE sessionId=? AND status='running'").get(planRow.sessionId)) {
      throw new Fault(-32013, 'SESSION_BUSY');
    }
    const s = session(planRow.sessionId);
    const activeBranch = branch(planRow.branchId);
    if ((activeBranch.headMessageId ?? null) !== (planRow.expectedHeadMessageId ?? null)) {
      throw new Fault(-32015, 'BRANCH_HEAD_CONFLICT');
    }
    const plan = JSON.parse(planRow.planJson) as { artifacts: any[] };

    let artifactOutcome: { opId: string; applied: Array<{ relPath: string; action: string; status: string }> } | null = null;
    if (planRow.scope !== 'conversation' && plan.artifacts.length) {
      artifactOutcome = artifacts.applyArtifactRollback(s.workspaceId, plan.artifacts, planRow.targetCheckpointId, planRow.id);
    }

    let preservedBranchId: string | null = null;
    const now = Date.now();
    return atomic(() => {
      if (planRow.scope !== 'artifacts') {
        const msgs = getBranchMessages(activeBranch.id);
        let targetSeq = 0;
        if (planRow.targetHeadMessageId) {
          const found = msgs.find(m => m.id === planRow.targetHeadMessageId);
          if (!found) throw new Fault(-32015, 'BRANCH_HEAD_CONFLICT');
          targetSeq = Number(found.seq);
        }
        const suffix = msgs.filter(m => Number(m.seq) > targetSeq);
        if (suffix.length) {
          // 非破坏性回滚：把被截断的旧分支完整归档为只读保留分支，便于后续审计或再次派生
          preservedBranchId = randomUUID();
          db.prepare('INSERT INTO branches(id,sessionId,parentBranchId,parentMessageId,headMessageId,title,archived,createdAt) VALUES(?,?,?,?,?,?,1,?)')
            .run(preservedBranchId, planRow.sessionId, activeBranch.id, planRow.targetHeadMessageId, activeBranch.headMessageId, '回滚保留分支', now);
          const ins = db.prepare('INSERT INTO branch_messages(branchId,seq,messageId) VALUES(?,?,?)');
          msgs.forEach((m, idx) => ins.run(preservedBranchId, idx + 1, m.id));
          db.prepare('DELETE FROM branch_messages WHERE branchId=? AND seq>?').run(activeBranch.id, targetSeq);
        }
        db.prepare('UPDATE branches SET headMessageId=? WHERE id=?').run(planRow.targetHeadMessageId, activeBranch.id);
      }

      const out = {
        planId: planRow.id,
        status: 'applied',
        scope: planRow.scope,
        branchId: activeBranch.id,
        headMessageId: planRow.scope === 'artifacts' ? activeBranch.headMessageId : planRow.targetHeadMessageId,
        preservedBranchId,
        artifacts: artifactOutcome
      };
      db.prepare("UPDATE rollback_plans SET status='applied', resultJson=?, appliedAt=? WHERE id=?")
        .run(JSON.stringify(out), now, planRow.id);
      return out;
    });
  }, {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32013, message: 'SESSION_BUSY' },
      { code: -32015, message: 'BRANCH_HEAD_CONFLICT' },
      { code: -32022, message: 'EXTERNAL_EDIT_CONFLICT' }
    ]
  });
}
