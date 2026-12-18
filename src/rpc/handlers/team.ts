import { z } from 'zod';
import { setTimeout as sleep } from 'node:timers/promises';
import { Fault, extractMessageText, id, type RpcContext } from '../types.ts';
import { mountsSchema } from '../../tools/workspace-mcp.ts';

const memberSchema = z.strictObject({
  agentId: z.string().regex(/^[1-9][0-9]*$/), name: id, sessionId: id, profileId: id,
  instructions: z.string(), skills: z.array(id), writable: z.boolean()
});
type Member = z.infer<typeof memberSchema>;
type Dispatch = (member: Member, task: string, requestId: string, parent: string) => string;
type Child = { agentId: string; name: string; runId: string; task: string };
const assignment = z.strictObject({ agentId: id, task: id.max(16000) });

export function createTeamRuntime(ctx: RpcContext, dispatch: Dispatch) {
  const { add, db, running, event, session, toolRegistry } = ctx;
  const rosters = new Map<string, Member[]>();
  const groups = new Map<string, Child[]>();
  const parents = new Map<string, string>();
  const mail = new Map<string, string[]>();

  add('session.configureMcp', z.strictObject({ sessionId: id, tools: mountsSchema }),
    z.strictObject({ count: z.number() }), p => {
      const s = session(p.sessionId);
      if (!s.title.startsWith('team:')) throw new Fault(-32602, 'MEMBER_SESSION_REQUIRED');
      toolRegistry.configureMcp('session:' + s.id, p.tools);
      return { count: p.tools.length };
    });
  add('team.configure', z.strictObject({ sessionId: id, members: z.array(memberSchema).max(8) }),
    z.strictObject({ count: z.number() }), p => {
      const leader = session(p.sessionId);
      const seen = new Set<string>();
      for (const m of p.members) {
        const child = session(m.sessionId);
        if (child.id === leader.id || child.workspaceId !== leader.workspaceId ||
            child.title !== 'team:' + leader.id + ':' + m.agentId || seen.has(m.agentId)) {
          throw new Fault(-32602, 'INVALID_TEAM');
        }
        seen.add(m.agentId);
        ctx.getProfileAndKey(m.profileId);
      }
      rosters.set(leader.id, p.members);
      return { count: seen.size };
    });

  function status(child: Child) {
    const state = ctx.run(child.runId).status;
    const row = state === 'completed' ? db.prepare("SELECT content FROM messages WHERE runId=? AND role='assistant' LIMIT 1")
      .get(child.runId) : undefined;
    return { ...child, status: state, result: row ? extractMessageText(JSON.parse(String(row.content)).content).slice(0, 8000) : '' };
  }

  function find(parent: string, runId: string) {
    const child = groups.get(parent)?.find(c => c.runId === runId);
    if (!child) throw new Fault(-32004, 'MEMBER_TASK_NOT_FOUND');
    return child;
  }

  function cancel(parent: string, runId: string) {
    const controller = running.get(find(parent, runId).runId);
    controller?.abort();
    return { requested: !!controller };
  }
  function send(parent: string, runId: string, text: string) {
    find(parent, runId);
    const inbox = mail.get(runId);
    if (!inbox || !running.has(runId) || inbox.length >= 16) throw new Fault(-32017, 'MEMBER_NOT_AVAILABLE');
    inbox.push(text);
    event(parent, 'team.message.queued', { runId });
    return { queued: true };
  }

  add('team.members', z.strictObject({ parent: id }), z.array(z.any()), p => (groups.get(p.parent) ?? []).map(status));
  add('team.cancel', z.strictObject({ parent: id, runId: id }), z.object({ requested: z.boolean() }),
    p => cancel(p.parent, p.runId));
  add('team.message', z.strictObject({ parent: id, runId: id, text: id.max(4000) }), z.object({ queued: z.boolean() }),
    p => send(p.parent, p.runId, p.text));

  function tool<S extends z.ZodType>(name: string, description: string, schema: S,
      fn: (p: z.output<S>, callId: string) => unknown) {
    return { name: 'team__' + name, label: 'team.' + name, description,
      parameters: z.toJSONSchema(schema, { io: 'input' }),
      async execute(callId: string, raw: unknown) {
        const result = await fn(schema.parse(raw), callId);
        return { content: [{ type: 'text' as const, text: JSON.stringify(result) }], details: {} };
      } };
  }

  function inbox(runId: string) {
    return tool('inbox', '读取上级补充要求。开始工作、调用工具后及交付前检查。', z.strictObject({}),
      () => mail.get(runId)?.splice(0) ?? []);
  }

  function tools(sessionId: string, parent: string, signal: AbortSignal) {
    const roster = rosters.get(sessionId);
    if (!roster) throw new Fault(-32017, 'TEAM_CONFIGURATION_REQUIRED');
    const children: Child[] = [];
    groups.set(parent, children);
    const abort = () => children.forEach(c => running.get(c.runId)?.abort());
    signal.addEventListener('abort', abort, { once: true });
    function spawn(tasks: z.infer<typeof assignment>[], callId: string) {
      signal.throwIfAborted();
      if (!running.has(parent) || children.filter(c => running.has(c.runId)).length + tasks.length > 4)
        throw new Fault(-32017, 'TEAM_BUSY');
      const selected = tasks.map(t => roster.find(m => m.agentId === t.agentId));
      if (new Set(selected).size !== tasks.length || selected.some(m => !m ||
          children.some(c => c.agentId === m.agentId && running.has(c.runId)))) throw new Fault(-32602, 'INVALID_OR_BUSY_MEMBER');
      const started: Child[] = [];
      try {
        for (const [i, task] of tasks.entries()) {
          const m = selected[i]!;
          const runId = dispatch(m, task.task, parent + ':' + callId + ':' + i, parent);
          const child = { agentId: m.agentId, name: m.name, runId, task: task.task };
          if (!children.some(c => c.runId === runId)) {
            children.push(child);
            parents.set(runId, parent);
            mail.set(runId, []);
            event(parent, 'team.member.started', child);
          }
          started.push(child);
        }
        return started;
      } catch (error) {
        started.forEach(c => running.get(c.runId)?.abort());
        throw error;
      }
    }
    const target = z.strictObject({ runId: id });
    function wait(any: boolean) {
      return tool(any ? 'wait_any' : 'wait', '等待指定任务返回。超时返回当前状态，可继续等待。',
        z.strictObject({ runIds: z.array(id).min(1).max(8) }), async p => {
          const tasks = p.runIds.map(r => find(parent, r));
          for (let i = 0; i < 120; i++) {
            signal.throwIfAborted();
            const done = tasks.filter(c => !running.has(c.runId));
            if (any ? done.length : done.length === tasks.length) break;
            await sleep(250, undefined, { signal });
          }
          return tasks.map(status);
        });
    }
    return [
      tool('list', '查看已授权的协作成员', z.strictObject({}), () => roster.map(({ agentId, name, writable }) => ({ agentId, name, writable }))),
      tool('spawn', '委派一个独立任务', assignment, (p, key) => spawn([p], key)),
      tool('spawn_batch', '并行委派互不依赖的任务', z.strictObject({ tasks: z.array(assignment).min(1).max(4) }),
        (p, key) => spawn(p.tasks, key)),
      tool('status', '查看已委派任务', z.strictObject({}), () => children.map(status)),
      tool('send', '向运行中的成员发送补充消息，成员检查收件箱时读取', target.extend({ text: id.max(4000) }),
        p => send(parent, p.runId, p.text)),
      tool('result', '获取指定成员的任务结果', target, p => status(find(parent, p.runId))),
      tool('cancel', '终止指定任务', target, p => cancel(parent, p.runId)),
      wait(true), wait(false)
    ];
  }

  function finished(runId: string) {
    const parent = parents.get(runId);
    if (parent) {
      const child = find(parent, runId);
      event(parent, 'team.member.' + ctx.run(runId).status, child);
      parents.delete(runId);
      mail.delete(runId);
      if (!running.has(parent) && !groups.get(parent)?.some(c => parents.has(c.runId))) groups.delete(parent);
    }
    const children = groups.get(runId);
    if (children) {
      children.forEach(c => running.get(c.runId)?.abort());
      if (!children.some(c => parents.has(c.runId))) groups.delete(runId);
    }
  }
  return { tools, inbox, finished };
}
