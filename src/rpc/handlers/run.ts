// 核心运行调度处理器：负责 `message.send`、`run.resume`、流式事件持久化、人工澄清闭环及工具包动态热解锁。
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { z } from 'zod';
import {
  DEFAULT_SYSTEM_PROMPT,
  extractAssistantText,
  generate,
  normalizeResumeMessages,
  type Profile
} from '../../runtime/agent-runner.ts';
import {
  detectWebImageOptOut,
  formatTaskPlanPrompt,
  selectAutoSkills,
  selectInitialToolPacks,
  type ToolPack
} from '../../runtime/policy.ts';
import { createTeamRuntime } from './team.ts';
import { loadSkill } from '../../runtime/skills.ts';
import { registerPublicationReceipts } from './publication.ts';
import { resolveWorkspacePath } from '../../store/paths.ts';
import { ToolError, type ToolContext } from '../../tools/types.ts';
import {
  anyObject,
  extractMessageText,
  Fault,
  id,
  messageItem,
  paging,
  runListItem,
  runParams,
  runResult,
  type RpcContext
} from '../types.ts';

interface SavedRunConfig {
  team?: boolean;
  parent?: string;
  profileId: string;
  toolPacks?: ToolPack[];
  effectivePacks?: ToolPack[];
  skills?: string[];
  allowWebImages?: boolean;
  content?: string;
}

export function registerRunHandlers(ctx: RpcContext) {
  const publish = registerPublicationReceipts(ctx);
  const {
    db, atomic, event, toolRegistry, running, pendingClarifications,
    add, workspace, session, branch, run, getProfileAndKey, ensureActiveBranch, getBranchMessages, buildContextHistory
  } = ctx;

  function finish(runId: string, status: string, answer?: object, eventData: Record<string, unknown> = {}) {
    atomic(() => {
      const r = db.prepare('SELECT id, sessionId, baseBranchId, baseHeadMessageId FROM runs WHERE id=?').get(runId) as {
        id: string; sessionId: string; baseBranchId: string | null; baseHeadMessageId: string | null;
      };
      if (status === 'completed' && answer) {
        const assistantMsgId = randomUUID();
        db.prepare('INSERT INTO messages VALUES(?,?,?,?)').run(assistantMsgId, runId, 'assistant', JSON.stringify(answer));

        if (r.baseBranchId) {
          // CAS 校验分支头指针，避免并发回滚/切分支后把旧 run 的回复误挂到已分叉的分支上
          const b = db.prepare('SELECT headMessageId FROM branches WHERE id=?').get(r.baseBranchId) as { headMessageId: string | null } | undefined;
          if ((b?.headMessageId ?? null) !== (r.baseHeadMessageId ?? null)) {
            db.prepare("UPDATE runs SET status='failed' WHERE id=?").run(runId);
            event(runId, 'run.failed', { code: 'BRANCH_HEAD_CONFLICT' });
            return;
          }
          const userMsg = db.prepare("SELECT id FROM messages WHERE runId=? AND role='user'").get(runId) as { id: string } | undefined;
          const maxSeqRow = db.prepare('SELECT COALESCE(MAX(seq), 0) AS maxSeq FROM branch_messages WHERE branchId=?')
            .get(r.baseBranchId) as { maxSeq: number };
          let nextSeq = Number(maxSeqRow.maxSeq);
          if (userMsg) {
            const alreadyLinked = db.prepare('SELECT 1 FROM branch_messages WHERE branchId=? AND messageId=?').get(r.baseBranchId, userMsg.id);
            if (!alreadyLinked) {
              nextSeq += 1;
              db.prepare('INSERT INTO branch_messages(branchId,seq,messageId) VALUES(?,?,?)').run(r.baseBranchId, nextSeq, userMsg.id);
            }
          }
          nextSeq += 1;
          db.prepare('INSERT INTO branch_messages(branchId,seq,messageId) VALUES(?,?,?)').run(r.baseBranchId, nextSeq, assistantMsgId);
          db.prepare('UPDATE branches SET headMessageId=? WHERE id=?').run(assistantMsgId, r.baseBranchId);
        }
      }
      db.prepare('UPDATE runs SET status=? WHERE id=?').run(status, runId);
      event(runId, 'run.' + status, eventData);
    });
  }

  function buildPromptAndTools(opts: {
    sessionId: string;
    workspaceId: string;
    workspacePath: string;
    branchId: string;
    runId: string;
    profile: Profile;
    key: string;
    content: string;
    requestedPacks?: ToolPack[];
    requestedSkills?: string[];
    skillIntent?: string;
    member?: { writable: boolean; instructions: string };
    team?: boolean;
    explicitAllowWebImages?: boolean;
    controller: AbortController;
    getDynamicUpdater: () => ((tools: any[]) => void) | null;
  }) {
    const {
      sessionId, workspaceId, workspacePath, branchId, runId,
      profile, key, content, requestedPacks, requestedSkills, explicitAllowWebImages, controller, getDynamicUpdater
    } = opts;

    const sections: string[] = [];
    if (opts.member) {
      sections.push(opts.member.instructions, '你是协作成员，开始工作、每次调用工具后及交付前检查 team__inbox。' +
        (opts.member.writable ? '文件仅写入 members/' + runId + '/，将相对路径交给主智能体。' : '只读工作区，返回分析结果。'));
    }
    if (opts.team) sections.push('先使用 team__list 查看可用成员。按需委派独立任务。使用 team__wait 等待必要结果，汇总后再交付，结束时未完成任务会取消。');
    const loadedSkills: Array<{ name: string; title: string; scope: string }> = [];
    const rulesCandidate = resolveWorkspacePath(workspacePath, '.warness/rules.md');
    const rulesPath = existsSync(rulesCandidate.absPath) ? rulesCandidate.relPath : null;
    const rulesText = rulesPath ? readFileSync(rulesCandidate.absPath, 'utf8') : '';
    if (rulesPath) sections.push('Workspace rules (apply within the user request):\n' + rulesText);

    const planSection = formatTaskPlanPrompt(db, sessionId);
    if (planSection) sections.push(planSection);

    const recentUserText = getBranchMessages(branchId)
      .filter(m => m.role === 'user')
      .map(m => extractMessageText(JSON.parse(String(m.content)).content))
      .join('\n');

    const allowWebImages = explicitAllowWebImages !== undefined
      ? explicitAllowWebImages
      : (process.env.WARNESS_OFFLINE !== '1' && !detectWebImageOptOut([rulesText, recentUserText, content].join('\n')));
    if (!allowWebImages) {
      sections.push('User/Policy Constraint: Web image search is DISABLED for this run. Do NOT attempt external image search; rely strictly on workspace files, extracted document figures, native charts, and office.visual.render.');
    }

    const skillNames = opts.skillIntent === undefined
      ? requestedSkills ?? selectAutoSkills(content)
      : [...new Set([...(requestedSkills ?? []), ...selectAutoSkills(opts.skillIntent)])];
    for (const skillName of skillNames) {
      const loaded = loadSkill(skillName, workspacePath);
      if (!loaded && process.env.WARNESS_PLATFORM_OFFICE === '1') {
        throw new Fault(-32004, 'SKILL_NOT_FOUND');
      }
      if (loaded) {
        loadedSkills.push({ name: skillName, title: loaded.meta.title, scope: loaded.meta.scope });
        sections.push(`## Skill: ${loaded.meta.name}\nSkill file: ${loaded.meta.path}\n${loaded.content}`);
      }
    }

    const systemPrompt = sections.length ? `${DEFAULT_SYSTEM_PROMPT}\n\n${sections.join('\n\n')}` : DEFAULT_SYSTEM_PROMPT;
    const initialPacks = selectInitialToolPacks(content, requestedPacks, recentUserText, workspacePath);
    const activePacks = new Set<ToolPack>(initialPacks);

    const askUser = (question: string, options?: string[]) => new Promise<string>((resolve, reject) => {
      const onAbort = () => {
        pendingClarifications.delete(runId);
        reject(new Error('ABORTED'));
      };
      if (controller.signal.aborted) return onAbort();
      controller.signal.addEventListener('abort', onAbort, { once: true });
      pendingClarifications.set(runId, {
        resolve: answer => {
          controller.signal.removeEventListener('abort', onAbort);
          pendingClarifications.delete(runId);
          resolve(answer);
        },
        reject: err => {
          controller.signal.removeEventListener('abort', onAbort);
          pendingClarifications.delete(runId);
          reject(err);
        }
      });
      event(runId, 'run.clarification_required', { question, options: options ?? [] });
    });

    const reviewSlides = profile.supportsImages
      ? async (prompt: string, images: Array<{ type: 'image'; mimeType: string; data: string }>) => {
          const answer = await generate(
            { ...profile, maxTokens: Math.min(profile.maxTokens, 6000) },
            key, '[]', prompt, controller.signal, () => {},
            { images, systemPrompt: 'You independently review presentation slides. Evaluate visible evidence, user intent, and readability. Do not infer from filenames or assume technical verification passed.' }
          );
          const critique = extractMessageText(answer.content).trim();
          if (!critique) {
            throw new ToolError(-32053, 'VISUAL_REVIEW_EMPTY', {
              action: 'Retry with fewer pages or use review_pages to inspect the rendered pages directly.'
            });
          }
          return critique;
        }
      : undefined;

    const runExploreSubAgent = async (goal: string, paths?: string[]) => {
      const exploreTools = toolRegistry.toExplorePiTools({ workspaceId, workspacePath, sessionId, runId });
      const prompt = paths?.length
        ? `Research Goal: ${goal}\nCandidate paths to inspect first: ${paths.join(', ')}\nReturn concise, anchor-backed findings (exact file paths, line numbers, sheet names, or cell ranges).`
        : `Research Goal: ${goal}\nReturn concise, anchor-backed findings (exact file paths, line numbers, sheet names, or cell ranges).`;
      let collected = '';
      const msg = await generate(
        { ...profile, maxTokens: Math.min(profile.maxTokens, 3072) },
        key, '[]', prompt, controller.signal,
        delta => { collected += delta; },
        {
          tools: exploreTools,
          systemPrompt: 'You are an isolated read-only exploration sub-agent for Warness. Inspect files/tables efficiently and return a concise structured report with exact source anchors.'
        }
      );
      return collected.trim() || extractAssistantText(msg);
    };

    const teamTools = opts.team ? teams.tools(sessionId, runId, controller.signal) : [];
    const toolCtx: ToolContext = {
      sessionId,
      workspaceId,
      workspacePath,
      runId,
      askUser,
      publish: (path, name) => publish(runId, path, name, controller.signal),
      supportsImages: profile.supportsImages,
      allowWebImages,
      reviewSlides,
      runExploreSubAgent,
      enableToolPack(pack: ToolPack) {
        if (opts.member) throw new Fault(-32017, 'MEMBER_TOOL_PACK_LOCKED');
        activePacks.add(pack);
        // 通过运行时注入的 dynamicUpdater 在不中断当前会话的前提下热刷新 Agent 工具列表
        const refreshed = toolRegistry.toPiTools(toolCtx, Array.from(activePacks));
        getDynamicUpdater()?.([...refreshed, ...teamTools]);
        event(runId, 'run.configuration', { unlockedPack: pack, toolPacks: Array.from(activePacks) });
        return toolRegistry.list(pack).map(t => t.name);
      }
    };

    return {
      systemPrompt,
      loadedSkills,
      rulesPath,
      allowWebImages,
      skillNames,
      effectivePacks: Array.from(activePacks),
      piTools: opts.member
        ? [...toolRegistry.toMemberTools(toolCtx, opts.member.writable), teams.inbox(runId)]
        : [...toolRegistry.toPiTools(toolCtx, Array.from(activePacks)), ...teamTools]
    };
  }

  function startBackgroundRun(opts: {
    runId: string;
    profile: Profile;
    key: string;
    transcript: string;
    content: string;
    systemPrompt: string;
    piTools: any[];
    resumeMessages?: any[];
    controller: AbortController;
    setDynamicUpdater: (fn: (tools: any[]) => void) => void;
  }) {
    const { runId, profile, key, transcript, content, systemPrompt, piTools, resumeMessages, controller, setDynamicUpdater } = opts;
    running.set(runId, controller);
    // 节流缓冲 thinking.delta（满 64 字符或间隔 120ms 才刷入一次事件表），避免逐 token 落盘造成 SQLite 写放大
    let thinkingBuf = '';
    let thinkingFlushAt = 0;
    const flushThinking = () => {
      if (!thinkingBuf) return;
      event(runId, 'thinking.delta', { delta: thinkingBuf });
      thinkingBuf = '';
      thinkingFlushAt = Date.now();
    };
    void generate(
      profile,
      key,
      transcript,
      content,
      controller.signal,
      delta => {
        flushThinking();
        event(runId, 'text.delta', { delta });
      },
      {
        systemPrompt,
        tools: piTools,
        resumeMessages,
        bindDynamicTools: setDynamicUpdater,
        onBudget: info => event(runId, 'context.budget', info),
        itemReference: toolCallId => {
          const row = db.prepare("SELECT id FROM run_items WHERE runId=? AND role='toolResult' AND json_extract(payload,'$.toolCallId')=? ORDER BY id DESC LIMIT 1")
            .get(runId, toolCallId);
          return row ? Number(row.id) : undefined;
        },
        onMessage: msg => {
          if (msg.role !== 'assistant' && msg.role !== 'toolResult') return;
          // run_items 用于断点续跑与历史引用，剥离 thinking 块既节省存储也避免跨模型续跑时协议不兼容
          const record = { ...msg, content: msg.content.filter((part: any) => part.type !== 'thinking') };
          db.prepare('INSERT INTO run_items(runId,role,payload) VALUES(?,?,?)').run(runId, msg.role, JSON.stringify(record));
        },
        onThinking: (kind, data) => {
          if (kind === 'thinking.delta' && typeof data.delta === 'string') {
            thinkingBuf += data.delta;
            if (thinkingBuf.length >= 64 || Date.now() - thinkingFlushAt >= 120) {
              flushThinking();
            }
          } else if (kind === 'thinking.done') {
            flushThinking();
            event(runId, 'thinking.done', {});
          }
        },
        onToolEvent: (kind, data) => {
          flushThinking();
          event(runId, kind, data);
        }
      }
    )
      .then(
        answer => controller.signal.aborted ? finish(runId, 'cancelled') : finish(runId, 'completed', answer),
        () => finish(
          runId,
          controller.signal.aborted ? 'cancelled' : 'failed',
          undefined,
          controller.signal.aborted ? {} : { code: 'MODEL_REQUEST_FAILED' }
        )
      )
      .finally(() => {
        running.delete(runId);
        teams.finished(runId);
        const pending = pendingClarifications.get(runId);
        if (pending) pending.reject(new Error('RUN_ENDED'));
      });
  }

  const sendSchema = z.strictObject({
    team: z.boolean().optional(),
    sessionId: id,
    requestId: id,
    profileId: id,
    content: z.string().min(1),
    toolPacks: z.array(z.enum(['core', 'coding', 'office'])).optional(),
    skills: z.array(z.string().trim().min(1)).optional(),
    skillIntent: z.string().optional(),
    allowWebImages: z.boolean().optional()
  });
  const teams = createTeamRuntime(ctx, (m, task, requestId, parent) =>
    send({ sessionId: m.sessionId, requestId, profileId: m.profileId, content: task,
      toolPacks: ['core', 'coding'], skills: m.skills, allowWebImages: false }, { ...m, parent }).runId);

  function send(p: z.infer<typeof sendSchema>, member?: { writable: boolean; instructions: string; parent: string })
      : { runId: string; messageId: string } {
    const s = session(p.sessionId);
    if (!member && s.title.startsWith('team:')) throw new Fault(-32602, 'USE_TEAM_DISPATCH');
    const ws = workspace(s.workspaceId);
    // 按 (sessionId, requestId) 做幂等去重：同参数重试返回原 runId，内容不一致则报冲突
    const existing = db.prepare(
      "SELECT runs.id AS runId, profileId, messages.id AS messageId, messages.content FROM runs JOIN messages ON runs.id=messages.runId WHERE sessionId=? AND requestId=? AND role='user'"
    ).get(p.sessionId, p.requestId);
    if (existing) {
      if (existing.profileId !== p.profileId || JSON.parse(String(existing.content)).content !== p.content) {
        throw new Fault(-32011, 'REQUEST_ID_CONFLICT');
      }
      return { runId: String(existing.runId), messageId: String(existing.messageId) };
    }
    const { profile, key } = getProfileAndKey(p.profileId);
    if (db.prepare("SELECT id FROM runs WHERE sessionId=? AND status='running'").get(p.sessionId)) {
      throw new Fault(-32013, 'SESSION_BUSY');
    }

    const activeBranch = ensureActiveBranch(p.sessionId);
    const { transcript } = buildContextHistory(activeBranch.id);
    const runId = randomUUID();
    const messageId = randomUUID();
    const controller = new AbortController();
    let dynamicUpdater: ((tools: any[]) => void) | null = null;

    const prepared = buildPromptAndTools({
      sessionId: p.sessionId,
      workspaceId: s.workspaceId,
      workspacePath: ws.path,
      branchId: activeBranch.id,
      runId,
      profile,
      key,
      content: p.content,
      member, team: p.team,
      requestedPacks: p.toolPacks,
      requestedSkills: p.skills,
      skillIntent: p.skillIntent,
      explicitAllowWebImages: p.allowWebImages,
      controller,
      getDynamicUpdater: () => dynamicUpdater
    });

    const savedConfig: SavedRunConfig = {
      team: p.team, parent: member?.parent,
      profileId: p.profileId,
      toolPacks: p.toolPacks,
      effectivePacks: prepared.effectivePacks,
      skills: prepared.skillNames,
      allowWebImages: prepared.allowWebImages,
      content: p.content
    };

    atomic(() => {
      db.prepare("INSERT INTO runs(id,sessionId,requestId,profileId,status,baseBranchId,baseHeadMessageId,configJson) VALUES(?,?,?,?,'running',?,?,?)")
        .run(runId, p.sessionId, p.requestId, p.profileId, activeBranch.id, activeBranch.headMessageId, JSON.stringify(savedConfig));
      const user = { role: 'user', content: p.content, timestamp: Date.now() };
      db.prepare("INSERT INTO messages VALUES(?,?,'user',?)").run(messageId, runId, JSON.stringify(user));
      event(runId, 'run.started');
      event(runId, 'run.configuration', {
        promptVersion: 'universal-4',
        skills: prepared.loadedSkills,
        workspaceRules: prepared.rulesPath,
        allowWebImages: prepared.allowWebImages,
        promptTextHash: createHash('sha256').update(prepared.systemPrompt).digest('hex'),
        toolPacks: prepared.effectivePacks,
        profileId: p.profileId
      });
    });

    startBackgroundRun({
      runId,
      profile,
      key,
      transcript,
      content: p.content,
      systemPrompt: prepared.systemPrompt,
      piTools: prepared.piTools,
      controller,
      setDynamicUpdater: fn => { dynamicUpdater = fn; }
    });

    return { runId, messageId };
  }
  add('message.send', sendSchema, z.strictObject({ runId: id, messageId: id }), p => send(p), {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32011, message: 'REQUEST_ID_CONFLICT' },
      { code: -32012, message: 'MODEL_NOT_CONFIGURED' },
      { code: -32013, message: 'SESSION_BUSY' }
    ]
  });

  add('run.resume', z.strictObject({
    runId: id,
    profileId: id.optional()
  }), z.strictObject({ runId: id, resumedFromItems: z.number().int().nonnegative() }), p => {
    const r = run(p.runId);
    if (!['failed', 'interrupted', 'cancelled'].includes(r.status)) {
      throw new Fault(-32017, 'INVALID_RUN_STATE', { status: r.status });
    }
    if (db.prepare("SELECT id FROM runs WHERE sessionId=? AND status='running'").get(r.sessionId)) {
      throw new Fault(-32013, 'SESSION_BUSY');
    }
    const s = session(r.sessionId);
    const ws = workspace(s.workspaceId);
    const targetBranch = r.baseBranchId ? branch(r.baseBranchId) : ensureActiveBranch(r.sessionId);
    if ((targetBranch.headMessageId ?? null) !== (r.baseHeadMessageId ?? null)) {
      throw new Fault(-32015, 'BRANCH_HEAD_CONFLICT');
    }

    const savedCfg: SavedRunConfig = r.configJson ? JSON.parse(r.configJson) : { profileId: r.profileId };
    if (savedCfg.team) throw new Fault(-32017, 'RESTART_TEAM_WITH_FRESH_PERMISSIONS');
    if (savedCfg.parent || s.title.startsWith('team:')) throw new Fault(-32017, 'REDELEGATE_MEMBER_TASK');
    const effectiveProfileId = p.profileId ?? savedCfg.profileId ?? r.profileId;
    const { profile, key } = getProfileAndKey(effectiveProfileId);

    const userRow = db.prepare("SELECT content FROM messages WHERE runId=? AND role='user' LIMIT 1").get(p.runId) as { content: string } | undefined;
    const userMsg = userRow ? JSON.parse(String(userRow.content)) : { role: 'user', content: savedCfg.content ?? '继续执行任务', timestamp: Date.now() };
    const contentText = extractMessageText(userMsg.content) || savedCfg.content || '继续执行任务';

    const savedItems = db.prepare('SELECT payload FROM run_items WHERE runId=? ORDER BY id').all(p.runId)
      .map(row => JSON.parse(String(row.payload)));
    const { transcript } = buildContextHistory(targetBranch.id);
    const normalized = normalizeResumeMessages(JSON.parse(transcript), userMsg, savedItems);

    const controller = new AbortController();
    let dynamicUpdater: ((tools: any[]) => void) | null = null;
    const prepared = buildPromptAndTools({
      sessionId: r.sessionId,
      workspaceId: s.workspaceId,
      workspacePath: ws.path,
      branchId: targetBranch.id,
      runId: p.runId,
      profile,
      key,
      content: contentText,
      requestedPacks: savedCfg.effectivePacks ?? savedCfg.toolPacks,
      requestedSkills: savedCfg.skills,
      explicitAllowWebImages: savedCfg.allowWebImages,
      controller,
      getDynamicUpdater: () => dynamicUpdater
    });

    atomic(() => {
      db.prepare("UPDATE runs SET status='running', profileId=? WHERE id=?").run(effectiveProfileId, p.runId);
      event(p.runId, 'run.resumed', { resumedFromItems: savedItems.length, profileId: effectiveProfileId });
    });

    startBackgroundRun({
      runId: p.runId,
      profile,
      key,
      transcript,
      content: contentText,
      systemPrompt: prepared.systemPrompt,
      piTools: prepared.piTools,
      resumeMessages: normalized.shouldContinue ? normalized.messages : undefined,
      controller,
      setDynamicUpdater: fn => { dynamicUpdater = fn; }
    });

    return { runId: p.runId, resumedFromItems: savedItems.length };
  }, {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32012, message: 'MODEL_NOT_CONFIGURED' },
      { code: -32013, message: 'SESSION_BUSY' },
      { code: -32015, message: 'BRANCH_HEAD_CONFLICT' },
      { code: -32017, message: 'INVALID_RUN_STATE' }
    ]
  });

  add('run.items.list', z.strictObject({ runId: id, ...paging }), z.array(anyObject), p => {
    run(p.runId);
    return db.prepare("SELECT id,role,length(payload) AS size,json_extract(payload,'$.usage') AS usage FROM run_items WHERE runId=? AND id>? ORDER BY id LIMIT ?")
      .all(p.runId, p.afterCursor, p.limit)
      .map(row => ({ ...row, usage: row.usage ? JSON.parse(String(row.usage)) : null }));
  });

  add('run.items.read', z.strictObject({ runId: id, itemId: z.number().int().positive(), offset: z.number().int().nonnegative().default(0) }), anyObject, p => {
    const row = db.prepare('SELECT substr(payload,?+1,8192) AS text,length(payload) AS size FROM run_items WHERE runId=? AND id=?')
      .get(p.offset, p.runId, p.itemId);
    if (!row) throw new Fault(-32004, 'NOT_FOUND');
    return row;
  });

  add('run.get', runParams, runResult, p => {
    const { configJson: _cfg, ...rest } = run(p.runId);
    return rest;
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('run.list', z.strictObject({ sessionId: id, ...paging }), z.array(runListItem), p => {
    session(p.sessionId);
    return db.prepare('SELECT rowid AS cursor, id, sessionId, requestId, profileId, status FROM runs WHERE sessionId=? AND rowid>? ORDER BY rowid LIMIT ?')
      .all(p.sessionId, p.afterCursor, p.limit)
      .map(row => ({ ...row, cursor: Number(row.cursor) }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('run.cancel', runParams, z.strictObject({ requested: z.boolean() }), p => {
    run(p.runId);
    const controller = running.get(p.runId);
    controller?.abort();
    return { requested: Boolean(controller) };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('run.respond', z.strictObject({ runId: id, answer: z.string().min(1) }), z.strictObject({ accepted: z.boolean() }), p => {
    run(p.runId);
    const pending = pendingClarifications.get(p.runId);
    if (!pending) return { accepted: false };
    event(p.runId, 'run.clarification_received', { answer: p.answer });
    pending.resolve(p.answer);
    return { accepted: true };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('message.list', z.strictObject({
    sessionId: id,
    branchId: id.optional(),
    includeAll: z.boolean().default(false),
    ...paging
  }), z.array(messageItem), p => {
    session(p.sessionId);
    if (p.includeAll) {
      return db.prepare('SELECT m.rowid AS cursor, m.id, m.runId, m.role, m.content FROM messages m JOIN runs r ON r.id=m.runId WHERE r.sessionId=? AND m.rowid>? ORDER BY m.rowid LIMIT ?')
        .all(p.sessionId, p.afterCursor, p.limit)
        .map(row => ({
          cursor: Number(row.cursor),
          id: String(row.id),
          runId: String(row.runId),
          role: String(row.role),
          content: extractMessageText(JSON.parse(String(row.content)).content)
        }));
    }
    const targetBranch = p.branchId ? branch(p.branchId) : ensureActiveBranch(p.sessionId);
    if (targetBranch.sessionId !== p.sessionId) throw new Fault(-32004, 'NOT_FOUND');
    return db.prepare(`
      SELECT bm.seq AS cursor, m.id, m.runId, m.role, m.content
      FROM branch_messages bm JOIN messages m ON m.id = bm.messageId
      WHERE bm.branchId=? AND bm.seq>? ORDER BY bm.seq LIMIT ?
    `).all(targetBranch.id, p.afterCursor, p.limit)
      .map(row => ({
        cursor: Number(row.cursor),
        id: String(row.id),
        runId: String(row.runId),
        role: String(row.role),
        content: extractMessageText(JSON.parse(String(row.content)).content)
      }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });
}
