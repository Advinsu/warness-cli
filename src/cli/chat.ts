// 交互式工作区对话循环：管理会话生命周期、斜杠命令以及流式事件渲染。
import { randomUUID } from 'node:crypto';
import { resolve } from 'node:path';
import { TERMINAL_EVENT_KINDS } from '../rpc/client.ts';
import { printBanner, printSessionCard, style } from './banner.ts';
import {
  createLinePrompter,
  ensureOnboardingReady,
  interactiveConfigure,
  loadSavedCliConfig,
  saveCliConfig
} from './onboarding.ts';
import { createStreamRenderer, type ThinkingDisplayMode } from './stream-ui.ts';
import { connectCliTransport } from './transport.ts';

export async function interactiveChat(args: string[]) {
  let dir = process.cwd();
  let profileId = 'default';
  let sessionIdFlag = '';
  let allowWebImages: boolean | undefined;
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--profile' && args[i + 1]) profileId = args[++i];
    else if (a === '--session' && args[i + 1]) sessionIdFlag = args[++i];
    else if (a === '--no-web-images') allowWebImages = false;
    else if (a === '--web-images') allowWebImages = true;
    else if (!a.startsWith('--')) dir = a;
  }

  printBanner();

  const transport = await connectCliTransport();
  const prompter = createLinePrompter();

  const rpc = async (method: string, params: Record<string, unknown>) => {
    const r = await transport.request(method, params);
    if (r.error) throw Error(`${r.error.message}${r.error.data ? ': ' + JSON.stringify(r.error.data) : ''}`);
    return r.result as any;
  };

  try {
    let modelMeta = await ensureOnboardingReady(transport, prompter.askWithDefault, profileId);
    const ws = await rpc('workspace.create', { path: resolve(dir) });
    let sess = sessionIdFlag
      ? { id: sessionIdFlag }
      : await rpc('session.create', { workspaceId: ws.id, title: '交互会话' });

    printSessionCard({
      workspacePath: ws.path,
      modelId: modelMeta.modelId,
      baseUrl: modelMeta.baseUrl,
      sessionId: sess.id,
      mode: transport.mode
    });

    let thinkingMode: ThinkingDisplayMode = 'compact';
    let lastThinkingText = '';

    async function streamRun(runId: string, afterCursor = 0) {
      const renderer = createStreamRenderer({
        getThinkingMode: () => thinkingMode,
        onSaveLastThinking: text => { lastThinkingText = text; }
      });
      renderer.startRun();
      await new Promise<void>((resolveRun, rejectRun) => {
        let subRef: { unsubscribe: () => Promise<void> } | null = null;
        transport.subscribeRun(runId, afterCursor, ev => {
          renderer.handleEvent(ev);
          if (ev.kind === 'run.clarification_required') {
            const opts = Array.isArray(ev.data.options) && ev.data.options.length ? ` (${ev.data.options.join(' / ')})` : '';
            // 澄清问题异步读取用户输入并回写 run.respond，不阻塞事件回调本身
            void prompter.askLine(`\n  ${style.yellow('? 需要确认')} ${ev.data.question ?? ''}${opts}\n  回复 > `).then(ans => {
              void rpc('run.respond', { runId, answer: (ans ?? '').trim() || '继续' });
            });
          }
          if (TERMINAL_EVENT_KINDS.has(ev.kind)) {
            renderer.finishRun(ev.kind, ev.data);
            // subRef 可能在首批历史回放事件同步到达时尚未赋值，这里兜底避免空引用
            void (subRef ? subRef.unsubscribe() : Promise.resolve()).then(() => resolveRun());
          }
        }).then(s => { subRef = s; }).catch(err => {
          renderer.stop();
          rejectRun(err);
        });
      });
    }

    let lastRunId = '';
    while (true) {
      const line = await prompter.askLine(`${style.bold('›')} `);
      if (line === null) break;
      const text = line.trim();
      if (!text) continue;
      if (text === '/exit' || text === '/quit') break;

      if (text === '/help') {
        console.log([
          '',
          '  /new                   在当前工作区开启新会话',
          '  /thinking [模式]       查看上一轮完整思考，或切换 compact(折叠摘要) / full(全量) / off(隐藏)',
          '  /model [名称]          快速查看或切换当前模型名称',
          '  /config                重新配置 HN_BASE_URL / HN_APIKEY / 模型参数',
          '  /plan                  查看当前长任务里程碑账本',
          '  /resume                从最近一次中断或失败的步骤原地续跑',
          '  /compact               压缩历史对话上下文摘要',
          '  /exit                  退出 Warness CLI',
          ''
        ].join('\n'));
        continue;
      }

      if (text === '/thinking' || text.startsWith('/thinking ')) {
        const arg = text.slice('/thinking'.length).trim().toLowerCase();
        if (arg === 'compact' || arg === 'full' || arg === 'off') {
          thinkingMode = arg;
          const label = arg === 'compact' ? '折叠摘要（Claude Code 风格，默认）' : (arg === 'full' ? '完整展开' : '仅显示状态不展示思考文本');
          console.log(style.green(`  ✓ 思考过程展示模式已切换为: ${label}\n`));
        } else if (!arg) {
          if (lastThinkingText) {
            console.log(style.dim('\n  ─── 上一轮完整思考过程 ───'));
            console.log(style.dim(lastThinkingText.split('\n').map(l => '  ' + l).join('\n')));
            console.log(style.dim(`  ───────────────────────── (当前模式: ${thinkingMode}，可用 /thinking compact|full|off 切换)\n`));
          } else {
            console.log(style.dim(`  暂无可展开的思考记录（当前模式: ${thinkingMode}，可用 /thinking compact|full|off 切换）。\n`));
          }
        } else {
          console.log(style.yellow('  ! 可选模式: /thinking compact | full | off，或不带参数查看上一轮完整思考。\n'));
        }
        continue;
      }

      if (text === '/new') {
        sess = await rpc('session.create', { workspaceId: ws.id, title: '交互会话' });
        lastRunId = '';
        console.log(style.green(`  ✓ 已开启新会话: ${sess.id}\n`));
        continue;
      }

      if (text === '/config') {
        const current = loadSavedCliConfig(transport.home);
        const updated = await interactiveConfigure(prompter.askWithDefault, current ?? { baseUrl: modelMeta.baseUrl, modelId: modelMeta.modelId }, profileId);
        saveCliConfig(transport.home, updated);
        await rpc('model.configure', {
          id: profileId,
          protocol: 'openai-completions',
          baseUrl: updated.baseUrl,
          modelId: updated.modelId,
          contextWindow: updated.contextWindow,
          maxTokens: updated.maxTokens,
          supportsImages: updated.supportsImages,
          apiKey: updated.apiKey
        });
        modelMeta = { modelId: updated.modelId, baseUrl: updated.baseUrl };
        console.log(style.green(`  ✓ 配置已更新: ${modelMeta.modelId} (${modelMeta.baseUrl})\n`));
        continue;
      }

      if (text.startsWith('/model')) {
        const argModel = text.slice('/model'.length).trim();
        const saved = loadSavedCliConfig(transport.home);
        const nextModel = argModel || await prompter.askWithDefault('  请输入新模型名称 (Model ID)', modelMeta.modelId);
        if (saved && nextModel) {
          const updated = { ...saved, modelId: nextModel };
          saveCliConfig(transport.home, updated);
          await rpc('model.configure', {
            id: profileId,
            protocol: 'openai-completions',
            baseUrl: updated.baseUrl,
            modelId: updated.modelId,
            contextWindow: updated.contextWindow,
            maxTokens: updated.maxTokens,
            supportsImages: updated.supportsImages,
            apiKey: updated.apiKey
          });
          modelMeta.modelId = nextModel;
          console.log(style.green(`  ✓ 已切换模型为: ${nextModel}\n`));
        } else {
          console.log(style.yellow('  ! 请先执行 /config 完成密钥配置。\n'));
        }
        continue;
      }

      if (text === '/plan') {
        const plan = await rpc('plan.get', { sessionId: sess.id });
        if (!plan.items?.length) {
          console.log(style.dim('  当前会话暂无任务计划账本。\n'));
        } else {
          for (const it of plan.items) {
            const mark = it.status === 'done' ? '✓' : it.status === 'in_progress' ? '▸' : '○';
            console.log(`  ${mark} [${it.id}] ${it.title}${it.note ? ' — ' + it.note : ''}`);
          }
          console.log('');
        }
        continue;
      }

      if (text === '/resume') {
        let targetRunId = lastRunId;
        if (!targetRunId) {
          const runs = await rpc('run.list', { sessionId: sess.id, limit: 20 });
          const candidate = [...runs].reverse().find((r: any) => ['failed', 'interrupted', 'cancelled'].includes(r.status));
          targetRunId = candidate?.id ?? '';
        }
        if (!targetRunId) {
          console.log(style.dim('  未找到可续跑的失败或中断任务。\n'));
          continue;
        }
        // 记录当前最后一条事件的游标，续跑后只订阅增量事件，避免重放旧输出
        const events = await rpc('events.read', { runId: targetRunId, limit: 500 });
        const maxCursor = events.length ? events[events.length - 1].cursor : 0;
        await rpc('run.resume', { runId: targetRunId, profileId });
        await streamRun(targetRunId, maxCursor);
        continue;
      }

      if (text === '/compact') {
        const comp = await rpc('context.compact', { sessionId: sess.id, profileId });
        console.log(style.green('  ✓ 上下文压缩完成:'), comp.compacted ? `已压缩 ${comp.coveredCount} 条消息` : comp.reason, '\n');
        continue;
      }

      const sendParams: Record<string, unknown> = {
        sessionId: sess.id,
        profileId,
        requestId: randomUUID(),
        content: text
      };
      if (allowWebImages !== undefined) sendParams.allowWebImages = allowWebImages;
      const { runId } = await rpc('message.send', sendParams);
      lastRunId = runId;
      await streamRun(runId, 0);
    }
  } finally {
    prompter.close();
    transport.close();
  }
}
