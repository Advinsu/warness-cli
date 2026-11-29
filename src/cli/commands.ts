// 非交互子命令实现：本地 Office 结构检查、任务流式监听、单次 PPT 生成、断点续跑及底层 RPC/工具调试。
import { randomUUID } from 'node:crypto';
import { extname, resolve } from 'node:path';
import { RpcClient, TERMINAL_EVENT_KINDS } from '../rpc/client.ts';
import { OfficeWorkerClient } from '../tools/office/worker-client.ts';
import { endpoint, parseJsonArg, token } from './shared.ts';

export async function inspectLocal(args: string[]) {
  const filePath = args.find(a => !a.startsWith('--'));
  if (!filePath) throw Error('缺少待检查的文件路径');
  const absPath = resolve(filePath);
  const ext = extname(absPath).toLowerCase();
  const worker = new OfficeWorkerClient();
  try {
    let method: string;
    if (ext === '.xlsx' || ext === '.xlsm' || ext === '.csv') method = 'workbook.inspect';
    else if (ext === '.docx') method = 'word.extract';
    else if (ext === '.pptx') method = 'ppt.inspect_template';
    else if (ext === '.zip') method = 'archive.inspect';
    else throw Error('暂不支持直接检查的文件类型: ' + ext);
    const result = await worker.invoke(method, { path: absPath });
    console.log(JSON.stringify(result, null, 2));
  } finally {
    worker.shutdown();
  }
}

export async function watch(args: string[]) {
  const runId = args[0];
  if (!runId || runId.startsWith('--')) throw Error('缺少 runId');
  let afterCursor = 0;
  let jsonMode = false;
  for (let i = 1; i < args.length; i++) {
    const flag = args[i];
    if (flag === '--json') {
      jsonMode = true;
    } else if (flag === '--after') {
      const raw = args[++i];
      const parsed = Number(raw);
      if (raw === undefined || !Number.isInteger(parsed) || parsed < 0) throw Error('--after 需要非负整数');
      afterCursor = parsed;
    } else {
      throw Error('未知参数: ' + flag);
    }
  }
  const client = new RpcClient(endpoint, token());
  await client.connect();
  let ended = false;
  let streamedText = false;
  let sub: { unsubscribe: () => Promise<void> } | null = null;
  let resolveDone!: () => void;
  let rejectDone!: (error: Error) => void;
  const done = new Promise<void>((resolve, reject) => {
    resolveDone = resolve;
    rejectDone = reject;
  });
  const finish = async (error?: Error) => {
    if (ended) return;
    ended = true;
    process.off('SIGINT', onSigint);
    if (streamedText && !jsonMode) process.stdout.write('\n');
    if (sub) await sub.unsubscribe();
    client.close();
    if (error) rejectDone(error);
    else resolveDone();
  };
  const onSigint = () => { void finish(); };
  process.on('SIGINT', onSigint);
  client.onClose(() => {
    if (!ended) void finish(new Error('RPC 连接已关闭'));
  });
  try {
    sub = await client.subscribeRun(runId, afterCursor, ev => {
      if (jsonMode) {
        process.stdout.write(JSON.stringify(ev) + '\n');
      } else if (ev.kind === 'text.delta' && typeof ev.data.delta === 'string') {
        streamedText = true;
        process.stdout.write(ev.data.delta);
      } else {
        if (streamedText) {
          process.stdout.write('\n');
          streamedText = false;
        }
        const detail = ev.kind === 'run.clarification_required' && typeof ev.data.question === 'string'
          ? ' ' + ev.data.question
          : ev.kind === 'tool.started' && typeof ev.data.toolName === 'string'
            ? ' ' + ev.data.toolName
            : '';
        console.error('[' + ev.cursor + '] ' + ev.kind + detail);
      }
      if (TERMINAL_EVENT_KINDS.has(ev.kind)) {
        if (ev.kind === 'run.failed' || ev.kind === 'run.interrupted') process.exitCode = 1;
        // 延迟到微任务结束清理，确保 subscribeRun 返回并赋值给 sub 后再执行退订
        queueMicrotask(() => { void finish(); });
      }
    });
  } catch (error) {
    await finish(error instanceof Error ? error : new Error(String(error)));
  }
  await done;
}

export async function createPresentation(args: string[]) {
  const [profileId, directory, prompt, ...files] = args;
  if (!profileId || !directory || !prompt) throw Error('warness ppt PROFILE WORKSPACE "PROMPT" [FILES...]');
  const client = new RpcClient(endpoint, token());
  await client.connect();
  async function request(method: string, params: Record<string, unknown>) {
    const reply = await client.request(method, params);
    if (reply.error) throw Error(reply.error.message);
    return reply.result as Record<string, string>;
  }
  let runId: string;
  try {
    const workspace = await request('workspace.create', { path: resolve(directory) });
    const session = await request('session.create', { workspaceId: workspace.id, title: prompt.slice(0, 80) });
    const content = files.length ? prompt + '\nInput files:\n' + files.join('\n') : prompt;
    const run = await request('message.send', {
      sessionId: session.id,
      profileId,
      content,
      requestId: randomUUID(),
      skills: ['presentation-authoring']
    });
    runId = run.runId;
    console.error(JSON.stringify({ workspaceId: workspace.id, sessionId: session.id, runId }));
  } finally {
    client.close();
  }
  return watch([runId]);
}

export async function resumeRunCli(args: string[]) {
  const runId = args[0];
  if (!runId || runId.startsWith('--')) throw Error('用法: warness resume RUN_ID [--profile ID]');
  let profileId: string | undefined;
  for (let i = 1; i < args.length; i++) {
    if (args[i] === '--profile' && args[i + 1]) profileId = args[++i];
  }
  const client = new RpcClient(endpoint, token());
  await client.connect();
  let afterCursor = 0;
  try {
    const evReply = await client.request('events.read', { runId, limit: 500 });
    if (!evReply.error && Array.isArray(evReply.result) && evReply.result.length) {
      afterCursor = (evReply.result[evReply.result.length - 1] as { cursor: number }).cursor;
    }
    const reply = await client.request('run.resume', { runId, ...(profileId ? { profileId } : {}) });
    if (reply.error) throw Error(reply.error.message);
  } finally {
    client.close();
  }
  return watch([runId, '--after', String(afterCursor)]);
}

export async function runToolCli(rest: string[]) {
  const [subcmd, name, arg] = rest;
  const client = new RpcClient(endpoint, token());
  await client.connect();
  try {
    let reply;
    if (subcmd === 'list') reply = await client.request('tool.list', name ? { pack: name } : {});
    else if (subcmd === 'describe' && name) reply = await client.request('tool.describe', { name });
    else if (subcmd === 'invoke' && name) reply = await client.request('tool.invoke', { name, ...(parseJsonArg(arg) as Record<string, unknown>) });
    else throw Error('用法: warness tool list [pack] | describe NAME | invoke NAME [JSON | @file | -]');
    console.log(JSON.stringify(reply, null, 2));
    if (reply.error) process.exitCode = 1;
  } finally {
    client.close();
  }
}

export async function runDiscoverOrCall(command: string, rest: string[]) {
  const [method, arg] = rest;
  if (command === 'call' && !method) throw Error('缺少 RPC 方法名');
  const params = parseJsonArg(arg);
  const client = new RpcClient(endpoint, token());
  await client.connect();
  try {
    const reply = await client.request(command === 'discover' ? 'rpc.discover' : method, params);
    console.log(JSON.stringify(reply, null, 2));
    if (reply.error) process.exitCode = 1;
  } finally {
    client.close();
  }
}
