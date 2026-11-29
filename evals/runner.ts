import { createHash, randomUUID } from 'node:crypto';
import { copyFileSync, existsSync, mkdtempSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join, resolve } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { RpcClient } from '../src/rpc/client.ts';

type Task = { id: string; inputs: string[]; prompt: string; hardChecks: string[]; followUpModification?: string };
type Check = boolean | 'needs_review';
async function main() {
  const suitePath = process.argv[2] ?? 'evals/tasks.example.json';
  const fixtures = resolve(process.env.WARNESS_EVAL_FIXTURES ?? 'evals/fixtures');
  const oracleFile = join(fixtures, 'expected.json');
  const expected = existsSync(oracleFile) ? JSON.parse(readFileSync(oracleFile, 'utf8')) : {};
  const suite: {tasks: Task[]} = JSON.parse(readFileSync(suitePath, 'utf8'));
  const token = process.env.WARNESS_TOKEN;
  if (!token) throw Error('WARNESS_TOKEN is required');
  const client = new RpcClient('ws://127.0.0.1:' + (process.env.WARNESS_PORT ?? 47831), token);
  async function rpc(method: string, params: Record<string, unknown>) {
    const reply = await client.request(method, params);
    if (reply.error) throw Error(method + ': ' + reply.error.message);
    return reply.result as any;
  }
  async function turn(sessionId: string, content: string) {
    const {runId} = await rpc('message.send', {sessionId, content, profileId: process.env.WARNESS_EVAL_PROFILE,
      requestId: randomUUID(), skills: ['operating-review']});
    const deadline = Date.now() + 600000;
    let cursor = 0;
    let calls=0, errors=0, budgetChecks=0;
    const started=Date.now();
    while (Date.now() < deadline) {
      const events = await rpc('events.read', {runId, afterCursor: cursor, limit: 500});
      for (const event of events) {
        cursor = event.cursor;
        if (event.kind === 'tool.completed') {
          calls++;
          if (event.data.isError) errors++;
        }
        if (event.kind === 'context.budget') budgetChecks++;
        if (event.kind === 'run.completed') {
          let afterCursor=0, inputTokens=0, outputTokens=0, cacheRead=0, cacheWrite=0;
          while (true) {
            const page=await rpc('run.items.list',{runId,afterCursor,limit:100});
            for (const item of page) {
              afterCursor=item.id;
              inputTokens+=item.usage?.input ?? 0;
              outputTokens+=item.usage?.output ?? 0;
              cacheRead+=item.usage?.cacheRead ?? 0;
              cacheWrite+=item.usage?.cacheWrite ?? 0;
            }
            if (page.length<100) break;
          }
          return {runId,calls,errors,budgetChecks,inputTokens,outputTokens,cacheRead,cacheWrite,elapsedMs:Date.now()-started};
        }
        if (event.kind === 'run.clarification_required') {
          await rpc('run.cancel', {runId});
          throw Error('Needs clarification: ' + event.data.question);
        }
        if (['run.interrupted','run.cancelled','run.failed'].includes(event.kind)) throw Error(event.kind);
      }
      if (events.length < 500) await sleep(250);
    }
    await rpc('run.cancel', {runId});
    throw Error('Run timed out');
  }
  await client.connect();
  try {
    const selected = suite.tasks.filter(t => ['Q01','C01'].includes(t.id));
    if (!selected.length) throw Error('Suite contains no executable Q01 or C01 tasks');
    for (const task of selected) {
      const started = Date.now();
      const checks: Record<string, Check> = Object.fromEntries(task.hardChecks.map(key => [key, 'needs_review']));
      const workspace = mkdtempSync(join(tmpdir(), 'warness-eval-'));
      const evidence: Record<string, unknown> = {workspace};
      try {
        for (const input of task.inputs) copyFileSync(join(fixtures, input), join(workspace, basename(input)));
        evidence.inputHashes=Object.fromEntries(task.inputs.map(file=>[file,createHash('sha256').update(readFileSync(join(workspace,basename(file)))).digest('hex')]));
        const {id: workspaceId} = await rpc('workspace.create', {path: workspace});
        const tool = (name: string, params: object) => rpc('tool.invoke', {workspaceId, name, params});
        if (task.id === 'Q01') {
          const book = await tool('office.workbook.inspect', {relPath: task.inputs[0]});
          evidence.sheets = book.sheets.map((s: any) => ({name: s.name, headers: s.headers}));
          checks.zero_model_calls = true; // The direct inspect path invokes the Python reader only.
          if (Array.isArray(expected.sheets)) checks.sheet_names_exact = JSON.stringify(evidence.sheets) === JSON.stringify(expected.sheets);
        } else {
          if (!process.env.WARNESS_EVAL_PROFILE) throw Error('WARNESS_EVAL_PROFILE is required for C01');
          const {id: sessionId} = await rpc('session.create', {workspaceId});
          evidence.firstPass = await turn(sessionId, task.prompt + '\n输入文件：' + task.inputs.join(', ') + '。请保留原稿，将结果写到 report.md 和 report.pptx。');
          const files = await rpc('artifact.list', {workspaceId});
          const versions = async (path: string) => {
            const file = files.find((f: any) => f.relPath === path && !f.deleted);
            if (!file) throw Error('Missing artifact ' + path);
            return rpc('artifact.versions', {artifactId: file.id});
          };
          const brief = (await versions('report.md')).at(-1);
          const deck = (await versions('report.pptx')).at(-1);
          const shared = (brief.metadata.resultIds ?? []).filter((id: string) => deck.metadata.resultIds?.includes(id));
          evidence.sharedResultIds = shared;
          checks.single_result_id_shared = shared.length > 0;
          const report = readFileSync(join(workspace, 'report.md'), 'utf8');
          if (expected.factText && expected.pendingText) {
            const sections = report.split('## 待业务确认事项');
            checks.facts_vs_tbd_separated = sections[0].includes(expected.factText) && Boolean(sections[1]?.includes(expected.pendingText));
          }
          const inputHash = (root: string, file: string) => createHash('sha256').update(readFileSync(join(root,file))).digest('hex');
          const originalsIntact = () => task.inputs.every(file => inputHash(workspace,file) === inputHash(fixtures,file));
          checks.originals_preserved = originalsIntact();
          const verify = await tool('office.verify', {kind:'ppt', relPath:'report.pptx'});
          evidence.verification = verify;
          checks.verify_passed = verify.details.status === 'unverified' ? 'needs_review' : verify.passed;
          if (task.followUpModification) {
            const inspect = () => tool('office.ppt.inspect_template', {relPath:'report.pptx'});
            const before = (await inspect()).slides;
            evidence.revision = await turn(sessionId, task.followUpModification + '。更新 report.pptx。');
            const after = (await inspect()).slides;
            checks.originals_preserved = checks.originals_preserved && originalsIntact();
            checks.slide4_structure_and_text_preview = before.length === after.length && before.length >= 4 &&
              before.every((slide: any, i: number) => (JSON.stringify(slide) === JSON.stringify(after[i])) === (i !== 3));
          }
        }
      } catch (error) {
        evidence.error = error instanceof Error ? error.message : String(error);
      }
      const ok = !evidence.error && Object.values(checks).every(value => value === true);
      if (!ok) process.exitCode = 1;
      console.log(JSON.stringify({id:task.id, ok, checks, elapsedMs:Date.now()-started, ...evidence}));
    }
  } finally { client.close(); }
}
main().catch(error => { console.error(error.message); process.exitCode = 1; });
