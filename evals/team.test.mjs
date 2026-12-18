// node --experimental-test-module-mocks --test evals/team.test.mjs
import { test, mock } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import * as runner from '../src/runtime/agent-runner.ts';
import { eventItem } from '../src/rpc/types.ts';

test('native team sessions, tool isolation, inbox, replies and cancellation', { timeout: 12000 }, async () => {
  const home = mkdtempSync(join(tmpdir(), 'warness-team-'));
  const path = join(home, 'work');
  mkdirSync(path);
  const live = new Map();
  const answers = new Map();
  const generate = async (profile, key, history, content, signal, delta, options) => {
    const reply = Promise.withResolvers();
    signal.addEventListener('abort', () => reply.reject(Error('cancelled')), {once:true});
    live.set(profile.id, Object.fromEntries(options.tools.map(t => [t.name, t])));
    answers.set(profile.id, reply);
    return reply.promise;
  };
  mock.module('../src/runtime/agent-runner.ts', { namedExports: { ...runner, generate } });
  const { createService } = await import('../src/rpc/service.ts');
  const rpc = createService(home);
  async function call(method, params) {
    const r = await rpc(JSON.stringify({jsonrpc:'2.0',id:1,method,params}));
    if (r.error) throw Error(method + JSON.stringify(r.error));
    return r.result;
  }
  async function tool(profile, name, args) {
    const r = await live.get(profile)[name].execute(crypto.randomUUID(),args);
    return JSON.parse(r.content[0].text);
  }
  try {
    const workspaceId = (await call('workspace.create',{path})).id;
    const members = [];
    for(const id of ['leader','1','2']) {
      await call('model.configure',{id,protocol:'openai-completions',modelId:'fixture',apiKey:'mock',
        baseUrl:'http://127.0.0.1:1',contextWindow:64000,maxTokens:4096});
      const title = id === 'leader' ? id : 'team:' + members[0].sessionId + ':' + id;
      const sessionId = (await call('session.create',{workspaceId,title})).id;
      members.push({sessionId,profileId:id,agentId:id,name:id,writable:id==='2',skills:[],instructions:''});
      if (id !== 'leader') await call('session.configureMcp',{sessionId,tools:[{
        name:'mcp_'+id,description:'example',parameters:{type:'object',properties:{}},
        connection:{transport:'rest',endpoint:'http://127.0.0.1:1',toolName:'test',method:'GET',timeoutMs:500,
          commandArgs:[],headers:{},query:{},environment:{}}
      }]});
    }
    const {sessionId} = members.shift();
    await call('team.configure',{sessionId,members});
    const send = {sessionId,team:true,profileId:'leader',requestId:'demo',content:'inspect'};
    await assert.rejects(call('message.send',{...send,sessionId:members[0].sessionId}),/USE_TEAM_DISPATCH/);
    const {runId:parent} = await call('message.send',send);
    const launch = tasks => tool('leader','team__spawn_batch',{tasks});
    const tasks = members.map(m=>({agentId:m.agentId,task:'inspect'}));
    await assert.rejects(launch([{agentId:'3',task:'unknown'}]));
    const [a,b] = await launch(tasks);
    await assert.rejects(launch(tasks));
    for(const id of ['1','2']) {
      const tools = live.get(id);
      assert.ok(tools['mcp_'+id]);
      assert.equal(Object.keys(tools).filter(n=>n.startsWith('mcp_')).length,1);
      assert.ok(!tools.team__spawn && !tools.shell && !tools.fs__delete);
    }
    assert.ok(!live.get('1').fs__write);
    const write = relPath => live.get('2').fs__write.execute('write',{relPath,content:'done'});
    await assert.rejects(async()=>write('other.txt'),/MEMBER_WRITE/);
    await write('members/'+b.runId+'/result.txt');
    await call('team.message',{parent,runId:a.runId,text:'more'});
    assert.deepEqual(await tool('1','team__inbox',{}),['more']);
    await call('team.cancel',{parent,runId:b.runId});
    answers.get('1').resolve({role:'assistant',content:[{type:'text',text:'ready'}]});
    const results = await tool('leader','team__wait',{runIds:[a.runId,b.runId]});
    assert.equal(results[0].result,'ready');
    assert.equal(results[1].status,'cancelled');
    const [c] = await launch([tasks[0]]);
    await call('run.cancel',{runId:parent});
    await sleep(80);
    assert.equal((await call('run.get',{runId:c.runId})).status,'cancelled');
    const events = await call('events.read',{runId:parent});
    for (const e of events) eventItem.parse(e);
    assert.ok(events.some(e=>e.kind==='team.member.completed'));
    assert.ok(events.some(e=>e.kind==='team.member.cancelled'));
  } finally { rpc.shutdown(); }
});
