// CLI 传输适配层：优先复用后台 RPC 守护进程，无守护进程时无缝回退到进程内嵌引擎。
import { mkdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import {
  EVENT_NOTIFICATION_METHOD,
  RpcClient,
  type RpcReply,
  type RunEventNotification
} from '../rpc/client.ts';
import { createService, type ConnectionContext } from '../rpc/service.ts';
import { endpoint } from './shared.ts';

export interface CliTransport {
  mode: 'daemon' | 'embedded';
  home: string;
  request: (method: string, params?: unknown) => Promise<RpcReply>;
  subscribeRun: (
    runId: string,
    afterCursor: number,
    onEvent: (ev: RunEventNotification) => void
  ) => Promise<{ subscriptionId: string; lastCursor: () => number; unsubscribe: () => Promise<void> }>;
  close: () => void;
}

export function resolveWarnessHome(): string {
  const home = process.env.WARNESS_HOME ?? join(homedir(), '.warness');
  mkdirSync(home, { recursive: true, mode: 0o700 });
  return home;
}

function createEmbeddedTransport(home: string): CliTransport {
  const dispatch = createService(home);
  const notificationHandlers = new Set<(method: string, params: unknown) => void>();
  const closeCleanups = new Set<() => void>();
  let nextId = 1;
  let closed = false;

  const conn: ConnectionContext = {
    notify(method, params) {
      if (closed) return false;
      for (const fn of Array.from(notificationHandlers)) {
        try { fn(method, params); } catch {}
      }
      return true;
    },
    onClose(fn) {
      if (closed) {
        try { fn(); } catch {}
        return () => {};
      }
      closeCleanups.add(fn);
      return () => { closeCleanups.delete(fn); };
    }
  };

  async function request(method: string, params: unknown = {}): Promise<RpcReply> {
    const id = nextId++;
    const reply = await dispatch(JSON.stringify({ jsonrpc: '2.0', id, method, params }), conn);
    return reply as RpcReply;
  }

  async function subscribeRun(
    runId: string,
    afterCursor: number,
    onEvent: (ev: RunEventNotification) => void
  ) {
    let subscriptionId: string | null = null;
    let lastCursor = afterCursor;
    // 订阅回包前可能已有同步回放事件触发 notify，先暂存到 early 队列，拿到 subscriptionId 后按 cursor 排序补发
    const early: RunEventNotification[] = [];

    const dispatchEvent = (ev: RunEventNotification) => {
      if (ev.cursor <= lastCursor) return;
      lastCursor = ev.cursor;
      onEvent(ev);
    };

    const handler = (method: string, params: unknown) => {
      if (method !== EVENT_NOTIFICATION_METHOD || !params || typeof params !== 'object') return;
      const ev = params as RunEventNotification;
      if (ev.runId !== runId || typeof ev.cursor !== 'number') return;
      if (!subscriptionId) {
        early.push(ev);
        return;
      }
      if (ev.subscriptionId === subscriptionId) dispatchEvent(ev);
    };
    notificationHandlers.add(handler);

    const reply = await request('events.subscribe', { runId, afterCursor });
    if (reply.error) {
      notificationHandlers.delete(handler);
      throw new Error(reply.error.message);
    }
    subscriptionId = (reply.result as { subscriptionId: string }).subscriptionId;
    early.sort((a, b) => a.cursor - b.cursor);
    for (const ev of early) {
      if (ev.subscriptionId === subscriptionId) dispatchEvent(ev);
    }
    early.length = 0;

    return {
      subscriptionId,
      lastCursor: () => lastCursor,
      unsubscribe: async () => {
        notificationHandlers.delete(handler);
        if (!closed) {
          try { await request('events.unsubscribe', { subscriptionId }); } catch {}
        }
      }
    };
  }

  return {
    mode: 'embedded',
    home,
    request,
    subscribeRun,
    close() {
      if (closed) return;
      closed = true;
      for (const fn of Array.from(closeCleanups)) {
        try { fn(); } catch {}
      }
      closeCleanups.clear();
      notificationHandlers.clear();
      dispatch.shutdown();
    }
  };
}

/**
 * Connects to an active `warness serve` daemon if WARNESS_TOKEN/WARNESS_ENDPOINT is reachable;
 * otherwise transparently starts an embedded in-process engine (Codex CLI style, zero manual setup).
 */
export async function connectCliTransport(): Promise<CliTransport> {
  const home = resolveWarnessHome();
  const envToken = process.env.WARNESS_TOKEN;
  if (envToken) {
    const client = new RpcClient(endpoint, envToken);
    try {
      await client.connect();
      return {
        mode: 'daemon',
        home,
        request: (m, p) => client.request(m, p),
        subscribeRun: (r, a, cb) => client.subscribeRun(r, a, cb),
        close: () => client.close()
      };
    } catch {
      // 显式指定了远端 WARNESS_ENDPOINT 时不再静默回退到本地引擎，避免误操作本地数据
      if (process.env.WARNESS_ENDPOINT) {
        throw new Error(`无法连接到远端 Warness 服务 (${endpoint})，请检查服务是否已启动及 WARNESS_TOKEN 是否一致。`);
      }
    }
  }
  return createEmbeddedTransport(home);
}
