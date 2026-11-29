// WebSocket JSON-RPC 2.0 客户端：负责鉴权建连、请求响应匹配以及按 cursor 去重的事件订阅。
import WebSocket from 'ws';

export const EVENT_NOTIFICATION_METHOD = 'events.notification';

export interface RpcReply {
  jsonrpc: '2.0';
  id: number | string | null;
  result?: unknown;
  error?: { code: number; message: string; data?: unknown };
}

export interface RunEventNotification {
  runId: string;
  subscriptionId: string;
  cursor: number;
  kind: string;
  data: Record<string, unknown>;
}

export const TERMINAL_EVENT_KINDS = new Set([
  'run.completed',
  'run.cancelled',
  'run.failed',
  'run.interrupted'
]);

export class RpcClient {
  endpoint: string;
  token: string;
  ws: WebSocket | null = null;
  nextId = 1;
  pending = new Map<number, { resolve: (reply: RpcReply) => void; reject: (error: Error) => void }>();
  notificationHandlers = new Set<(method: string, params: unknown) => void>();
  closeHandlers = new Set<(code: number, reason: string) => void>();

  constructor(endpoint: string, token: string) {
    this.endpoint = endpoint;
    this.token = token;
  }

  async connect(): Promise<void> {
    if (this.ws && this.ws.readyState === WebSocket.OPEN) return;
    const ws = new WebSocket(this.endpoint, { headers: { Authorization: 'Bearer ' + this.token } });
    this.ws = ws;
    await new Promise<void>((resolve, reject) => {
      const onError = (error: Error) => { ws.off('open', onOpen); reject(error); };
      const onOpen = () => { ws.off('error', onError); resolve(); };
      ws.once('error', onError);
      ws.once('open', onOpen);
    });
    ws.on('message', data => this.handleRaw(data.toString()));
    ws.on('error', error => this.failPending(error));
    ws.on('close', (code, reason) => {
      this.failPending(new Error('RPC 连接已关闭'));
      const text = reason.toString();
      for (const handler of Array.from(this.closeHandlers)) {
        try { handler(code, text); } catch {}
      }
    });
  }

  private failPending(error: Error) {
    for (const [id, entry] of this.pending) {
      this.pending.delete(id);
      entry.reject(error);
    }
  }

  private handleRaw(raw: string) {
    let parsed: unknown;
    try { parsed = JSON.parse(raw); } catch { return; }
    const messages = Array.isArray(parsed) ? parsed : [parsed];
    for (const msg of messages) {
      if (!msg || typeof msg !== 'object') continue;
      const frame = msg as Record<string, unknown>;
      if (frame.id === undefined && typeof frame.method === 'string') {
        for (const handler of Array.from(this.notificationHandlers)) {
          try { handler(frame.method, frame.params); } catch {}
        }
        continue;
      }
      if (typeof frame.id === 'number') {
        const entry = this.pending.get(frame.id);
        if (entry) {
          this.pending.delete(frame.id);
          entry.resolve(frame as unknown as RpcReply);
        }
      }
    }
  }

  onNotification(handler: (method: string, params: unknown) => void) {
    this.notificationHandlers.add(handler);
    return () => { this.notificationHandlers.delete(handler); };
  }

  onClose(handler: (code: number, reason: string) => void) {
    this.closeHandlers.add(handler);
    return () => { this.closeHandlers.delete(handler); };
  }

  request(method: string, params: unknown = {}): Promise<RpcReply> {
    if (!this.ws || this.ws.readyState !== WebSocket.OPEN) {
      return Promise.reject(new Error('RPC 未连接'));
    }
    const id = this.nextId++;
    return new Promise<RpcReply>((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.ws!.send(JSON.stringify({ jsonrpc: '2.0', id, method, params }), error => {
        if (error) {
          this.pending.delete(id);
          reject(error);
        }
      });
    });
  }

  async subscribeRun(
    runId: string,
    afterCursor: number,
    onEvent: (ev: RunEventNotification) => void
  ): Promise<{ subscriptionId: string; lastCursor: () => number; unsubscribe: () => Promise<void> }> {
    let subscriptionId: string | null = null;
    let lastCursor = afterCursor;
    // 在 `events.subscribe` 响应到达前服务端就会先推送历史回放通知；
    // 先缓存到 early 并在拿到 subscriptionId 后按 cursor 排序去重，避免丢事件或乱序。
    const early: RunEventNotification[] = [];

    const dispatchEvent = (ev: RunEventNotification) => {
      if (ev.cursor <= lastCursor) return;
      lastCursor = ev.cursor;
      onEvent(ev);
    };

    const removeHandler = this.onNotification((method, params) => {
      if (method !== EVENT_NOTIFICATION_METHOD || !params || typeof params !== 'object') return;
      const ev = params as RunEventNotification;
      if (ev.runId !== runId || typeof ev.cursor !== 'number') return;
      if (!subscriptionId) {
        early.push(ev);
        return;
      }
      if (ev.subscriptionId !== subscriptionId) return;
      dispatchEvent(ev);
    });

    const reply = await this.request('events.subscribe', { runId, afterCursor });
    if (reply.error) {
      removeHandler();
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
        removeHandler();
        if (this.ws && this.ws.readyState === WebSocket.OPEN) {
          try { await this.request('events.unsubscribe', { subscriptionId }); } catch {}
        }
      }
    };
  }

  close() {
    if (this.ws && (this.ws.readyState === WebSocket.OPEN || this.ws.readyState === WebSocket.CONNECTING)) {
      this.ws.close();
    }
  }
}
