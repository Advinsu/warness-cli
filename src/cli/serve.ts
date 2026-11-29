// JSON-RPC 服务端承载层：支持 WebSocket 守护进程 (`serve`) 与标准输入输出管道 (`stdio`) 两种传输模式。
import { timingSafeEqual } from 'node:crypto';
import { mkdirSync } from 'node:fs';
import { createServer } from 'node:http';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import lockfile from 'proper-lockfile';
import WebSocket, { WebSocketServer } from 'ws';
import { createService, type ConnectionContext } from '../rpc/service.ts';
import { digest, endpoint, host, maxWsBufferedBytes, port, token } from './shared.ts';

function createConnection(sendNotification: (text: string) => boolean): {
  context: ConnectionContext;
  close: () => void;
} {
  const cleanups = new Set<() => void>();
  let closed = false;
  function close() {
    if (closed) return;
    closed = true;
    for (const fn of Array.from(cleanups)) {
      try { fn(); } catch {}
    }
    cleanups.clear();
  }
  const context: ConnectionContext = {
    notify(method, params) {
      if (closed) return false;
      const ok = sendNotification(JSON.stringify({ jsonrpc: '2.0', method, params }));
      if (!ok) close();
      return ok;
    },
    onClose(fn) {
      if (closed) {
        try { fn(); } catch {}
        return () => {};
      }
      cleanups.add(fn);
      return () => { cleanups.delete(fn); };
    }
  };
  return { context, close };
}

export async function serve(mode: string) {
  const expected = mode === 'serve' ? digest('Bearer ' + token()) : undefined;
  const home = process.env.WARNESS_HOME ?? join(homedir(), '.warness');
  mkdirSync(home, { recursive: true, mode: 0o700 });
  // 对数据目录加排他锁，防止多实例并发写入同一 SQLite 库和密钥状态
  await lockfile.lock(home, {
    stale: 10_000,
    retries: { retries: 12, factor: 1, minTimeout: 1000, maxTimeout: 1000 }
  });
  const dispatch = createService(home);

  async function receive(raw: string, send: (text: string) => void, conn: ConnectionContext) {
    const response = await dispatch(raw, conn);
    if (response !== undefined) send(JSON.stringify(response));
  }

  if (mode === 'stdio') {
    const { context, close } = createConnection(text => {
      if (process.stdout.destroyed || process.stdout.writableEnded) return false;
      process.stdout.write(text + '\n');
      return true;
    });
    try {
      for await (const line of createInterface({ input: process.stdin, crlfDelay: Infinity })) {
        if (!line.trim()) continue;
        await receive(line, text => process.stdout.write(text + '\n'), context);
      }
    } finally {
      close();
      dispatch.shutdown();
    }
    return;
  }

  const server = createServer((_req, res) => { res.writeHead(404).end(); });
  const ws = new WebSocketServer({ noServer: true, maxPayload: 1024 * 1024 });
  server.on('upgrade', (req, socket, head) => {
    // 双方先做 SHA-256 定长摘要再做常量时间比较，避免 Bearer Token 长度泄露和时序侧信道
    if (!expected || !timingSafeEqual(expected, digest(req.headers.authorization ?? ''))) {
      socket.end('HTTP/1.1 401 Unauthorized\r\nConnection: close\r\n\r\n');
      return;
    }
    ws.handleUpgrade(req, socket, head, client => {
      const { context, close } = createConnection(text => {
        if (client.readyState !== WebSocket.OPEN) return false;
        // 慢客户端背压保护：积压超阈值时主动断开，防止事件流撑爆服务端内存
        if (client.bufferedAmount > maxWsBufferedBytes) {
          client.close(1008, 'SLOW_CLIENT');
          return false;
        }
        client.send(text);
        return true;
      });
      client.on('close', close);
      client.on('error', () => { close(); client.terminate(); });
      client.on('message', data => {
        void receive(data.toString(), text => {
          if (client.readyState === WebSocket.OPEN) client.send(text);
        }, context);
      });
    });
  });
  server.listen(port, host, () => console.error('Warness RPC ' + endpoint));
}
