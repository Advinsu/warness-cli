// 运行事件拉取 (`events.read`) 与实时订阅 (`events.subscribe` / `events.unsubscribe`) 处理器。
import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import type { StoredEvent } from '../../store/db.ts';
import {
  EVENT_NOTIFICATION_METHOD,
  eventItem,
  eventNotificationParams,
  Fault,
  id,
  paging,
  type RpcContext
} from '../types.ts';

const REPLAY_PAGE_SIZE = 100;

export function registerEventHandlers(ctx: RpcContext) {
  const { db, onEvent, subscriptions, add, run } = ctx;

  add('events.read', z.strictObject({ runId: id, ...paging }), z.array(eventItem), p => {
    run(p.runId);
    return db.prepare('SELECT cursor, runId, kind, data FROM events WHERE runId=? AND cursor>? ORDER BY cursor LIMIT ?')
      .all(p.runId, p.afterCursor, p.limit)
      .map(row => ({ cursor: Number(row.cursor), runId: String(row.runId), kind: String(row.kind), data: JSON.parse(String(row.data)) }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('events.subscribe',
    z.strictObject({ runId: id, afterCursor: z.number().int().nonnegative().default(0) }),
    z.strictObject({ subscriptionId: id }),
    (p, conn) => {
      if (!conn) throw new Fault(-32014, 'SUBSCRIPTION_UNSUPPORTED');
      run(p.runId);
      const subscriptionId = randomUUID();
      let active = true;
      let replaying = true;
      let lastSentCursor = p.afterCursor;
      const buffer: StoredEvent[] = [];

      let removeListener = () => {};
      let removeClose = () => {};
      function cleanup() {
        if (!active) return;
        active = false;
        buffer.length = 0;
        removeListener();
        removeClose();
        subscriptions.delete(subscriptionId);
      }

      function deliver(item: StoredEvent) {
        if (!active || item.cursor <= lastSentCursor) return;
        lastSentCursor = item.cursor;
        const ok = conn.notify(EVENT_NOTIFICATION_METHOD, {
          runId: item.runId,
          subscriptionId,
          cursor: item.cursor,
          kind: item.kind,
          data: item.data
        });
        if (!ok) cleanup();
      }

      // 先注册内存监听器并锁定当前数据库高水位，再在微任务中分页回放历史事件，最后刷出期间缓冲的实时事件；
      // 配合 deliver 的 lastSentCursor 去重，保证历史与实时无缝衔接且严格递增不丢不重。
      removeListener = onEvent(item => {
        if (!active || item.runId !== p.runId) return;
        if (replaying) buffer.push(item);
        else deliver(item);
      });
      removeClose = conn.onClose(cleanup);
      subscriptions.set(subscriptionId, { conn, cleanup });

      const watermarkRow = db.prepare('SELECT COALESCE(MAX(cursor), 0) AS maxCursor FROM events WHERE runId=?').get(p.runId) as { maxCursor: number };
      const highWatermark = Number(watermarkRow.maxCursor);

      queueMicrotask(() => {
        if (!active) return;
        let cursor = p.afterCursor;
        while (active && cursor < highWatermark) {
          const rows = db.prepare('SELECT cursor, runId, kind, data FROM events WHERE runId=? AND cursor>? AND cursor<=? ORDER BY cursor LIMIT ?')
            .all(p.runId, cursor, highWatermark, REPLAY_PAGE_SIZE);
          if (!rows.length) break;
          for (const row of rows) {
            cursor = Number(row.cursor);
            deliver({
              cursor,
              runId: String(row.runId),
              kind: String(row.kind),
              data: JSON.parse(String(row.data))
            });
            if (!active) return;
          }
        }
        if (!active) return;
        while (active && buffer.length) {
          buffer.sort((a, b) => a.cursor - b.cursor);
          const queued = buffer.splice(0, buffer.length);
          for (const item of queued) {
            deliver(item);
            if (!active) return;
          }
        }
        replaying = false;
      });

      return { subscriptionId };
    },
    {
      errors: [
        { code: -32004, message: 'NOT_FOUND' },
        { code: -32014, message: 'SUBSCRIPTION_UNSUPPORTED' }
      ],
      notification: { method: EVENT_NOTIFICATION_METHOD, params: eventNotificationParams }
    }
  );

  add('events.unsubscribe',
    z.strictObject({ subscriptionId: id }),
    z.strictObject({ unsubscribed: z.boolean() }),
    (p, conn) => {
      if (!conn) throw new Fault(-32014, 'SUBSCRIPTION_UNSUPPORTED');
      const entry = subscriptions.get(p.subscriptionId);
      if (!entry || entry.conn !== conn) return { unsubscribed: false };
      entry.cleanup();
      return { unsubscribed: true };
    },
    { errors: [{ code: -32014, message: 'SUBSCRIPTION_UNSUPPORTED' }] }
  );
}
