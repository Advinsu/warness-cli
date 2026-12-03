import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import type { RpcContext } from '../types.ts';

export function registerPublicationReceipts({ db, event, add }: RpcContext) {
  const receipt = z.discriminatedUnion('ok', [
    z.strictObject({ ok: z.literal(true), artifactName: z.string(), downloadUrl: z.string(), fileSize: z.number().int().nonnegative() }),
    z.strictObject({ ok: z.literal(false), error: z.string() })
  ]);
  type Receipt = z.infer<typeof receipt>;
  const waiting = new Map<string, { runId: string; settle: (result: Receipt) => void }>();
  add('workspace.publishReceipt', z.strictObject({ runId: z.string(), requestId: z.uuid(), receipt }),
    z.strictObject({ accepted: z.boolean() }), p => {
      const request = waiting.get(p.requestId);
      if (!request) {
        const acknowledged = db.prepare("SELECT 1 FROM events WHERE runId=? AND kind='workspace.publish_resolved' AND json_extract(data,'$.requestId')=? LIMIT 1")
          .get(p.runId, p.requestId);
        return { accepted: Boolean(acknowledged) };
      }
      if (request.runId !== p.runId) return { accepted: false };
      event(p.runId, 'workspace.publish_resolved', { requestId: p.requestId, ok: p.receipt.ok });
      waiting.delete(p.requestId);
      request.settle(p.receipt);
      return { accepted: true };
    });

  return async (runId: string, path: string, artifactName: string | undefined, signal: AbortSignal) => {
    const requestId = randomUUID();
    const deadline = AbortSignal.any([signal, AbortSignal.timeout(120000)]);
    deadline.throwIfAborted();
    let onAbort: (() => void) | undefined;
    try {
      const result = await new Promise<Receipt>((resolve, reject) => {
        onAbort = () => reject(new Error('Publication cancelled or timed out'));
        deadline.addEventListener('abort', onAbort, { once: true });
        waiting.set(requestId, { runId, settle: resolve });
        event(runId, 'workspace.publish_requested', { requestId, path, artifactName });
      });
      if (!result.ok) throw Error(result.error);
      return result;
    } finally {
      waiting.delete(requestId);
      if (onAbort) deadline.removeEventListener('abort', onAbort);
    }
  };
}
