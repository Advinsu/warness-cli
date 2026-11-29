// JSON-RPC 2.0 服务总装与请求分发器：挂载各类 handler、统一错误映射并管理后台运行态生命周期。
import { z } from 'zod';
import { openStore } from '../store/db.ts';
import { ArtifactError, createArtifactManager } from '../store/organize.ts';
import { OfficeWorkerClient, OfficeWorkerError } from '../tools/office/worker-client.ts';
import { createToolRegistry, ToolError } from '../tools/registry.ts';
import { registerArtifactAndToolHandlers } from './handlers/artifact.ts';
import { registerContextHandlers } from './handlers/context.ts';
import { registerEventHandlers } from './handlers/events.ts';
import { registerRollbackHandlers } from './handlers/rollback.ts';
import { registerRunHandlers } from './handlers/run.ts';
import { registerWorkspaceAndModelHandlers } from './handlers/workspace.ts';
import {
  anyObject,
  createLookupHelpers,
  empty,
  errorCatalog,
  EVENT_NOTIFICATION_METHOD,
  eventKind,
  eventNotificationParams,
  Fault,
  type AddMethodFn,
  type ConnectionContext,
  type MethodDef,
  type RpcContext
} from './types.ts';

export { EVENT_NOTIFICATION_METHOD, Fault, type ConnectionContext };

function failure(id: unknown, code: number, message: string, data?: unknown) {
  return { jsonrpc: '2.0', id, error: { code, message, data } };
}

export function createService(home: string) {
  const { db, event, atomic, onEvent, schemaVersion } = openStore(home);
  const artifacts = createArtifactManager(home, db, atomic);
  const officeWorker = new OfficeWorkerClient();
  const toolRegistry = createToolRegistry({ db, artifacts, officeWorker });

  const secrets = new Map<string, string>();
  const running = new Map<string, AbortController>();
  const pendingClarifications = new Map<string, { resolve: (answer: string) => void; reject: (error: Error) => void }>();
  const subscriptions = new Map<string, { conn: ConnectionContext; cleanup: () => void }>();
  const methods = new Map<string, MethodDef>();

  const add: AddMethodFn = (name, schema, resultSchema, handler, meta = {}) => {
    methods.set(name, {
      schema,
      resultSchema,
      errors: meta.errors ?? [],
      notification: meta.notification,
      invoke: (params, conn) => handler(schema.parse(params), conn)
    });
  };

  const lookups = createLookupHelpers(db, atomic, secrets);
  const ctx: RpcContext = {
    db,
    atomic,
    event,
    onEvent,
    schemaVersion,
    artifacts,
    officeWorker,
    toolRegistry,
    secrets,
    running,
    pendingClarifications,
    subscriptions,
    add,
    ...lookups
  };

  add('system.initialize', empty, z.strictObject({
    name: z.string(),
    protocolVersion: z.string(),
    schemaVersion: z.number().int().positive(),
    modelProtocols: z.array(z.string()),
    eventKinds: z.array(eventKind),
    notifications: z.array(z.strictObject({ method: z.string(), params: anyObject })),
    errors: z.array(z.strictObject({ code: z.number().int(), message: z.string() }))
  }), () => ({
    name: 'warness',
    protocolVersion: '1.0',
    schemaVersion: schemaVersion(),
    modelProtocols: ['openai-completions'],
    eventKinds: eventKind.options,
    notifications: [{ method: EVENT_NOTIFICATION_METHOD, params: z.toJSONSchema(eventNotificationParams, { io: 'output' }) }],
    errors: [...errorCatalog]
  }));

  add('rpc.discover', empty, z.array(z.strictObject({
    name: z.string(),
    params: anyObject,
    result: anyObject,
    errors: z.array(z.strictObject({ code: z.number().int(), message: z.string() })),
    notification: z.strictObject({ method: z.string(), params: anyObject }).optional()
  })), () => Array.from(methods, ([name, m]) => ({
    name,
    params: z.toJSONSchema(m.schema, { io: 'input' }),
    result: z.toJSONSchema(m.resultSchema, { io: 'output' }),
    errors: [...m.errors],
    ...(m.notification ? { notification: { method: m.notification.method, params: z.toJSONSchema(m.notification.params, { io: 'output' }) } } : {})
  })));

  registerWorkspaceAndModelHandlers(ctx);
  registerRollbackHandlers(ctx);
  registerContextHandlers(ctx);
  registerRunHandlers(ctx);
  registerEventHandlers(ctx);
  registerArtifactAndToolHandlers(ctx);

  process.once('exit', () => officeWorker.shutdown());

  async function dispatch(raw: string, conn?: ConnectionContext): Promise<unknown> {
    let input: unknown;
    try { input = JSON.parse(raw); } catch { return failure(null, -32700, 'PARSE_ERROR'); }

    async function one(req: any) {
      if (
        !req || req.jsonrpc !== '2.0' || typeof req.method !== 'string' ||
        (![undefined, null].includes(req.id) && !['string', 'number'].includes(typeof req.id))
      ) {
        return failure(null, -32600, 'INVALID_REQUEST');
      }
      // JSON-RPC 2.0 约定：无 id 的帧为 Notification，执行后不返回任何响应
      const reply = (value: unknown) => (req.id === undefined ? undefined : value);
      try {
        const method = methods.get(req.method);
        if (!method) throw new Fault(-32601, 'METHOD_NOT_FOUND');
        const result = await method.invoke(req.params === undefined ? {} : req.params, conn);
        return reply({ jsonrpc: '2.0', id: req.id, result });
      } catch (error) {
        if (error instanceof z.ZodError) {
          return reply(failure(req.id, -32602, 'INVALID_PARAMS', error.issues.map(i => ({ path: i.path, code: i.code }))));
        }
        if (error instanceof Fault || error instanceof ArtifactError || error instanceof ToolError) {
          return reply(failure(req.id, error.code, error.message, error.data));
        }
        if (error instanceof OfficeWorkerError) {
          return reply(failure(req.id, error.code, error.message));
        }
        return reply(failure(req.id, -32603, 'INTERNAL_ERROR'));
      }
    }

    if (!Array.isArray(input)) return one(input);
    if (!input.length) return failure(null, -32600, 'INVALID_REQUEST');
    const replies = (await Promise.all(input.map(one))).filter(r => r !== undefined);
    return replies.length ? replies : undefined;
  }

  return Object.assign(dispatch, {
    shutdown() {
      for (const controller of running.values()) controller.abort();
      officeWorker.shutdown();
    }
  });
}
