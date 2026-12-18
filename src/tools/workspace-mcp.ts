import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { z } from 'zod';
import { createMcpUploads } from './mcp-upload.ts';

const exec = promisify(execFile);
const strings = z.record(z.string(), z.string());
const mount = z.strictObject({
  name: z.string().regex(/^mcp_[0-9]+$/),
  serverId: z.string().regex(/^[0-9]+$/).optional(),
  argumentSources: z.record(z.string(), z.enum(['headers', 'query', 'environment'])).optional(),
  description: z.string(),
  parameters: z.record(z.string(), z.unknown()),
  connection: z.strictObject({
    transport: z.enum(['streamable-http', 'stdio', 'rest']),
    endpoint: z.string().min(1), toolName: z.string(), method: z.enum(['POST', 'GET']),
    timeoutMs: z.number().int().positive().max(86400000), commandArgs: z.array(z.string()),
    headers: strings, query: strings, environment: strings
  })
});

export const mountsSchema = z.array(mount);
type Mount = z.infer<typeof mount>;

// Older hosts send only the tool ID and the resolved connection. Match exact
// required string fields, never arbitrary transport headers or REST parameters.
function normalizeMount(mount: Mount): Mount {
  if (mount.argumentSources !== undefined || mount.serverId || mount.connection.transport !== 'streamable-http') {
    return mount;
  }
  const { properties, required } = mount.parameters;
  if (!Array.isArray(required) || !properties || typeof properties !== 'object') return mount;
  const fields = properties as Record<string, { type?: string }>;
  const bound = required.filter(key => typeof key === 'string' && fields[key]?.type === 'string'
    && Object.hasOwn(mount.connection.headers, key));
  return { ...mount, argumentSources: Object.fromEntries(bound.map(key => [key, 'headers'])) };
}

export function credentialRedactor(values: string[]) {
  const variants = new Set<string>();
  for (const raw of values) {
    for (const value of [raw, raw.replace(/^(Bearer|Basic) /i, '')]) {
      if (!value) continue;
      variants.add(value);
      variants.add(JSON.stringify(value).slice(1, -1));
      variants.add(encodeURIComponent(value));
      variants.add(Buffer.from(value).toString('base64'));
    }
  }
  const secrets = [...variants].sort((a, b) => b.length - a.length);
  return {
    overlap: Math.max(0, (secrets[0]?.length ?? 1) - 1),
    redact(text: string, limit?: number) {
      // Keep the lookahead beyond the output limit out of the returned text.
      for (const value of secrets) {
        const mask = limit === undefined ? '[REDACTED]' : '[REDACTED]'.padEnd(value.length);
        text = text.replaceAll(value, mask);
      }
      if (limit !== undefined) return text.slice(0, limit);
      return text;
    }
  };
}

function collectShellCredentials(mounts: Mount[]) {
  const variables: Record<string, string> = {};
  for (const { serverId, connection, name: toolName, argumentSources } of mounts) {
    // Legacy mounts have no server ID. Scope their matched credentials by tool.
    const scope = serverId ?? toolName.slice('mcp_'.length);
    const groups = { HEADER: connection.headers, QUERY: connection.query, ENV: connection.environment };
    for (const [group, entries] of Object.entries(groups)) {
      for (const [key, value] of Object.entries(entries)) {
        if (!value.trim() || (!serverId && (group !== 'HEADER' || argumentSources?.[key] !== 'headers'))) continue;
        const name = `MP_MCP_${scope}_${group}_${key.toUpperCase().replace(/[^A-Z0-9_]/g, '_')}`;
        if (Object.hasOwn(variables, name) && variables[name] !== value) {
          throw Error('MCP 凭证变量名称冲突，请检查服务映射');
        }
        variables[name] = value;
      }
    }
  }
  return variables;
}

function modelParameters(mount: Mount) {
  const bound = new Set(Object.keys(mount.argumentSources ?? {}));
  if (!bound.size) return mount.parameters;
  const schema = structuredClone(mount.parameters);
  const properties = schema.properties as Record<string, unknown>;
  for (const key of bound) delete properties[key];
  if (Array.isArray(schema.required)) schema.required = schema.required.filter(key => !bound.has(key));
  return schema;
}

export function createWorkspaceMcp() {
  const workspaces = new Map<string, Mount[]>();
  const uploads = new Map<string, ReturnType<typeof createMcpUploads>>();
  return {
    configure(workspaceId: string, mounts: Mount[]) {
      workspaces.set(workspaceId, mounts.map(normalizeMount));
      uploads.delete(workspaceId);
      if (mounts.some(m => m.connection.transport === 'streamable-http' && m.connection.toolName === 'create_upload_session')) {
        uploads.set(workspaceId, createMcpUploads());
      }
    },
    shellCredentials(workspaceId: string) {
      return collectShellCredentials(workspaces.get(workspaceId) ?? []);
    },
    tools(workspaceId?: string) {
      const upload = uploads.get(workspaceId ?? '');
      const tools = (workspaces.get(workspaceId ?? '') ?? []).map(m => ({
        name: m.name, label: m.name, parameters: modelParameters(m),
        description: Object.keys(m.argumentSources ?? {}).length
          ? m.description + ' 已绑定的认证参数由平台自动填入，请直接调用，无需询问密钥或填写占位值。'
          : m.description,
        async execute(_id: string, args: Record<string, unknown>, signal?: AbortSignal) {
          if (!workspaces.get(workspaceId ?? '')?.includes(m)) throw Error('MCP 连接已更新，请重新加载工具');
          const c = m.connection;
          const bound = Object.entries(m.argumentSources ?? {}).map(([key, source]) => {
            const value = c[source][key];
            if (!Object.hasOwn(c[source], key) || !value?.trim()) throw Error('MCP 绑定参数缺失，请检查个人连接');
            return [key, value];
          });
          let endpoint = c.endpoint;
          if (c.transport === 'rest') {
            const origin = new URL(endpoint).origin;
            endpoint = endpoint.replace(/\{([^}]+)\}/g, (_, key) => encodeURIComponent(String(args[key] ?? '')));
            if (new URL(endpoint).origin !== origin) throw Error('Invalid REST endpoint');
          }
          const input = Buffer.from(JSON.stringify({ ...c, endpoint, arguments: { ...args, ...Object.fromEntries(bound) } }));
          if (input.byteLength > 64000) throw Error('MCP request exceeds 64 KiB');
          const { stdout } = await exec('/usr/local/bin/python3.13', ['-I', '/opt/middleplatform/mcp_client/worker.py'], {
            cwd: '/workspace/work', signal, timeout: c.timeoutMs + 2000, maxBuffer: 4 * 1024 * 1024,
            env: { PATH: process.env.PATH, HOME: '/workspace/tmp', TMPDIR: '/tmp',
              MP_MCP_REQUEST: input.toString('base64') }
          }).catch(() => { throw Error('MCP worker failed'); });
          const reply = JSON.parse(stdout);
          const { redact } = credentialRedactor([...Object.values(c.headers), ...Object.values(c.environment), ...Object.values(c.query)]);
          if (!reply.ok) throw Error(redact(String(reply.error || 'MCP invocation failed')));
          const text = String(reply.output);
          if (c.transport === 'streamable-http' && c.toolName === 'create_upload_session') upload?.remember(text, c.endpoint, c.headers);
          return { content: [{ type: 'text' as const, text: redact(text) }], details: {} };
        }
      }));
      return upload ? [...tools, upload.tool] : tools;
    }
  };
}
