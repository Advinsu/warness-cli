import { execFile } from 'node:child_process';
import { promisify } from 'node:util';
import { z } from 'zod';
import { createMcpUploads } from './mcp-upload.ts';

const exec = promisify(execFile);
const strings = z.record(z.string(), z.string());
const mount = z.strictObject({
  name: z.string().regex(/^mcp_[0-9]+$/),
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

export function createWorkspaceMcp() {
  const workspaces = new Map<string, Mount[]>();
  const uploads = new Map<string, ReturnType<typeof createMcpUploads>>();
  return {
    configure(workspaceId: string, mounts: Mount[]) {
      workspaces.set(workspaceId, mounts);
      uploads.delete(workspaceId);
      if (mounts.some(m => m.connection.transport === 'streamable-http' && m.connection.toolName === 'create_upload_session')) {
        uploads.set(workspaceId, createMcpUploads());
      }
    },
    tools(workspaceId?: string) {
      const upload = uploads.get(workspaceId ?? '');
      const tools = (workspaces.get(workspaceId ?? '') ?? []).map(m => ({
        name: m.name, label: m.name, description: m.description, parameters: m.parameters,
        async execute(_id: string, args: Record<string, unknown>, signal?: AbortSignal) {
          const c = m.connection;
          let endpoint = c.endpoint;
          if (c.transport === 'rest') {
            const origin = new URL(endpoint).origin;
            endpoint = endpoint.replace(/\{([^}]+)\}/g, (_, key) => encodeURIComponent(String(args[key] ?? '')));
            if (new URL(endpoint).origin !== origin) throw Error('Invalid REST endpoint');
          }
          const input = Buffer.from(JSON.stringify({ ...c, endpoint, arguments: args }));
          if (input.byteLength > 64000) throw Error('MCP request exceeds 64 KiB');
          const { stdout } = await exec('/usr/local/bin/python3.13', ['-I', '/opt/middleplatform/mcp_client/worker.py'], {
            cwd: '/workspace/work', signal, timeout: c.timeoutMs + 2000, maxBuffer: 4 * 1024 * 1024,
            env: { PATH: process.env.PATH, HOME: '/workspace/tmp', TMPDIR: '/tmp',
              MP_MCP_REQUEST: input.toString('base64') }
          }).catch(() => { throw Error('MCP worker failed'); });
          const reply = JSON.parse(stdout);
          if (!reply.ok) throw Error(reply.error || 'MCP invocation failed');
          let text = String(reply.output);
          if (c.transport === 'streamable-http' && c.toolName === 'create_upload_session') upload?.remember(text, c.endpoint, c.headers);
          for (const secret of [...Object.values(c.headers), ...Object.values(c.environment), ...Object.values(c.query)]) {
            for (const value of [secret, secret.replace(/^(Bearer|Basic) /i, '')]) {
              if (value) text = text.replaceAll(value, '[REDACTED]');
            }
          }
          return { content: [{ type: 'text' as const, text }], details: {} };
        }
      }));
      return upload ? [...tools, upload.tool] : tools;
    }
  };
}
