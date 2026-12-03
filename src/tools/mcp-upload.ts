import { constants } from 'node:fs';
import { open, realpath } from 'node:fs/promises';
import { Readable } from 'node:stream';
import { z } from 'zod';

// An upload can only use a ticket issued by this workspace's authorized MCP.
export function createMcpUploads() {
  const tickets = new Map<string, { url: string; headers: Record<string, string> }>();
  function remember(output: string, endpoint: string, credentials: Record<string, string>) {
    let result;
    try { result = JSON.parse(output); } catch { return; }
    if (result?.method !== 'PUT' || typeof result.fileId !== 'string' || typeof result.uploadUrl !== 'string') return;
    const url = new URL(result.uploadUrl, endpoint);
    if (url.origin !== new URL(endpoint).origin || !['http:', 'https:'].includes(url.protocol)
        || url.username || url.password || !url.pathname.startsWith('/files/uploads/')
        || url.pathname !== result.uploadPath) return;
    const headers: Record<string, string> = { 'Content-Type': result.headers?.['Content-Type'] || 'application/octet-stream' };
    for (const [name, value] of Object.entries(credentials)) {
      if (name.toLowerCase() === 'authorization') headers.Authorization = value;
    }
    tickets.set(result.fileId, { url: url.href, headers });
  }
  const schema = z.strictObject({ fileId: z.string().min(1), path: z.string().startsWith('/workspace/inputs/') });
  return { remember, tool: {
    name: 'upload_workspace_attachment', label: '上传工作区附件',
    description: 'After create_upload_session, send the original attachment bytes by HTTP PUT. Supply its fileId and absolute /workspace/inputs/ path, then query material status.',
    parameters: z.toJSONSchema(schema),
    async execute(_id: string, args: unknown, signal?: AbortSignal) {
      const { fileId, path } = schema.parse(args);
      const ticket = tickets.get(fileId);
      if (!ticket) throw Error('Create a new MCP upload session first');
      const file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      try {
        const stat = await file.stat();
        if (!stat.isFile() || !(await realpath('/proc/self/fd/' + file.fd)).startsWith('/workspace/inputs/')) {
          throw Error('Expected a regular input attachment');
        }
        const timeout = AbortSignal.timeout(120000);
        const body = Readable.toWeb(file.createReadStream({ autoClose: false }));
        const response = await fetch(ticket.url, { method: 'PUT', redirect: 'error',
          headers: { ...ticket.headers, 'Content-Length': String(stat.size) }, body, duplex: 'half',
          signal: signal ? AbortSignal.any([timeout, signal]) : timeout } as RequestInit);
        await response.body?.cancel();
        if (!response.ok) throw Error('Attachment PUT failed: HTTP ' + response.status);
        tickets.delete(fileId);
        return { content: [{ type: 'text' as const, text: JSON.stringify({ fileId, bytes: stat.size, status: response.status }) }], details: {} };
      } finally { await file.close(); }
    }
  } };
}
