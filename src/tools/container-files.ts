import { constants } from 'node:fs';
import { open, opendir, realpath } from 'node:fs/promises';
import { basename, dirname, isAbsolute, resolve, sep } from 'node:path';
import { z } from 'zod';
import { ToolError, type ToolDeps } from './types.ts';

export function registerContainerFileTools({ register }: ToolDeps) {
  const roots = (process.env.WARNESS_CONTAINER_READ_PATHS ?? '').split(':').filter(isAbsolute);
  if (!roots.length || process.platform !== 'linux') return;
  const locations = roots.join(', ');
  const pathParam = z.string().min(1).refine(isAbsolute, 'Expected an absolute container path');
  const offset = z.number().int().nonnegative().default(0);
  const writable = (process.env.WARNESS_CONTAINER_WRITE_PATHS ?? '').split(':').filter(isAbsolute);

  function check(path: string, allowed = roots) {
    const home = process.env.WARNESS_HOME;
    if (path.split(sep).includes('.warness') || (home && (path === home || path.startsWith(home + sep) || path === home + '.lock'))
        || !allowed.some(root => path === root || path.startsWith(root + sep))) {
      throw new ToolError(-32020, 'CONTAINER_PATH_OUTSIDE_READ_SCOPE');
    }
    return path;
  }

  if (writable.length) register({
    name: 'container.write',
    pack: 'core',
    description: 'Create, replace or append a regular workspace file. Use an absolute path in ' + writable.join(', '),
    paramsSchema: z.strictObject({
      path: pathParam, content: z.string().max(65536), encoding: z.enum(['utf8', 'base64']).default('utf8'),
      mode: z.enum(['create', 'replace', 'append']).default('create')
    }),
    resultSchema: z.unknown(),
    async execute(p) {
      const name = basename(check(resolve(p.path), writable));
      const directory = await open(check(await realpath(dirname(p.path)), writable), constants.O_DIRECTORY | constants.O_RDONLY);
      try {
        const parent = '/proc/self/fd/' + directory.fd;
        check(resolve(await realpath(parent), name), writable);
        const flags = constants.O_WRONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK |
          (p.mode === 'create' ? constants.O_CREAT | constants.O_EXCL : p.mode === 'append' ? constants.O_APPEND : 0);
        const file = await open(parent + '/' + name, flags, 0o660);
        try {
          check(await realpath('/proc/self/fd/' + file.fd), writable);
          const stat = await file.stat();
          if (!stat.isFile() || stat.nlink !== 1) throw new ToolError(-32020, 'REGULAR_FILE_REQUIRED');
          if (p.mode === 'create') await file.chmod(0o660);
          const bytes = Buffer.from(p.content, p.encoding);
          if (p.mode === 'replace') await file.truncate(0);
          await file.writeFile(bytes);
          return { bytesWritten: bytes.length };
        } finally { await file.close(); }
      } finally { await directory.close(); }
    }
  });

  register({
    name: 'container.list',
    pack: 'core',
    description: 'List a container directory by absolute path. Readable locations: ' + locations,
    paramsSchema: z.strictObject({ path: pathParam, offset }),
    resultSchema: z.unknown(),
    async execute(p) {
      const directory = await opendir(check(await realpath(p.path)));
      const entries: string[] = [];
      let index = 0;
      for await (const entry of directory) {
        if (index++ < p.offset) continue;
        if (entries.length === 200) return { entries, nextOffset: p.offset + entries.length };
        entries.push(entry.name);
      }
      return { entries, nextOffset: null };
    }
  });

  register({
    name: 'container.read',
    pack: 'core',
    description: 'Read a regular container file by absolute path, including original input attachments. Offset and length are bytes. Use base64 for binary data. Readable locations: ' + locations,
    paramsSchema: z.strictObject({
      path: pathParam, offset, length: z.number().int().positive().max(32768).default(8192),
      encoding: z.enum(['utf8', 'base64']).default('utf8')
    }),
    resultSchema: z.unknown(),
    async execute(p) {
      const file = await open(check(await realpath(p.path)), constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      try {
        check(await realpath('/proc/self/fd/' + file.fd));
        const stat = await file.stat();
        if (!stat.isFile()) throw new ToolError(-32020, 'REGULAR_FILE_REQUIRED');
        const buffer = Buffer.alloc(p.length);
        const { bytesRead } = await file.read(buffer, 0, buffer.length, p.offset);
        const end = p.offset + bytesRead;
        return { content: buffer.subarray(0, bytesRead).toString(p.encoding), bytesRead,
          size: stat.size, nextOffset: bytesRead && end < stat.size ? end : null };
      } finally {
        await file.close();
      }
    }
  });
}
