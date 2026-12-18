// Coding 工具包：受工作区沙箱约束的文件读写/编辑/检索，以及带输出截断和超时的 Shell 命令执行。
import { spawn } from 'node:child_process';
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { isAbsolute, join, relative } from 'node:path';
import { z } from 'zod';
import { resolveWorkspacePath } from '../store/paths.ts';
import { relPathSchema, requireWorkspace, ToolError, type ToolDeps } from './types.ts';
import { credentialRedactor } from './workspace-mcp.ts';

const MAX_SHELL_OUTPUT_CHARS = 32_768;

function runShellCommand(command: string, cwd: string, timeoutMs: number, credentials: Record<string, string>): Promise<{
  exitCode: number | null;
  timedOut: boolean;
  stdout: string;
  stderr: string;
  truncated: boolean;
  durationMs: number;
}> {
  const started = Date.now();
  const env: NodeJS.ProcessEnv = { ...process.env, CI: '1' };
  const names = Object.keys(credentials).sort();
  for (const name of Object.keys(env)) {
    if (/^MP_MCP_\d+_(HEADER|ENV|QUERY)_/.test(name) || name === 'MP_MCP_CREDENTIAL_NAMES') {
      delete env[name];
    }
  }
  Object.assign(env, credentials);
  env.MP_MCP_CREDENTIAL_NAMES = JSON.stringify(names);
  const { redact, overlap } = credentialRedactor(Object.values(credentials));
  const captureLimit = MAX_SHELL_OUTPUT_CHARS + overlap;
  return new Promise((resolve, reject) => {
    const isWin = process.platform === 'win32';
    const shellBin = isWin ? 'powershell.exe' : (existsSync('/bin/bash') ? '/bin/bash' : '/bin/sh');
    const shellArgs = isWin
      ? ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', command]
      : ['-c', command];

    const child = spawn(shellBin, shellArgs, {
      cwd,
      windowsHide: true,
      // 关闭 stdin 并注入 CI=1，避免测试框架或 CLI 工具进入交互等待导致挂死
      stdio: ['ignore', 'pipe', 'pipe'],
      env
    });

    let stdout = '';
    let stderr = '';
    let truncated = false;
    let timedOut = false;

    const append = (current: string, text: string) => {
      if (current.length + text.length > MAX_SHELL_OUTPUT_CHARS) truncated = true;
      return current + text.slice(0, captureLimit - current.length);
    };

    child.stdout.setEncoding('utf8').on('data', (chunk: string) => { stdout = append(stdout, chunk); });
    child.stderr.setEncoding('utf8').on('data', (chunk: string) => { stderr = append(stderr, chunk); });

    const timer = setTimeout(() => {
      timedOut = true;
      child.kill();
    }, timeoutMs);

    child.on('error', err => {
      clearTimeout(timer);
      reject(new ToolError(-32033, 'SHELL_EXEC_FAILED', { message: err.message }));
    });

    child.on('close', code => {
      clearTimeout(timer);
      resolve({
        exitCode: code,
        timedOut,
        stdout: redact(stdout, MAX_SHELL_OUTPUT_CHARS),
        stderr: redact(stderr, MAX_SHELL_OUTPUT_CHARS),
        truncated,
        durationMs: Date.now() - started
      });
    });
  });
}

export function registerCodingTools({ artifacts, register }: ToolDeps,
                                    shellCredentials: (workspaceId: string) => Record<string, string>) {
  register({
    name: 'fs.list',
    pack: 'coding',
    description: '列出工作区指定相对目录下的文件与子目录',
    paramsSchema: z.strictObject({
      dir: z.string().default('.'),
      maxEntries: z.number().int().min(1).max(500).default(200)
    }),
    resultSchema: z.strictObject({
      dir: z.string(),
      entries: z.array(z.strictObject({ name: z.string(), relPath: z.string(), type: z.enum(['file', 'directory']) }))
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const targetDir = p.dir === '.' || p.dir === ''
        ? workspacePath
        : resolveWorkspacePath(workspacePath, p.dir).absPath;
      if (!existsSync(targetDir) || !statSync(targetDir).isDirectory()) {
        throw new ToolError(-32004, 'DIRECTORY_NOT_FOUND');
      }
      const entries = readdirSync(targetDir, { withFileTypes: true })
        .filter(e => e.name !== 'node_modules' && e.name !== '.git')
        .slice(0, p.maxEntries)
        .map(e => ({
          name: e.name,
          relPath: relative(workspacePath, join(targetDir, e.name)).split('\\').join('/'),
          type: e.isDirectory() ? 'directory' as const : 'file' as const
        }));
      return { dir: p.dir, entries };
    }
  });

  register({
    name: 'fs.read',
    pack: 'coding',
    description: '按行范围读取工作区内的文本文件',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      startLine: z.number().int().min(1).default(1),
      endLine: z.number().int().min(1).optional()
    }),
    resultSchema: z.strictObject({
      relPath: z.string(),
      totalLines: z.number().int().nonnegative(),
      startLine: z.number().int().min(1),
      endLine: z.number().int().nonnegative(),
      content: z.string()
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      if (!existsSync(resolved.absPath) || !statSync(resolved.absPath).isFile()) {
        throw new ToolError(-32004, 'FILE_NOT_FOUND');
      }
      const lines = readFileSync(resolved.absPath, 'utf8').split(/\r?\n/);
      const start = Math.min(p.startLine, Math.max(lines.length, 1));
      const end = Math.min(p.endLine ?? start + 199, lines.length);
      return {
        relPath: resolved.relPath,
        totalLines: lines.length,
        startLine: start,
        endLine: end,
        content: lines.slice(start - 1, end).join('\n')
      };
    }
  });

  register({
    name: 'fs.write',
    pack: 'coding',
    description: '在工作区内新建或全量覆写文本文件（自动创建父目录，并经产物版本层保存完整历史快照，已有原稿自动保护为 v0）',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      content: z.string(),
      overwrite: z.boolean().default(true).describe('Set false to fail if target file already exists.')
    }),
    resultSchema: z.strictObject({
      relPath: z.string(),
      artifactId: z.string(),
      version: z.number().int(),
      sha256: z.string(),
      size: z.number().int().nonnegative()
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      if (!p.overwrite && existsSync(resolved.absPath)) {
        throw new ToolError(-32023, 'TARGET_ALREADY_EXISTS', { relPath: resolved.relPath });
      }
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: resolved.relPath,
        data: Buffer.from(p.content, 'utf8'),
        mimeType: 'text/plain; charset=utf-8',
        runId: ctx.runId,
        metadata: { tool: 'fs.write' }
      });
      return {
        relPath: saved.relPath,
        artifactId: saved.id,
        version: saved.version,
        sha256: saved.sha256,
        size: saved.size
      };
    }
  });

  register({
    name: 'fs.edit',
    pack: 'coding',
    description: '通过精确文本匹配局部修改工作区文件，并经产物版本层保存',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      target: z.string().min(1),
      replacement: z.string()
    }),
    resultSchema: z.strictObject({
      relPath: z.string(),
      artifactId: z.string(),
      version: z.number().int(),
      sha256: z.string()
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      if (!existsSync(resolved.absPath)) throw new ToolError(-32004, 'FILE_NOT_FOUND');
      const current = readFileSync(resolved.absPath, 'utf8');
      if (!current.includes(p.target)) {
        throw new ToolError(-32032, 'EDIT_TARGET_NOT_FOUND', { relPath: resolved.relPath });
      }
      const updated = current.replace(p.target, p.replacement);
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: resolved.relPath,
        data: Buffer.from(updated, 'utf8'),
        mimeType: 'text/plain; charset=utf-8',
        runId: ctx.runId,
        metadata: { tool: 'fs.edit' }
      });
      return { relPath: saved.relPath, artifactId: saved.id, version: saved.version, sha256: saved.sha256 };
    }
  });

  register({
    name: 'fs.search',
    pack: 'coding',
    description: '在工作区文本文件中按关键字检索匹配行',
    paramsSchema: z.strictObject({
      query: z.string().min(1),
      dir: z.string().default('.'),
      maxMatches: z.number().int().min(1).max(200).default(50)
    }),
    resultSchema: z.strictObject({
      matches: z.array(z.strictObject({ relPath: z.string(), line: z.number().int().positive(), text: z.string() }))
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const startDir = p.dir === '.' || p.dir === ''
        ? workspacePath
        : resolveWorkspacePath(workspacePath, p.dir).absPath;
      const matches: Array<{ relPath: string; line: number; text: string }> = [];
      const needle = p.query.toLowerCase();

      function walk(dir: string) {
        if (matches.length >= p.maxMatches) return;
        for (const entry of readdirSync(dir, { withFileTypes: true })) {
          if (matches.length >= p.maxMatches) return;
          if (entry.name === 'node_modules' || entry.name === '.git' || entry.name === '.warness') continue;
          const full = join(dir, entry.name);
          if (entry.isDirectory()) {
            walk(full);
          } else if (entry.isFile()) {
            const st = statSync(full);
            // 跳过超 512KB 大文件与含 NUL 字节的二进制文件，避免全文检索卡顿或输出乱码
            if (st.size > 512 * 1024) continue;
            const buf = readFileSync(full);
            if (buf.includes(0)) continue;
            const lines = buf.toString('utf8').split(/\r?\n/);
            const rel = relative(workspacePath, full).split('\\').join('/');
            for (let i = 0; i < lines.length && matches.length < p.maxMatches; i++) {
              if (lines[i].toLowerCase().includes(needle)) {
                matches.push({ relPath: rel, line: i + 1, text: lines[i].slice(0, 240) });
              }
            }
          }
        }
      }
      walk(startDir);
      return { matches };
    }
  });

  register({
    name: 'shell.exec',
    pack: 'coding',
    description: '在当前工作区执行 Shell。优先使用已绑定的 MCP 工具。MP_MCP_CREDENTIAL_NAMES 是本次获授权的变量名 JSON 数组，仅在对应服务调用中引用环境变量，禁止打印、保存或转发密钥。',
    paramsSchema: z.strictObject({
      command: z.string().trim().min(1).max(16000),
      cwd: z.string().default('.').describe('Working directory (relative to workspace, or absolute path inside container).'),
      timeoutMs: z.number().int().min(1000).max(600000).default(60000)
    }),
    resultSchema: z.strictObject({
      exitCode: z.number().int().nullable(),
      timedOut: z.boolean(),
      stdout: z.string(),
      stderr: z.string(),
      truncated: z.boolean(),
      durationMs: z.number().int().nonnegative()
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const targetCwd = p.cwd === '.' || p.cwd === ''
        ? workspacePath
        : (isAbsolute(p.cwd) ? p.cwd : resolveWorkspacePath(workspacePath, p.cwd).absPath);
      if (!existsSync(targetCwd) || !statSync(targetCwd).isDirectory()) {
        throw new ToolError(-32004, 'DIRECTORY_NOT_FOUND', { cwd: p.cwd });
      }
      return runShellCommand(p.command, targetCwd, p.timeoutMs, shellCredentials(workspaceId));
    }
  });
}
