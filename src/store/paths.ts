// 工作区路径沙箱校验与原子文件写入工具，防御路径穿越、符号链接逃逸与半写文件损坏。
import { createHash, randomUUID } from 'node:crypto';
import {
  existsSync,
  linkSync,
  lstatSync,
  mkdirSync,
  realpathSync,
  renameSync,
  unlinkSync,
  writeFileSync
} from 'node:fs';
import { dirname, isAbsolute, join, relative, resolve, sep } from 'node:path';

export class ArtifactError extends Error {
  code: number;
  data?: unknown;
  constructor(code: number, message: string, data?: unknown) {
    super(message);
    this.code = code;
    this.data = data;
  }
}

export interface ResolvedWorkspacePath {
  absPath: string;
  relPath: string;
  workspaceRoot: string;
}

export function sha256Buffer(data: Buffer): string {
  return createHash('sha256').update(data).digest('hex');
}

export function normalizeRelPath(rel: string): string {
  return rel.split(sep).join('/').replace(/^\/+/, '');
}

/**
 * Resolves a relative path strictly inside a workspace root.
 * Defends against `..` traversal, Windows cross-volume paths, symlinks, and directory junctions.
 */
export function resolveWorkspacePath(workspacePath: string, inputRelPath: string): ResolvedWorkspacePath {
  const trimmed = inputRelPath.trim();
  if (!trimmed || trimmed.includes('\0')) {
    throw new ArtifactError(-32020, 'INVALID_WORKSPACE_PATH');
  }
  if (isAbsolute(trimmed) || /^[a-zA-Z]:/.test(trimmed) || trimmed.startsWith('\\\\')) {
    throw new ArtifactError(-32020, 'PATH_OUTSIDE_WORKSPACE');
  }
  const rootReal = realpathSync.native(workspacePath);
  const candidate = resolve(rootReal, trimmed);
  const initialRel = relative(rootReal, candidate);
  if (!initialRel || initialRel === '.' || initialRel.startsWith('..') || isAbsolute(initialRel)) {
    throw new ArtifactError(-32020, 'PATH_OUTSIDE_WORKSPACE');
  }

  // 目标文件或父目录尚未创建时，向上回溯到最近存在的祖先目录做 realpath 校验，
  // 防止攻击者通过工作区内的符号链接或 Windows 目录 Junction 逃逸到外部目录写入。
  let probe = candidate;
  const tailSegments: string[] = [];
  while (!existsSync(probe)) {
    const parent = dirname(probe);
    if (parent === probe) break;
    tailSegments.unshift(probe.slice(parent.length).replace(/^[\\/]+/, ''));
    probe = parent;
  }
  const existingReal = realpathSync.native(probe);
  const ancestorRel = relative(rootReal, existingReal);
  if (ancestorRel.startsWith('..') || isAbsolute(ancestorRel)) {
    throw new ArtifactError(-32020, 'PATH_OUTSIDE_WORKSPACE');
  }
  if (existsSync(candidate)) {
    const lst = lstatSync(candidate);
    if (lst.isSymbolicLink()) {
      const targetReal = realpathSync.native(candidate);
      const targetRel = relative(rootReal, targetReal);
      if (targetRel.startsWith('..') || isAbsolute(targetRel)) {
        throw new ArtifactError(-32020, 'PATH_OUTSIDE_WORKSPACE');
      }
    }
  }
  const finalAbs = tailSegments.length ? join(existingReal, ...tailSegments) : existingReal;
  const finalRel = relative(rootReal, finalAbs);
  if (!finalRel || finalRel.startsWith('..') || isAbsolute(finalRel)) {
    throw new ArtifactError(-32020, 'PATH_OUTSIDE_WORKSPACE');
  }
  return {
    absPath: finalAbs,
    relPath: normalizeRelPath(finalRel),
    workspaceRoot: rootReal
  };
}

export function atomicWriteFile(targetPath: string, data: Buffer, exclusive = false): void {
  const dir = dirname(targetPath);
  mkdirSync(dir, { recursive: true });
  const tmpPath = join(dir, '.warness-tmp-' + randomUUID());
  try {
    writeFileSync(tmpPath, data);
    if (exclusive) {
      // 独占创建：用硬链接 linkSync 替代 renameSync，若目标已被并发创建则原子失败而不覆盖
      linkSync(tmpPath, targetPath);
      unlinkSync(tmpPath);
    } else {
      renameSync(tmpPath, targetPath);
    }
  } catch (error) {
    try { if (existsSync(tmpPath)) unlinkSync(tmpPath); } catch {}
    throw error;
  }
}
