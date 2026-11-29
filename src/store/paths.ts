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
