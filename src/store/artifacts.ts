// 内容寻址产物存储引擎：负责 SHA-256 Blob 落盘、版本快照、写前日志发布 (publish) 与外部编辑冲突检测。
import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync, statSync, unlinkSync } from 'node:fs';
import { join } from 'node:path';
import type { DatabaseSync } from 'node:sqlite';
import {
  ArtifactError,
  atomicWriteFile,
  normalizeRelPath,
  resolveWorkspacePath,
  sha256Buffer
} from './paths.ts';

export { ArtifactError, atomicWriteFile, normalizeRelPath, resolveWorkspacePath, sha256Buffer };

export function createArtifactCore(
  home: string,
  db: DatabaseSync,
  atomic: <T>(action: () => T) => T
) {
  const blobRoot = join(home, 'blobs');

  function blobPath(hash: string): string {
    return join(blobRoot, hash.slice(0, 2), hash);
  }

  function storeBlob(data: Buffer): string {
    const hash = sha256Buffer(data);
    const dest = blobPath(hash);
    if (!existsSync(dest)) atomicWriteFile(dest, data);
    return hash;
  }

  function readBlob(hash: string): Buffer {
    const src = blobPath(hash);
    if (!existsSync(src)) throw new ArtifactError(-32004, 'BLOB_NOT_FOUND', { sha256: hash });
    return readFileSync(src);
  }

  function diskHash(absPath: string): string | null {
    if (!existsSync(absPath)) return null;
    const st = statSync(absPath);
    if (!st.isFile()) return null;
    return sha256Buffer(readFileSync(absPath));
  }

  function getWorkspacePath(workspaceId: string): string {
    const row = db.prepare('SELECT path FROM workspaces WHERE id=?').get(workspaceId) as { path: string } | undefined;
    if (!row) throw new ArtifactError(-32004, 'NOT_FOUND');
    return row.path;
  }

  // 写前发布机制：数据库事务先登记 artifact_publications 意图再落盘工作区文件；
  // 进程若在事务提交后、写文件前崩溃，下次启动或再次访问该路径时会自动补齐落盘，保证库与磁盘最终一致。
  function publish(workspaceId: string, relPath: string) {
    const pending = db.prepare('SELECT previousHash,targetHash FROM artifact_publications WHERE workspaceId=? AND relPath=?')
      .get(workspaceId, relPath) as { previousHash: string | null; targetHash: string | null } | undefined;
    if (!pending) return;
    const { absPath } = resolveWorkspacePath(getWorkspacePath(workspaceId), relPath);
    const actual = diskHash(absPath);
    if (actual !== pending.targetHash) {
      if (actual !== pending.previousHash) throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { relPath });
      if (pending.targetHash === null) unlinkSync(absPath);
      else atomicWriteFile(absPath, readBlob(pending.targetHash), pending.previousHash === null);
    }
    db.prepare('DELETE FROM artifact_publications WHERE workspaceId=? AND relPath=?').run(workspaceId, relPath);
  }

  // 启动时扫描上次崩溃残留的未完成发布记录，尽力恢复磁盘状态
  for (const row of db.prepare('SELECT workspaceId,relPath FROM artifact_publications').all()) {
    try { publish(String(row.workspaceId), String(row.relPath)); }
    catch (error) { console.error('Warness pending file publication:', row.relPath, error instanceof Error ? error.message : 'failed'); }
  }

  function writeArtifact(input: {
    requestId?: string;
    workspaceId: string;
    relPath: string;
    data: Buffer;
    mimeType?: string;
    runId?: string;
    checkpointId?: string;
    expectedHash?: string | null;
    metadata?: Record<string, unknown>;
  }) {
    const wsPath = getWorkspacePath(input.workspaceId);
    const resolved = resolveWorkspacePath(wsPath, input.relPath);
    publish(input.workspaceId, resolved.relPath);
    const fingerprint = input.requestId && sha256Buffer(Buffer.from(JSON.stringify([
      resolved.relPath, sha256Buffer(input.data), input.mimeType, input.runId, input.checkpointId,
      input.expectedHash === undefined ? 'unspecified' : input.expectedHash, input.metadata
    ])));
    if (input.requestId) {
      const receipt = db.prepare('SELECT fingerprint,result FROM artifact_write_receipts WHERE workspaceId=? AND requestId=?')
        .get(input.workspaceId, input.requestId);
      if (receipt) {
        if (receipt.fingerprint !== fingerprint) throw new ArtifactError(-32011, 'REQUEST_ID_CONFLICT');
        return JSON.parse(String(receipt.result));
      }
    }
    const currentOnDisk = diskHash(resolved.absPath);
    if (input.expectedHash !== undefined && currentOnDisk !== input.expectedHash) {
      throw new ArtifactError(-32021, 'ARTIFACT_HASH_CONFLICT', {
        relPath: resolved.relPath,
        expectedHash: input.expectedHash,
        actualHash: currentOnDisk
      });
    }

    const newHash = storeBlob(input.data);
    const mimeType = input.mimeType ?? 'application/octet-stream';
    const now = Date.now();

    const existingRow = db.prepare('SELECT * FROM artifacts WHERE workspaceId=? AND relPath=?')
      .get(input.workspaceId, resolved.relPath) as {
        id: string; currentVersion: number; latestHash: string | null; deleted: number;
      } | undefined;

    // 首次纳管已存在于磁盘上的用户文件时，先备份一份 v0 快照 (createdAt=0)；
    // 这样后续回滚到任意检查点时，文件会恢复到被 Warness 修改前的原始版本，而不会被误删。
    let preExistingHash: string | null = null;
    let preExistingSize = 0;
    if (!existingRow && currentOnDisk !== null) {
      const origBuf = readFileSync(resolved.absPath);
      preExistingHash = storeBlob(origBuf);
      preExistingSize = origBuf.length;
    }

    const saved = atomic(() => {
      db.prepare('INSERT INTO artifact_publications VALUES(?,?,?,?)').run(input.workspaceId, resolved.relPath, currentOnDisk, newHash);
      let artifactId: string;
      let nextVersion: number;
      if (!existingRow) {
        artifactId = randomUUID();
        nextVersion = 1;
        db.prepare('INSERT INTO artifacts(id,workspaceId,relPath,currentVersion,latestHash,deleted,updatedAt) VALUES(?,?,?,?,?,0,?)')
          .run(artifactId, input.workspaceId, resolved.relPath, nextVersion, newHash, now);
        if (preExistingHash !== null) {
          db.prepare(
            'INSERT INTO artifact_versions(id,artifactId,version,sha256,size,mimeType,runId,checkpointId,metadata,createdAt) VALUES(?,?,0,?,?,?,NULL,NULL,?,0)'
          ).run(randomUUID(), artifactId, preExistingHash, preExistingSize, mimeType, JSON.stringify({ origin: 'pre-existing-original' }));
        }
      } else {
        artifactId = existingRow.id;
        nextVersion = Number(existingRow.currentVersion) + 1;
        db.prepare('UPDATE artifacts SET currentVersion=?, latestHash=?, deleted=0, updatedAt=? WHERE id=?')
          .run(nextVersion, newHash, now, artifactId);
      }

      const versionId = randomUUID();
      db.prepare(
        'INSERT INTO artifact_versions(id,artifactId,version,sha256,size,mimeType,runId,checkpointId,metadata,createdAt) VALUES(?,?,?,?,?,?,?,?,?,?)'
      ).run(versionId, artifactId, nextVersion, newHash, input.data.length, mimeType, input.runId ?? null, input.checkpointId ?? null, JSON.stringify(input.metadata ?? {}), now);

      const result = {
        id: artifactId,
        workspaceId: input.workspaceId,
        relPath: resolved.relPath,
        version: nextVersion,
        versionId,
        sha256: newHash,
        size: input.data.length,
        mimeType,
        updatedAt: now
      };
      if (input.requestId && fingerprint) {
        db.prepare('INSERT INTO artifact_write_receipts VALUES(?,?,?,?)')
          .run(input.workspaceId, input.requestId, fingerprint, JSON.stringify(result));
      }
      return result;
    });
    publish(input.workspaceId, resolved.relPath);
    return saved;
  }

  function recordDeletion(input: {
    workspaceId: string;
    relPath: string;
    expectedHash?: string | null;
    runId?: string;
    checkpointId?: string;
    metadata?: Record<string, unknown>;
  }) {
    const wsPath = getWorkspacePath(input.workspaceId);
    const resolved = resolveWorkspacePath(wsPath, input.relPath);
    publish(input.workspaceId, resolved.relPath);
    const previous = diskHash(resolved.absPath);
    if (input.expectedHash !== undefined && previous !== input.expectedHash) {
      throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { relPath: resolved.relPath });
    }
    const now = Date.now();
    const existingRow = db.prepare('SELECT * FROM artifacts WHERE workspaceId=? AND relPath=?')
      .get(input.workspaceId, resolved.relPath) as { id: string; currentVersion: number } | undefined;

    const deleted = atomic(() => {
      db.prepare('INSERT INTO artifact_publications VALUES(?,?,?,NULL)').run(input.workspaceId, resolved.relPath, previous);
      if (!existingRow) return null;
      const nextVersion = Number(existingRow.currentVersion) + 1;
      db.prepare('UPDATE artifacts SET currentVersion=?, latestHash=NULL, deleted=1, updatedAt=? WHERE id=?')
        .run(nextVersion, now, existingRow.id);
      db.prepare(
        'INSERT INTO artifact_versions(id,artifactId,version,sha256,size,mimeType,runId,checkpointId,metadata,createdAt) VALUES(?,?,?,NULL,0,?,?,?,?,?)'
      ).run(randomUUID(), existingRow.id, nextVersion, 'application/octet-stream', input.runId ?? null, input.checkpointId ?? null, JSON.stringify(input.metadata ?? { deleted: true }), now);
      return { id: existingRow.id, version: nextVersion, deleted: true };
    });
    publish(input.workspaceId, resolved.relPath);
    return deleted;
  }

  function listArtifacts(workspaceId: string, prefix?: string) {
    getWorkspacePath(workspaceId);
    const rows = db.prepare('SELECT id, workspaceId, relPath, currentVersion, latestHash, deleted, updatedAt FROM artifacts WHERE workspaceId=? ORDER BY relPath')
      .all(workspaceId) as Array<{ id: string; workspaceId: string; relPath: string; currentVersion: number; latestHash: string | null; deleted: number; updatedAt: number }>;
    const normPrefix = prefix ? normalizeRelPath(prefix) : undefined;
    return rows
      .filter(r => !normPrefix || r.relPath.startsWith(normPrefix))
      .map(r => ({
        id: r.id, workspaceId: r.workspaceId, relPath: r.relPath,
        currentVersion: Number(r.currentVersion), latestHash: r.latestHash,
        deleted: Boolean(r.deleted), updatedAt: Number(r.updatedAt)
      }));
  }

  function getArtifact(artifactId: string) {
    const row = db.prepare('SELECT id, workspaceId, relPath, currentVersion, latestHash, deleted, updatedAt FROM artifacts WHERE id=?')
      .get(artifactId) as { id: string; workspaceId: string; relPath: string; currentVersion: number; latestHash: string | null; deleted: number; updatedAt: number } | undefined;
    if (!row) throw new ArtifactError(-32004, 'NOT_FOUND');
    const resolved = resolveWorkspacePath(getWorkspacePath(row.workspaceId), row.relPath);
    const currentDiskHash = diskHash(resolved.absPath);
    return {
      id: row.id, workspaceId: row.workspaceId, relPath: row.relPath,
      currentVersion: Number(row.currentVersion), latestHash: row.latestHash,
      currentDiskHash, externalEditDetected: currentDiskHash !== row.latestHash,
      deleted: Boolean(row.deleted), updatedAt: Number(row.updatedAt)
    };
  }

  function listVersions(artifactId: string) {
    getArtifact(artifactId);
    return db.prepare('SELECT id, artifactId, version, sha256, size, mimeType, runId, checkpointId, metadata, createdAt FROM artifact_versions WHERE artifactId=? ORDER BY version')
      .all(artifactId)
      .map(row => ({
        id: String(row.id), artifactId: String(row.artifactId), version: Number(row.version),
        sha256: row.sha256 === null ? null : String(row.sha256), size: Number(row.size),
        mimeType: String(row.mimeType), runId: row.runId === null ? null : String(row.runId),
        checkpointId: row.checkpointId === null ? null : String(row.checkpointId),
        metadata: JSON.parse(String(row.metadata)), createdAt: Number(row.createdAt)
      }));
  }

  function readArtifact(artifactId: string, version?: number, encoding: 'utf8' | 'base64' = 'utf8') {
    const meta = getArtifact(artifactId);
    const targetVersion = version ?? meta.currentVersion;
    const row = db.prepare('SELECT version, sha256, size, mimeType FROM artifact_versions WHERE artifactId=? AND version=?')
      .get(artifactId, targetVersion) as { version: number; sha256: string | null; size: number; mimeType: string } | undefined;
    if (!row) throw new ArtifactError(-32004, 'NOT_FOUND');
    if (!row.sha256) {
      return { artifactId, version: Number(row.version), deleted: true, sha256: null, size: 0, mimeType: row.mimeType, encoding, content: '' };
    }
    const buf = readBlob(row.sha256);
    return {
      artifactId, version: Number(row.version), deleted: false, sha256: row.sha256,
      size: Number(row.size), mimeType: row.mimeType, encoding,
      content: encoding === 'base64' ? buf.toString('base64') : buf.toString('utf8')
    };
  }

  return {
    resolveWorkspacePath,
    storeBlob,
    readBlob,
    diskHash,
    getWorkspacePath,
    publish,
    writeArtifact,
    recordDeletion,
    listArtifacts,
    getArtifact,
    listVersions,
    readArtifact
  };
}
