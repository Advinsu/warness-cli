// 产物批量回滚与工作区文件整理（预览/应用/撤销），基于 SHA-256 校验防外部修改覆盖。
import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import type { DatabaseSync } from 'node:sqlite';
import {
  ArtifactError,
  createArtifactCore,
  resolveWorkspacePath,
  sha256Buffer
} from './artifacts.ts';

export interface ArtifactRollbackItem {
  artifactId: string;
  relPath: string;
  action: 'restore' | 'remove';
  expectedCurrentHash: string | null;
  recordedLatestHash: string | null;
  targetVersion: number | null;
  targetHash: string | null;
  externalEditDetected: boolean;
}

export function createArtifactManager(
  home: string,
  db: DatabaseSync,
  atomic: <T>(action: () => T) => T
) {
  const core = createArtifactCore(home, db, atomic);
  const { getWorkspacePath, diskHash, publish, readBlob, writeArtifact, recordDeletion } = core;

  function previewArtifactRollback(workspaceId: string, checkpointCreatedAt: number): ArtifactRollbackItem[] {
    const wsPath = getWorkspacePath(workspaceId);
    const affected = db.prepare(`
      SELECT DISTINCT a.id, a.relPath, a.latestHash
      FROM artifacts a
      JOIN artifact_versions v ON v.artifactId = a.id
      WHERE a.workspaceId = ? AND v.createdAt > ?
      ORDER BY a.relPath
    `).all(workspaceId, checkpointCreatedAt) as Array<{ id: string; relPath: string; latestHash: string | null }>;

    const items: ArtifactRollbackItem[] = [];
    for (const art of affected) {
      const resolved = resolveWorkspacePath(wsPath, art.relPath);
      const currentDiskHash = diskHash(resolved.absPath);
      const externalEditDetected = currentDiskHash !== art.latestHash;
      const targetRow = db.prepare(
        'SELECT version, sha256 FROM artifact_versions WHERE artifactId=? AND createdAt<=? ORDER BY version DESC LIMIT 1'
      ).get(art.id, checkpointCreatedAt) as { version: number; sha256: string | null } | undefined;

      const targetHash = targetRow?.sha256 ?? null;
      const targetVersion = targetRow ? Number(targetRow.version) : null;
      if (targetHash === currentDiskHash && !externalEditDetected) continue;

      items.push({
        artifactId: art.id,
        relPath: art.relPath,
        action: targetHash === null ? 'remove' : 'restore',
        expectedCurrentHash: currentDiskHash,
        recordedLatestHash: art.latestHash,
        targetVersion,
        targetHash,
        externalEditDetected
      });
    }
    return items;
  }

  function applyArtifactRollback(workspaceId: string, items: ArtifactRollbackItem[], checkpointId: string, opId: string) {
    const wsPath = getWorkspacePath(workspaceId);
    const conflicts: Array<{ relPath: string; reason: string; expectedHash: string | null; actualHash: string | null }> = [];
    const previousOp = db.prepare('SELECT status FROM batch_ops WHERE id=?').get(opId);

    function alreadyApplied(item: ArtifactRollbackItem) {
      if (!previousOp) return false;
      const latest = db.prepare(`SELECT v.metadata FROM artifact_versions v JOIN artifacts a
        ON a.id=v.artifactId AND a.currentVersion=v.version WHERE a.id=?`).get(item.artifactId);
      if (!latest) return false;
      const metadata = JSON.parse(String(latest.metadata));
      return metadata.restoredByOpId === opId || metadata.removedByOpId === opId;
    }

    for (const item of items) {
      const resolved = resolveWorkspacePath(wsPath, item.relPath);
      publish(workspaceId, resolved.relPath);
      const actualHash = diskHash(resolved.absPath);
      const expected = alreadyApplied(item) ? item.targetHash : item.expectedCurrentHash;
      if (item.externalEditDetected || actualHash !== expected) {
        conflicts.push({
          relPath: item.relPath,
          reason: actualHash !== item.recordedLatestHash ? 'EXTERNAL_EDIT_DETECTED' : 'DISK_HASH_CHANGED',
          expectedHash: expected,
          actualHash
        });
      }
    }
    if (conflicts.length) throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { conflicts });

    const now = Date.now();
    if (!previousOp) atomic(() => {
      db.prepare('INSERT INTO batch_ops(id,workspaceId,kind,planJson,status,createdAt,updatedAt) VALUES(?,?,?,?,?,?,?)')
        .run(opId, workspaceId, 'rollback', JSON.stringify(items), 'running', now, now);
      const ins = db.prepare(
        'INSERT INTO batch_op_items(id,opId,seq,action,relPath,targetRelPath,expectedHash,targetHash,status,error) VALUES(?,?,?,?,?,NULL,?,?,?,NULL)'
      );
      items.forEach((item, idx) => {
        ins.run(randomUUID(), opId, idx + 1, item.action, item.relPath, item.expectedCurrentHash, item.targetHash, 'pending');
      });
    });

    const applied: Array<{ relPath: string; action: string; status: string }> = [];
    const opItems = db.prepare('SELECT id, seq, action, relPath, expectedHash, targetHash FROM batch_op_items WHERE opId=? ORDER BY seq')
      .all(opId) as Array<{ id: string; seq: number; action: string; relPath: string; expectedHash: string | null; targetHash: string | null }>;
    const byPath = new Map(items.map(item => [item.relPath, item]));

    for (const row of opItems) {
      try {
        if (!alreadyApplied(byPath.get(row.relPath)!)) {
          if (row.action === 'restore' && row.targetHash) {
            writeArtifact({
              workspaceId,
              relPath: row.relPath,
              data: readBlob(row.targetHash),
              checkpointId,
              expectedHash: row.expectedHash,
              metadata: { restoredByOpId: opId, restoredHash: row.targetHash }
            });
          } else if (row.action === 'remove') {
            recordDeletion({
              workspaceId,
              relPath: row.relPath,
              checkpointId,
              expectedHash: row.expectedHash,
              metadata: { removedByOpId: opId }
            });
          }
        }
        db.prepare("UPDATE batch_op_items SET status='done' WHERE id=?").run(row.id);
        applied.push({ relPath: row.relPath, action: row.action, status: 'done' });
      } catch (error) {
        const msg = error instanceof Error ? error.message : String(error);
        db.prepare("UPDATE batch_op_items SET status='failed', error=? WHERE id=?").run(msg, row.id);
        db.prepare("UPDATE batch_ops SET status='failed', updatedAt=? WHERE id=?").run(Date.now(), opId);
        throw error;
      }
    }

    db.prepare("UPDATE batch_ops SET status='completed', updatedAt=? WHERE id=?").run(Date.now(), opId);
    return { opId, applied };
  }

  function previewOrganize(workspaceId: string, moves: Array<{ from: string; to: string }>) {
    const wsPath = getWorkspacePath(workspaceId);
    const usedPaths = new Set<string>();
    const items = moves.map((m, idx) => {
      const src = resolveWorkspacePath(wsPath, m.from);
      const dst = resolveWorkspacePath(wsPath, m.to);
      for (const path of [src.absPath, dst.absPath]) {
        // Windows 文件系统大小写不敏感，重叠路径检查需先折算为小写
        const key = process.platform === 'win32' ? path.toLowerCase() : path;
        if (usedPaths.has(key)) throw new ArtifactError(-32023, 'OVERLAPPING_MOVE_PATHS', { path });
        usedPaths.add(key);
      }
      const srcHash = diskHash(src.absPath);
      const dstHash = diskHash(dst.absPath);
      if (srcHash === null) throw new ArtifactError(-32004, 'SOURCE_FILE_NOT_FOUND', { relPath: src.relPath });
      if (dstHash !== null) throw new ArtifactError(-32023, 'TARGET_ALREADY_EXISTS', { relPath: dst.relPath });
      return { seq: idx + 1, from: src.relPath, to: dst.relPath, expectedHash: srcHash };
    });
    const opId = randomUUID();
    const now = Date.now();
    atomic(() => {
      db.prepare('INSERT INTO batch_ops(id,workspaceId,kind,planJson,status,createdAt,updatedAt) VALUES(?,?,?,?,?,?,?)')
        .run(opId, workspaceId, 'organize', JSON.stringify(items), 'previewed', now, now);
      const ins = db.prepare(
        'INSERT INTO batch_op_items(id,opId,seq,action,relPath,targetRelPath,expectedHash,targetHash,status,error) VALUES(?,?,?,?,?,?,?,?,?,NULL)'
      );
      for (const item of items) {
        ins.run(randomUUID(), opId, item.seq, 'move', item.from, item.to, item.expectedHash, item.expectedHash, 'pending');
      }
    });
    return { opId, workspaceId, status: 'previewed', items };
  }

  type MoveItem = { id: string; seq: number; relPath: string; targetRelPath: string; expectedHash: string; status: string };
  function organize(opId: string, undo: boolean) {
    const op = db.prepare('SELECT workspaceId,status FROM batch_ops WHERE id=? AND kind=?')
      .get(opId, 'organize') as { workspaceId: string; status: string } | undefined;
    if (!op) throw new ArtifactError(-32004, 'NOT_FOUND');
    const wsPath = getWorkspacePath(op.workspaceId);
    const items = db.prepare('SELECT * FROM batch_op_items WHERE opId=? ORDER BY seq').all(opId) as unknown as MoveItem[];
    const finalStatus = undo ? 'undone' : 'completed';
    const outcome = () => undo
      ? { opId, status: finalStatus, reverted: items.filter(i => i.status === 'reverted').map(i => ({ from: i.targetRelPath, to: i.relPath })) }
      : { opId, status: finalStatus, items: items.map(i => ({ seq: i.seq, from: i.relPath, to: i.targetRelPath, status: i.status })) };
    if (op.status === finalStatus) return outcome();
    const allowed = undo ? ['completed', 'undoing'] : ['previewed', 'running'];
    if (!allowed.includes(op.status)) throw new ArtifactError(-32022, 'INVALID_OPERATION_STATE');

    // 移动拆分为「带幂等 requestId 写入目标 + 记录删除源路径」两步，撤销时逆序执行；
    // 若中途崩溃重试，通过 receipt 判断目标是否已落盘，避免重复写入或误报外部修改冲突。
    const pending = items.filter(i => undo ? i.status === 'done' : i.status !== 'done');
    if (undo) pending.reverse();
    const paths = new Set<string>();
    function inspect(item: MoveItem) {
      const from = resolveWorkspacePath(wsPath, undo ? item.targetRelPath : item.relPath);
      const to = resolveWorkspacePath(wsPath, undo ? item.relPath : item.targetRelPath);
      publish(op.workspaceId, from.relPath);
      publish(op.workspaceId, to.relPath);
      const requestId = 'organize/' + opId + '/' + finalStatus + '/' + item.seq;
      const copied = !!db.prepare('SELECT 1 FROM artifact_write_receipts WHERE workspaceId=? AND requestId=?').get(op.workspaceId, requestId);
      const sourceHash = diskHash(from.absPath);
      if (sourceHash !== item.expectedHash && !(copied && sourceHash === null && !existsSync(from.absPath))) {
        throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { relPath: from.relPath });
      }
      if (copied ? diskHash(to.absPath) !== item.expectedHash : existsSync(to.absPath)) {
        throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { relPath: to.relPath });
      }
      return { from, to, copied, sourceHash, requestId };
    }
    for (const item of pending) {
      const { from, to } = inspect(item);
      for (const path of [from.absPath, to.absPath]) {
        const key = process.platform === 'win32' ? path.toLowerCase() : path;
        if (paths.has(key)) throw new ArtifactError(-32023, 'OVERLAPPING_MOVE_PATHS');
        paths.add(key);
      }
    }
    db.prepare('UPDATE batch_ops SET status=?,updatedAt=? WHERE id=?').run(undo ? 'undoing' : 'running', Date.now(), opId);
    for (const item of pending) {
      const { from, to, copied, sourceHash, requestId } = inspect(item);
      if (!copied) {
        const data = readFileSync(from.absPath);
        if (sha256Buffer(data) !== item.expectedHash) throw new ArtifactError(-32022, 'EXTERNAL_EDIT_CONFLICT', { relPath: from.relPath });
        writeArtifact({
          workspaceId: op.workspaceId, relPath: to.relPath, expectedHash: null, data, requestId,
          metadata: undo ? { undoOrganizeOpId: opId } : { movedFrom: from.relPath, organizeOpId: opId }
        });
      }
      if (sourceHash !== null) {
        recordDeletion({
          workspaceId: op.workspaceId, relPath: from.relPath, expectedHash: item.expectedHash,
          metadata: undo ? { undoOrganizeOpId: opId } : { movedTo: to.relPath, organizeOpId: opId }
        });
      }
      item.status = undo ? 'reverted' : 'done';
      db.prepare('UPDATE batch_op_items SET status=? WHERE id=?').run(item.status, item.id);
    }
    db.prepare('UPDATE batch_ops SET status=?,updatedAt=? WHERE id=?').run(finalStatus, Date.now(), opId);
    return outcome();
  }

  return {
    resolveWorkspacePath,
    storeBlob: core.storeBlob,
    readBlob: core.readBlob,
    diskHash: core.diskHash,
    writeArtifact: core.writeArtifact,
    recordDeletion: core.recordDeletion,
    listArtifacts: core.listArtifacts,
    getArtifact: core.getArtifact,
    listVersions: core.listVersions,
    readArtifact: core.readArtifact,
    previewArtifactRollback,
    applyArtifactRollback,
    previewOrganize,
    applyOrganize: (id: string) => organize(id, false),
    undoOrganize: (id: string) => organize(id, true)
  };
}

export type ArtifactManager = ReturnType<typeof createArtifactManager>;
export { ArtifactError, resolveWorkspacePath };
