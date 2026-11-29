// 产物版本管理、目录整理（preview/apply/undo）、工具注册表、技能以及计算/校验记录的 RPC 处理器。
import { z } from 'zod';
import { listSkills, loadSkill } from '../../runtime/skills.ts';
import { anyObject, Fault, id, type RpcContext } from '../types.ts';

export function registerArtifactAndToolHandlers(ctx: RpcContext) {
  const { db, artifacts, toolRegistry, add, required, workspace } = ctx;

  add('artifact.write', z.strictObject({
    requestId: id.optional(),
    workspaceId: id,
    relPath: id,
    contentText: z.string().optional(),
    contentBase64: z.string().optional(),
    mimeType: z.string().optional(),
    runId: id.optional(),
    checkpointId: id.optional(),
    expectedHash: z.string().nullable().optional(),
    metadata: anyObject.optional()
  }), anyObject, p => {
    if (p.contentText === undefined && p.contentBase64 === undefined) {
      throw new Fault(-32602, 'INVALID_PARAMS');
    }
    const data = p.contentBase64 !== undefined
      ? Buffer.from(p.contentBase64, 'base64')
      : Buffer.from(p.contentText ?? '', 'utf8');
    return artifacts.writeArtifact({
      requestId: p.requestId,
      workspaceId: p.workspaceId,
      relPath: p.relPath,
      data,
      mimeType: p.mimeType,
      runId: p.runId,
      checkpointId: p.checkpointId,
      expectedHash: p.expectedHash,
      metadata: p.metadata
    });
  }, {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32020, message: 'PATH_OUTSIDE_WORKSPACE' },
      { code: -32021, message: 'ARTIFACT_HASH_CONFLICT' }
    ]
  });

  add('artifact.list', z.strictObject({ workspaceId: id, prefix: z.string().optional() }), z.array(anyObject),
    p => artifacts.listArtifacts(p.workspaceId, p.prefix),
    { errors: [{ code: -32004, message: 'NOT_FOUND' }] }
  );

  add('artifact.get', z.strictObject({ artifactId: id }), anyObject,
    p => artifacts.getArtifact(p.artifactId),
    { errors: [{ code: -32004, message: 'NOT_FOUND' }] }
  );

  add('artifact.read', z.strictObject({
    artifactId: id,
    version: z.number().int().nonnegative().optional(),
    encoding: z.enum(['utf8', 'base64']).default('utf8')
  }), anyObject, p => artifacts.readArtifact(p.artifactId, p.version, p.encoding), {
    errors: [{ code: -32004, message: 'NOT_FOUND' }]
  });

  add('artifact.versions', z.strictObject({ artifactId: id }), z.array(anyObject),
    p => artifacts.listVersions(p.artifactId),
    { errors: [{ code: -32004, message: 'NOT_FOUND' }] }
  );

  add('fs.organize.preview', z.strictObject({
    workspaceId: id,
    moves: z.array(z.strictObject({ from: id, to: id })).min(1)
  }), anyObject, p => artifacts.previewOrganize(p.workspaceId, p.moves), {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32020, message: 'PATH_OUTSIDE_WORKSPACE' },
      { code: -32023, message: 'TARGET_ALREADY_EXISTS' }
    ]
  });

  add('fs.organize.apply', z.strictObject({ opId: id }), anyObject, p => artifacts.applyOrganize(p.opId), {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32022, message: 'EXTERNAL_EDIT_CONFLICT' },
      { code: -32023, message: 'TARGET_ALREADY_EXISTS' }
    ]
  });

  add('fs.organize.undo', z.strictObject({ opId: id }), anyObject, p => artifacts.undoOrganize(p.opId), {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32022, message: 'EXTERNAL_EDIT_CONFLICT' }
    ]
  });

  add('tool.list', z.strictObject({ pack: z.enum(['core', 'coding', 'office']).optional() }), z.array(anyObject),
    p => toolRegistry.list(p.pack)
  );

  add('tool.describe', z.strictObject({ name: id }), anyObject, p => toolRegistry.describe(p.name), {
    errors: [{ code: -32004, message: 'NOT_FOUND' }]
  });

  add('tool.invoke', z.strictObject({
    name: id,
    params: anyObject.default({}),
    workspaceId: id.optional(),
    sessionId: id.optional(),
    runId: id.optional()
  }), z.unknown(), async p => {
    const ws = p.workspaceId ? workspace(p.workspaceId) : undefined;
    return toolRegistry.invoke(p.name, p.params, {
      workspaceId: ws?.id,
      workspacePath: ws?.path,
      sessionId: p.sessionId,
      runId: p.runId
    });
  }, {
    errors: [
      { code: -32004, message: 'NOT_FOUND' },
      { code: -32020, message: 'PATH_OUTSIDE_WORKSPACE' },
      { code: -32030, message: 'WORKSPACE_REQUIRED' },
      { code: -32050, message: 'OFFICE_WORKER_ERROR' }
    ]
  });

  add('skill.list', z.strictObject({ workspaceId: id.optional() }), z.array(anyObject), p => {
    const ws = p.workspaceId ? workspace(p.workspaceId) : undefined;
    return listSkills(ws?.path);
  });

  add('skill.load', z.strictObject({ name: id, workspaceId: id.optional() }), anyObject, p => {
    const ws = p.workspaceId ? workspace(p.workspaceId) : undefined;
    const loaded = loadSkill(p.name, ws?.path);
    if (!loaded) throw new Fault(-32004, 'NOT_FOUND');
    return loaded;
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('result.list', z.strictObject({ workspaceId: id }), z.array(anyObject), p => {
    workspace(p.workspaceId);
    return db.prepare('SELECT id, workspaceId, runId, toolName, sourceFile, sheet, sourceRange, filtersJson, unit, summaryJson, createdAt FROM computation_results WHERE workspaceId=? ORDER BY createdAt DESC')
      .all(p.workspaceId)
      .map(r => ({
        id: String(r.id),
        workspaceId: String(r.workspaceId),
        runId: r.runId === null ? null : String(r.runId),
        toolName: String(r.toolName),
        sourceFile: String(r.sourceFile),
        sheet: r.sheet === null ? null : String(r.sheet),
        sourceRange: r.sourceRange === null ? null : String(r.sourceRange),
        filters: JSON.parse(String(r.filtersJson)),
        unit: r.unit === null ? null : String(r.unit),
        summary: JSON.parse(String(r.summaryJson)),
        createdAt: Number(r.createdAt)
      }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('result.get', z.strictObject({ resultId: id }), anyObject, p => {
    const r = required('SELECT * FROM computation_results WHERE id=?', p.resultId);
    return {
      id: String(r.id),
      workspaceId: String(r.workspaceId),
      runId: r.runId === null ? null : String(r.runId),
      toolName: String(r.toolName),
      sourceFile: String(r.sourceFile),
      sheet: r.sheet === null ? null : String(r.sheet),
      sourceRange: r.sourceRange === null ? null : String(r.sourceRange),
      filters: JSON.parse(String(r.filtersJson)),
      unit: r.unit === null ? null : String(r.unit),
      summary: JSON.parse(String(r.summaryJson)),
      rows: JSON.parse(String(r.rowsJson)),
      createdAt: Number(r.createdAt)
    };
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });

  add('verification.list', z.strictObject({ workspaceId: id, artifactId: id.optional() }), z.array(anyObject), p => {
    workspace(p.workspaceId);
    const rows = p.artifactId
      ? db.prepare('SELECT * FROM verification_records WHERE workspaceId=? AND artifactId=? ORDER BY createdAt DESC').all(p.workspaceId, p.artifactId)
      : db.prepare('SELECT * FROM verification_records WHERE workspaceId=? ORDER BY createdAt DESC').all(p.workspaceId);
    return rows.map(r => ({
      id: String(r.id),
      workspaceId: String(r.workspaceId),
      runId: r.runId === null ? null : String(r.runId),
      artifactId: r.artifactId === null ? null : String(r.artifactId),
      kind: String(r.kind),
      passed: Boolean(r.passed),
      issues: JSON.parse(String(r.issuesJson)),
      details: JSON.parse(String(r.detailsJson)),
      createdAt: Number(r.createdAt)
    }));
  }, { errors: [{ code: -32004, message: 'NOT_FOUND' }] });
}
