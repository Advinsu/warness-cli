// Office 工作簿工具集：Excel/CSV 结构探测、区间读取、可溯源聚合计算、报表合成、简报生成与交付验收。
import { randomUUID } from 'node:crypto';
import { z } from 'zod';
import { resolveWorkspacePath } from '../../store/paths.ts';
import { relPathSchema, requireWorkspace, ToolError, type ToolDeps } from '../types.ts';

const cellScalarSchema = z.union([z.string(), z.number(), z.boolean(), z.null()]);

export function registerWorkbookTools({ db, artifacts, officeWorker, register }: ToolDeps) {
  register({
    name: 'office.workbook.inspect',
    pack: 'office',
    description: '零模型检查 Excel/CSV 工作簿结构：工作表名、表头、行列数、单位提示与样本行',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      sampleRows: z.number().int().min(0).max(20).default(5)
    }),
    resultSchema: z.strictObject({
      file: z.string(),
      sheetCount: z.number().int().nonnegative(),
      sheets: z.array(z.record(z.string(), z.unknown()))
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      return officeWorker.invoke('workbook.inspect', { path: resolved.absPath, sampleRows: p.sampleRows });
    }
  });

  register({
    name: 'office.workbook.read_range',
    pack: 'office',
    description: '读取工作簿指定工作表和单元格范围的值与公式',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      sheet: z.string().optional(),
      range: z.string().default('A1:Z50')
    }),
    resultSchema: z.strictObject({
      file: z.string(),
      sheet: z.string(),
      range: z.string(),
      values: z.array(z.array(z.unknown())),
      formulas: z.array(z.array(z.unknown()))
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      return officeWorker.invoke('workbook.read_range', { path: resolved.absPath, sheet: p.sheet, range: p.range });
    }
  });

  register({
    name: 'office.workbook.aggregate',
    pack: 'office',
    description: '对工作簿执行过滤、分组与聚合计算，持久化可溯源的计算结果 ID（供简报、Excel、Word 与 PPT 共同引用）',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      sheet: z.string().optional(),
      headerRow: z.number().int().min(1).default(1),
      filters: z.array(z.strictObject({
        column: z.string().min(1),
        op: z.enum(['eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'in', 'contains']).default('eq'),
        value: z.unknown()
      })).default([]),
      groupBy: z.array(z.string().min(1)).default([]),
      metrics: z.array(z.strictObject({
        column: z.string().min(1),
        agg: z.enum(['sum', 'avg', 'count', 'min', 'max']).default('sum'),
        as: z.string().optional()
      })).min(1),
      unit: z.string().optional(),
      limit: z.number().int().min(1).max(500).default(100)
    }),
    resultSchema: z.strictObject({
      resultId: z.string(),
      engine: z.string(),
      sourceFile: z.string(),
      sheet: z.string(),
      sourceRange: z.string(),
      filters: z.array(z.record(z.string(), z.unknown())),
      unit: z.string().nullable(),
      summary: z.record(z.string(), z.unknown()),
      rows: z.array(z.record(z.string(), z.unknown()))
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      const res = await officeWorker.invoke('workbook.aggregate', {
        path: resolved.absPath,
        sheet: p.sheet,
        headerRow: p.headerRow,
        filters: p.filters,
        groupBy: p.groupBy,
        metrics: p.metrics,
        unit: p.unit,
        limit: p.limit
      }) as {
        engine: string;
        sourceFile: string;
        sheet: string;
        sourceRange: string;
        filters: unknown[];
        unit: string | null;
        summary: Record<string, unknown>;
        rows: Record<string, unknown>[];
      };
      // 聚合结果以独立 resultId 落库，作为跨产物（Excel/Word/PPT/简报）共享的数据血缘锚点
      const resultId = randomUUID();
      db.prepare(
        'INSERT INTO computation_results(id,workspaceId,runId,toolName,sourceFile,sheet,sourceRange,filtersJson,unit,summaryJson,rowsJson,createdAt) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)'
      ).run(
        resultId, workspaceId, ctx.runId ?? null, 'office.workbook.aggregate', resolved.relPath,
        res.sheet, res.sourceRange, JSON.stringify(res.filters), res.unit, JSON.stringify(res.summary), JSON.stringify(res.rows), Date.now()
      );
      return { resultId, ...res };
    }
  });

  register({
    name: 'office.workbook.compose',
    pack: 'office',
    description: '生成专业排版的 Excel(.xlsx) 工作簿（支持多工作表、冻结首行、数字格式、斑马纹、原生 =SUM/=AVERAGE 汇总行及单元格公式，并通过 LibreOffice 自动重算缓存值），写入产物版本层后可用 office.verify(kind="workbook") 验收。',
    paramsSchema: z.strictObject({
      outputRelPath: relPathSchema.regex(/\.xlsx$/i),
      accent: z.string().regex(/^[0-9a-fA-F]{6}$/).default('0F3D75'),
      resultIds: z.array(z.string().min(1)).default([]),
      sheets: z.array(z.strictObject({
        name: z.string().trim().min(1).max(31),
        title: z.string().max(120).optional(),
        subtitle: z.string().max(200).optional(),
        headers: z.array(z.string().min(1)).min(1).max(40),
        rows: z.array(z.array(cellScalarSchema)).max(5000),
        columnFormats: z.record(z.string(), z.string()).optional().describe('Map of header name or Excel column letter to format string, e.g. {"营收": "#,##0.00", "增速": "0.0%"}.'),
        summaryRow: z.enum(['sum', 'average']).optional().describe('Automatically append a native =SUM(...) or =AVERAGE(...) summary row for numeric columns.')
      })).min(1).max(16)
    }),
    resultSchema: z.strictObject({
      artifactId: z.string(),
      relPath: z.string(),
      version: z.number().int(),
      sha256: z.string(),
      sheetCount: z.number().int().positive(),
      hasFormulas: z.boolean(),
      resultIds: z.array(z.string())
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      for (const rid of p.resultIds) {
        const exists = db.prepare('SELECT 1 FROM computation_results WHERE id=? AND workspaceId=?').get(rid, workspaceId);
        if (!exists) throw new ToolError(-32004, 'COMPUTATION_RESULT_NOT_FOUND', { resultId: rid });
      }
      const res = await officeWorker.invoke('workbook.compose', {
        accent: p.accent,
        sheets: p.sheets
      }, 90_000) as { contentBase64: string; sheetCount: number; hasFormulas: boolean; mimeType: string };
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: output.relPath,
        data: Buffer.from(res.contentBase64, 'base64'),
        mimeType: res.mimeType,
        runId: ctx.runId,
        metadata: { tool: 'office.workbook.compose', sheetCount: res.sheetCount, hasFormulas: res.hasFormulas, resultIds: p.resultIds }
      });
      return {
        artifactId: saved.id,
        relPath: saved.relPath,
        version: saved.version,
        sha256: saved.sha256,
        sheetCount: res.sheetCount,
        hasFormulas: Boolean(res.hasFormulas),
        resultIds: p.resultIds
      };
    }
  });

  register({
    name: 'office.brief.generate',
    pack: 'office',
    description: '基于一个或多个计算结果 ID 生成可追溯的 Markdown 经营分析简报并写入产物版本层',
    paramsSchema: z.strictObject({
      outputRelPath: relPathSchema,
      title: z.string().min(1),
      resultIds: z.array(z.string().min(1)).min(1),
      sections: z.array(z.strictObject({ heading: z.string().min(1), body: z.string() })).default([]),
      pendingConfirmations: z.array(z.string()).default([])
    }),
    resultSchema: z.strictObject({
      artifactId: z.string(),
      relPath: z.string(),
      version: z.number().int(),
      sha256: z.string(),
      resultIds: z.array(z.string())
    }),
    async execute(p, ctx) {
      const { workspaceId } = requireWorkspace(ctx);
      const lines: string[] = [`# ${p.title}`, ''];
      for (const sec of p.sections) lines.push(`## ${sec.heading}`, '', sec.body, '');
      lines.push('## 数据来源与计算口径', '');
      for (const rid of p.resultIds) {
        const row = db.prepare('SELECT * FROM computation_results WHERE id=? AND workspaceId=?').get(rid, workspaceId) as {
          id: string; sourceFile: string; sheet: string | null; sourceRange: string | null; filtersJson: string; unit: string | null; summaryJson: string;
        } | undefined;
        if (!row) throw new ToolError(-32004, 'COMPUTATION_RESULT_NOT_FOUND', { resultId: rid });
        lines.push(`- **Result ID**: \`${row.id}\` | 来源: \`${row.sourceFile}\` (${row.sheet ?? '-'} ${row.sourceRange ?? ''}) | 单位: ${row.unit ?? '未注明'} | 筛选: \`${row.filtersJson}\` | 汇总: \`${row.summaryJson}\``);
      }
      if (p.pendingConfirmations.length) {
        lines.push('', '## 待业务确认事项', '');
        for (const item of p.pendingConfirmations) lines.push(`- ${item}`);
      }
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: p.outputRelPath,
        data: Buffer.from(lines.join('\n') + '\n', 'utf8'),
        mimeType: 'text/markdown; charset=utf-8',
        runId: ctx.runId,
        metadata: { tool: 'office.brief.generate', resultIds: p.resultIds }
      });
      return { artifactId: saved.id, relPath: saved.relPath, version: saved.version, sha256: saved.sha256, resultIds: p.resultIds };
    }
  });

  register({
    name: 'office.verify',
    pack: 'office',
    description: '对工作簿公式/重算/勾稽或 PPT 越界/截断/渲染进行交付前验收并持久化验收记录',
    paramsSchema: z.strictObject({
      kind: z.enum(['workbook', 'ppt']),
      relPath: relPathSchema,
      recalculate: z.boolean().default(true),
      renderPdf: z.boolean().default(true)
    }),
    resultSchema: z.strictObject({
      verificationId: z.string(),
      kind: z.enum(['workbook', 'ppt']),
      passed: z.boolean(),
      issues: z.array(z.record(z.string(), z.unknown())),
      details: z.record(z.string(), z.unknown())
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      const workerRes = await officeWorker.invoke(
        p.kind === 'workbook' ? 'verify.workbook' : 'verify.ppt',
        { path: resolved.absPath, recalculate: p.recalculate, renderPdf: p.renderPdf }
      ) as { passed: boolean; issues: Record<string, unknown>[]; [key: string]: unknown };

      const artRow = db.prepare('SELECT id FROM artifacts WHERE workspaceId=? AND relPath=?')
        .get(workspaceId, resolved.relPath) as { id: string } | undefined;
      const verificationId = randomUUID();
      const { passed, issues, ...details } = workerRes;
      db.prepare(
        'INSERT INTO verification_records(id,workspaceId,runId,artifactId,kind,passed,issuesJson,detailsJson,createdAt) VALUES(?,?,?,?,?,?,?,?,?)'
      ).run(verificationId, workspaceId, ctx.runId ?? null, artRow?.id ?? null, p.kind, passed ? 1 : 0, JSON.stringify(issues ?? []), JSON.stringify(details), Date.now());
      return { verificationId, kind: p.kind, passed: Boolean(passed), issues: issues ?? [], details };
    }
  });
}
