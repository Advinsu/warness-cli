// Office 文档与归档工具集：Word 提取/排版合成、ZIP 归档只读探测以及图谱 JSON 检查与渲染。
import { z } from 'zod';
import { resolveWorkspacePath } from '../../store/paths.ts';
import { relPathSchema, requireWorkspace, ToolError, type ToolDeps } from '../types.ts';

export function registerDocumentTools({ db, artifacts, officeWorker, register }: ToolDeps) {
  register({
    name: 'office.word.extract',
    pack: 'office',
    description: '提取 Word(.docx) 文档段落、表格、内嵌图片数量，可选将文档内嵌高清配图导出到工作区供演示稿复用',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      keywords: z.array(z.string().min(1)).default([]),
      extractImagesDir: relPathSchema.optional().describe('Optional relative folder (e.g. "assets/word") to save embedded figures from the .docx as PNG artifacts.')
    }),
    resultSchema: z.strictObject({
      file: z.string(),
      paragraphCount: z.number().int().nonnegative(),
      tableCount: z.number().int().nonnegative(),
      embeddedImageCount: z.number().int().nonnegative(),
      extractedImages: z.array(z.strictObject({
        relPath: z.string(),
        width: z.number().int(),
        height: z.number().int()
      })).default([]),
      matchedParagraphs: z.array(z.record(z.string(), z.unknown())),
      tables: z.array(z.record(z.string(), z.unknown()))
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const resolved = resolveWorkspacePath(workspacePath, p.relPath);
      const raw = await officeWorker.invoke('word.extract', {
        path: resolved.absPath,
        keywords: p.keywords,
        extractImages: Boolean(p.extractImagesDir)
      }) as {
        file: string;
        paragraphCount: number;
        tableCount: number;
        embeddedImageCount?: number;
        embeddedImages?: Array<{ index: number; width: number; height: number; contentBase64?: string }>;
        matchedParagraphs: Record<string, unknown>[];
        tables: Record<string, unknown>[];
      };
      const extractedImages: Array<{ relPath: string; width: number; height: number }> = [];
      if (p.extractImagesDir && raw.embeddedImages?.length) {
        for (const img of raw.embeddedImages) {
          if (!img.contentBase64) continue;
          const outTarget = resolveWorkspacePath(workspacePath, `${p.extractImagesDir.replace(/[\\/]+$/, '')}/doc_fig_${img.index}.png`);
          const saved = artifacts.writeArtifact({
            workspaceId,
            relPath: outTarget.relPath,
            data: Buffer.from(img.contentBase64, 'base64'),
            mimeType: 'image/png',
            runId: ctx.runId,
            metadata: { tool: 'office.word.extract', source: resolved.relPath, figureIndex: img.index }
          });
          extractedImages.push({ relPath: saved.relPath, width: img.width, height: img.height });
        }
      }
      return {
        file: raw.file,
        paragraphCount: raw.paragraphCount,
        tableCount: raw.tableCount,
        embeddedImageCount: raw.embeddedImageCount ?? 0,
        extractedImages,
        matchedParagraphs: raw.matchedParagraphs,
        tables: raw.tables
      };
    }
  });

  register({
    name: 'office.word.compose',
    pack: 'office',
    description: '生成正式排版的 Word(.docx) 分析报告/方案书（含主副标题、章节编号、结论高亮框、要点正文、斑马纹表格、内嵌高清图表/照片及计算结果 ID 数据血缘附录），写入产物版本层。',
    paramsSchema: z.strictObject({
      outputRelPath: relPathSchema.regex(/\.docx$/i),
      title: z.string().trim().min(1).max(160),
      subtitle: z.string().max(240).optional(),
      accent: z.string().regex(/^[0-9a-fA-F]{6}$/).default('0F3D75'),
      resultIds: z.array(z.string().min(1)).default([]),
      sections: z.array(z.strictObject({
        heading: z.string().trim().min(1).max(160),
        callout: z.string().max(600).optional(),
        body: z.string().default(''),
        table: z.strictObject({
          headers: z.array(z.string().min(1)).min(2).max(12),
          rows: z.array(z.array(z.string())).min(1).max(200)
        }).optional(),
        imageRelPath: relPathSchema.optional(),
        imageCaption: z.string().max(200).optional()
      })).min(1).max(30)
    }),
    resultSchema: z.strictObject({
      artifactId: z.string(),
      relPath: z.string(),
      version: z.number().int(),
      sha256: z.string(),
      sectionCount: z.number().int().positive(),
      resultIds: z.array(z.string())
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      const lineageLines: string[] = [];
      for (const rid of p.resultIds) {
        const row = db.prepare('SELECT id, sourceFile, sheet, sourceRange, unit, summaryJson FROM computation_results WHERE id=? AND workspaceId=?')
          .get(rid, workspaceId) as { id: string; sourceFile: string; sheet: string | null; sourceRange: string | null; unit: string | null; summaryJson: string } | undefined;
        if (!row) throw new ToolError(-32004, 'COMPUTATION_RESULT_NOT_FOUND', { resultId: rid });
        lineageLines.push(`• Result ${row.id}: ${row.sourceFile} (${row.sheet ?? '-'} ${row.sourceRange ?? ''}) | 单位: ${row.unit ?? '未注明'} | 汇总: ${row.summaryJson}`);
      }
      const mappedSections = p.sections.map((s: any) => ({
        ...s,
        imagePath: s.imageRelPath ? resolveWorkspacePath(workspacePath, s.imageRelPath).absPath : undefined
      }));
      const res = await officeWorker.invoke('word.compose', {
        title: p.title,
        subtitle: p.subtitle,
        accent: p.accent,
        sections: mappedSections,
        lineageLines
      }, 60_000) as { sectionCount: number; contentBase64: string; mimeType: string };
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: output.relPath,
        data: Buffer.from(res.contentBase64, 'base64'),
        mimeType: res.mimeType,
        runId: ctx.runId,
        metadata: { tool: 'office.word.compose', sectionCount: res.sectionCount, resultIds: p.resultIds }
      });
      return {
        artifactId: saved.id,
        relPath: saved.relPath,
        version: saved.version,
        sha256: saved.sha256,
        sectionCount: res.sectionCount,
        resultIds: p.resultIds
      };
    }
  });

  register({
    name: 'office.archive.inspect',
    pack: 'office',
    description: '列出 ZIP 内素材，可按成员名读取少量文本证据，无需解压或执行内容。',
    paramsSchema: z.strictObject({ relPath: relPathSchema, members: z.array(z.string()).max(6).default([]) }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('archive.inspect', { path: resolveWorkspacePath(workspacePath, p.relPath).absPath, members: p.members });
    }
  });

  register({
    name: 'office.graph.inspect',
    pack: 'office',
    description: 'Inspect a ZIP containing a graph.json with nodes and edges. Returns real counts and example IDs by node type.',
    paramsSchema: z.strictObject({ relPath: relPathSchema, member: z.string().optional() }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('graph.inspect', { ...p, path: resolveWorkspacePath(workspacePath, p.relPath).absPath });
    }
  });

  register({
    name: 'office.graph.render',
    pack: 'office',
    description: 'Generate a PNG from the actual ZIP graph. overview shows source structure and counts; local shows labeled direct links and original evidence. Use returned relPath in PPT compose.',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      member: z.string().optional(),
      view: z.enum(['overview', 'local']),
      focusId: z.string().optional(),
      outputRelPath: relPathSchema.regex(/\.png$/i)
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const source = resolveWorkspacePath(workspacePath, p.relPath);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      // 防止渲染输出覆写原始 ZIP 归档源文件
      if (source.absPath.toLowerCase() === output.absPath.toLowerCase()) throw new ToolError(-32602, 'OUTPUT_IS_SOURCE');
      const { contentBase64, ...metadata } = await officeWorker.invoke('graph.render', { ...p, path: source.absPath }) as { contentBase64: string; member: string };
      const saved = artifacts.writeArtifact({
        workspaceId, relPath: output.relPath, data: Buffer.from(contentBase64, 'base64'),
        mimeType: 'image/png', runId: ctx.runId, metadata: { source: source.relPath, ...metadata }
      });
      return { artifactId: saved.id, relPath: saved.relPath, ...metadata };
    }
  });
}
