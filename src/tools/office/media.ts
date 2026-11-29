// Office 图像与商务图表工具集：本地图片预览/裁剪、受策略管控的联网搜图以及出版级统计图渲染。
import { z } from 'zod';
import { resolveWorkspacePath } from '../../store/paths.ts';
import { relPathSchema, requireWorkspace, ToolError, type ToolDeps } from '../types.ts';

export function registerMediaTools({ artifacts, officeWorker, register }: ToolDeps) {
  register({
    name: 'office.image.preview',
    pack: 'office',
    description: 'Inspect a source photo or screenshot before choosing its caption and placement.',
    paramsSchema: z.strictObject({ relPath: relPathSchema }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('image.preview', { path: resolveWorkspacePath(workspacePath, p.relPath).absPath });
    }
  });

  register({
    name: 'office.image.crop',
    pack: 'office',
    description: 'Create a separate PNG of the relevant region of a screenshot, preserving its source. Inspect the original first. Coordinates are fractions of the original width and height [left, top, right, bottom].',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      outputRelPath: relPathSchema.regex(/\.png$/i),
      box: z.tuple([z.number().min(0).max(1), z.number().min(0).max(1), z.number().min(0).max(1), z.number().min(0).max(1)])
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const src = resolveWorkspacePath(workspacePath, p.relPath);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      if (src.absPath.toLowerCase() === output.absPath.toLowerCase()) throw new ToolError(-32602, 'OUTPUT_IS_SOURCE');
      if (p.box[2] <= p.box[0] || p.box[3] <= p.box[1]) throw new ToolError(-32602, 'INVALID_CROP_BOX');
      const result = await officeWorker.invoke('image.crop', { path: src.absPath, box: p.box }) as { contentBase64: string };
      const saved = artifacts.writeArtifact({
        workspaceId, relPath: output.relPath, data: Buffer.from(result.contentBase64, 'base64'),
        mimeType: 'image/png', runId: ctx.runId, metadata: { source: src.relPath, box: p.box }
      });
      return { relPath: saved.relPath, artifactId: saved.id, source: src.relPath, box: p.box };
    }
  });

  register({
    name: 'office.image.search_web',
    pack: 'office',
    description: '联网检索并下载高分辨率、无图库水印的真实场景/行业配图（自动转码为安全 PNG 并记录来源），用于补充演示文稿或文档的行业实景配图。切勿拿网图冒充用户的软件界面截图或实验证据；当用户明示不要联网搜图或仅用本地素材时不可调用。',
    paramsSchema: z.strictObject({
      query: z.string().trim().min(2).max(120).describe('Specific descriptive search keywords (e.g. "智能制造自动化产线 机械臂" or "现代化集装箱港口航拍").'),
      englishQuery: z.string().trim().min(2).max(120).optional().describe('Optional English translation to tap open-license global photo catalogs.'),
      outputRelPath: relPathSchema.regex(/\.png$/i).describe('Workspace relative PNG path to save (e.g. "assets/web_factory.png").'),
      minWidth: z.number().int().min(500).max(2400).default(720)
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      // 二次兜底：即使绕过 toPiTools 通过 tool.invoke 直接调用，也严格遵守禁网搜图策略
      if (ctx.allowWebImages === false) {
        throw new ToolError(-32004, 'WEB_IMAGE_SEARCH_DISABLED_BY_USER', {
          reason: 'The user or workspace policy disabled web image search for this run. Use local assets, native charts, or office.visual.render instead.'
        });
      }
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      const fetched = await officeWorker.invoke('image.search_web', {
        query: p.query,
        englishQuery: p.englishQuery,
        minWidth: p.minWidth
      }, 45_000) as {
        contentBase64: string; width: number; height: number;
        sourceUrl: string; sourceProvider: string; license: string; title: string;
      };
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: output.relPath,
        data: Buffer.from(fetched.contentBase64, 'base64'),
        mimeType: 'image/png',
        runId: ctx.runId,
        metadata: {
          tool: 'office.image.search_web',
          query: p.query,
          sourceUrl: fetched.sourceUrl,
          provider: fetched.sourceProvider,
          license: fetched.license
        }
      });
      return {
        artifactId: saved.id,
        relPath: saved.relPath,
        width: fetched.width,
        height: fetched.height,
        sourceProvider: fetched.sourceProvider,
        license: fetched.license,
        sourceUrl: fetched.sourceUrl,
        title: fetched.title
      };
    }
  });

  register({
    name: 'office.visual.render',
    pack: 'office',
    description: '生成出版级高分辨率（240 DPI）商务数据配图 PNG（支持 combo 柱+折线双轴增速图、waterfall 营收/利润增减拆解瀑布图、radar 多维能力雷达图），自动匹配母版主色，可嵌入演示稿或 Word 报告。',
    paramsSchema: z.strictObject({
      kind: z.enum(['combo', 'waterfall', 'radar']).default('combo'),
      outputRelPath: relPathSchema.regex(/\.png$/i),
      accent: z.string().regex(/^[0-9a-fA-F]{6}$/).default('0F3D75'),
      title: z.string().max(80).optional(),
      unit: z.string().max(30).optional(),
      categories: z.array(z.string()).min(2).max(12),
      series: z.array(z.strictObject({
        name: z.string(),
        values: z.array(z.number()).min(2).max(12)
      })).max(3).default([]),
      lineValues: z.array(z.number()).max(12).optional().describe('Secondary axis line values (e.g. YoY growth %) for combo chart.'),
      lineName: z.string().optional(),
      values: z.array(z.number()).max(12).optional().describe('Step values for waterfall chart (start baseline, +deltas/-deltas, final total).'),
      isTotal: z.array(z.boolean()).max(12).optional().describe('Boolean flags marking baseline/subtotal/final bars in waterfall chart.')
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      if (p.kind === 'waterfall' && (!p.values || p.values.length !== p.categories.length)) {
        throw new ToolError(-32602, 'WATERFALL_VALUES_MISMATCH');
      }
      if (p.kind !== 'waterfall' && (!p.series.length || p.series.some((s: any) => s.values.length !== p.categories.length))) {
        throw new ToolError(-32602, 'SERIES_VALUES_MISMATCH');
      }
      const rendered = await officeWorker.invoke('visual.render', p, 45_000) as {
        contentBase64: string; width: number; height: number;
      };
      const saved = artifacts.writeArtifact({
        workspaceId,
        relPath: output.relPath,
        data: Buffer.from(rendered.contentBase64, 'base64'),
        mimeType: 'image/png',
        runId: ctx.runId,
        metadata: { tool: 'office.visual.render', kind: p.kind }
      });
      return {
        artifactId: saved.id,
        relPath: saved.relPath,
        width: rendered.width,
        height: rendered.height
      };
    }
  });
}
