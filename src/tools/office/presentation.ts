// Office 演示文稿工具集：PPT 模板采集、页面合成与局部替换、单页/多页渲染、图片精准替换及双层视觉审稿。
import { z } from 'zod';
import { resolveWorkspacePath } from '../../store/paths.ts';
import { relPathSchema, requireWorkspace, ToolError, type ToolDeps } from '../types.ts';

const slideItemSchema = z.strictObject({
  heading: z.string(),
  body: z.string().default(''),
  badge: z.string().optional(),
  subtitle: z.string().optional().describe('Optional short colored secondary tag under heading (e.g. "Q4 重点突破" or "Phase 01").'),
  metric: z.string().optional().describe('Headline KPI number or delta (e.g. "1.28 亿", "+24.6%", "99.2%") for kpi, chart, gallery, or image(bento) layouts.'),
  imageRelPath: relPathSchema.optional().describe('Per-card image path for gallery layout (2–4 magazine photo/chart cards on one slide).'),
  side: z.enum(['left', 'right']).optional().describe('Explicit column assignment for asymmetric split layouts (e.g. 3 left challenges vs 2 right initiatives).')
});

export function registerPresentationTools({ db, artifacts, officeWorker, register }: ToolDeps) {
  register({
    name: 'office.ppt.inspect_template',
    pack: 'office',
    description: '自动采集企业 PPT 模板的主题色板（detectedAccent / palette）、深浅色极性（isDarkContent）、圆角/直角几何风格（cornerStyle）、字体族、页眉避让区及各样页角色（cover / section_toc / content / closing）',
    paramsSchema: z.strictObject({ relPath: relPathSchema }),
    resultSchema: z.strictObject({
      file: z.string(),
      slideCount: z.number().int().nonnegative(),
      detectedAccent: z.string().optional(),
      styleProfile: z.record(z.string(), z.unknown()).optional(),
      layouts: z.array(z.record(z.string(), z.unknown())),
      slides: z.array(z.record(z.string(), z.unknown()))
    }),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('ppt.inspect_template', { path: resolveWorkspacePath(workspacePath, p.relPath).absPath });
    }
  });

  register({
    name: 'office.ppt.render',
    pack: 'office',
    description: '基于企业 PPT 模板生成或局部修改指定页面，保留可编辑元素，并经产物版本层保存副本',
    paramsSchema: z.strictObject({
      templateRelPath: relPathSchema,
      outputRelPath: relPathSchema,
      resultIds: z.array(z.string().min(1)).default([]),
      edits: z.array(z.strictObject({
        slideNumber: z.number().int().min(1),
        title: z.string().optional(),
        shapeUpdates: z.array(z.strictObject({
          shapeIndex: z.number().int().nonnegative().optional(),
          shapeName: z.string().optional(),
          text: z.string()
        })).optional(),
        replaceText: z.record(z.string(), z.string()).optional()
      })).default([]),
      addSlides: z.array(z.strictObject({
        layoutIndex: z.number().int().nonnegative().default(1),
        title: z.string().optional(),
        bullets: z.array(z.string()).default([])
      })).default([])
    }),
    resultSchema: z.strictObject({
      artifactId: z.string(),
      relPath: z.string(),
      version: z.number().int(),
      sha256: z.string(),
      slideCount: z.number().int().nonnegative(),
      touchedSlides: z.array(z.number().int()),
      resultIds: z.array(z.string())
    }),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const tpl = resolveWorkspacePath(workspacePath, p.templateRelPath);
      const res = await officeWorker.invoke('ppt.render', {
        templatePath: tpl.absPath, edits: p.edits, addSlides: p.addSlides
      }) as { slideCount: number; touchedSlides: number[]; contentBase64: string; mimeType: string };
      const saved = artifacts.writeArtifact({
        workspaceId, relPath: p.outputRelPath, data: Buffer.from(res.contentBase64, 'base64'),
        mimeType: res.mimeType, runId: ctx.runId,
        metadata: { tool: 'office.ppt.render', templateRelPath: tpl.relPath, resultIds: p.resultIds, touchedSlides: res.touchedSlides }
      });
      return {
        artifactId: saved.id, relPath: saved.relPath, version: saved.version, sha256: saved.sha256,
        slideCount: res.slideCount, touchedSlides: res.touchedSlides, resultIds: p.resultIds
      };
    }
  });

  register({
    name: 'office.ppt.compose',
    pack: 'office',
    description: '生成自动继承母版主题色板、深浅极性与圆角/直角风格的高管级可编辑演示稿。可不传 accent 由引擎自动采集母版 styleProfile。多样化图文与数据版式（严禁连续使用左图右三框）：gallery 多图杂志画廊/双图并列对比（每项设 item.imageRelPath）；image 支持 4 种空间构图（imageLayout: "bento"、"top_banner"、"overlay"、"side"；默认 auto 自动轮换防重样）；chart 原生可编辑柱/线/条/环图；timeline 时间轴路线图；bento 上排支柱+下排机制；split 非对称对比；flow 横向流程；diagram 拓扑/多层架构栈；kpi 指标看板；table 明细表。',
    paramsSchema: z.strictObject({
      templateRelPath: relPathSchema,
      outputRelPath: relPathSchema,
      resultIds: z.array(z.string().min(1)).default([]).describe('Optional computation_results IDs referenced on data slides for cross-artifact lineage.'),
      requiredImages: z.array(relPathSchema).optional().describe('Only images the user explicitly requires.'),
      replacePages: z.array(z.number().int().positive()).min(1).optional().describe('Replace only these pages in a previously generated deck. Set templateRelPath to the actual draft path, never the original template.'),
      accent: z.string().regex(/^[0-9a-fA-F]{6}$/).optional().describe('Optional brand primary hex override; omit to auto-inherit the template theme palette & style.'),
      slides: z.array(z.strictObject({
        referenceSlide: z.number().int().positive(),
        retainShapes: z.array(z.number().int().nonnegative()).optional(),
        layout: z.enum(['cover', 'section_toc', 'closing', 'rows', 'columns', 'split', 'kpi', 'flow', 'timeline', 'diagram', 'bento', 'showcase', 'chart', 'image', 'gallery', 'matrix', 'table', 'transition', 'figure']),
        activeIndex: z.number().int().positive().optional(),
        diagramStyle: z.enum(['hub', 'layered']).optional(),
        imageLayout: z.enum(['auto', 'side', 'top_banner', 'bento', 'overlay']).optional(),
        imageFrame: z.enum(['auto', 'light', 'dark', 'window']).optional(),
        leftTitle: z.string().optional(),
        rightTitle: z.string().optional(),
        section: z.string().optional(),
        title: z.string().min(1),
        lead: z.string().optional(),
        takeaway: z.string().optional(),
        table: z.strictObject({ headers: z.array(z.string()).min(2).max(6), rows: z.array(z.array(z.string())).min(1).max(8) }).optional(),
        chartSpec: z.strictObject({
          kind: z.enum(['column', 'bar', 'line', 'donut']).default('column'),
          categories: z.array(z.string()).min(2).max(12),
          series: z.array(z.strictObject({ name: z.string(), values: z.array(z.number()).min(2).max(12) })).min(1).max(4),
          unit: z.string().optional()
        }).optional(),
        items: z.array(slideItemSchema).max(8).default([]),
        bottomItems: z.array(slideItemSchema).max(3).optional(),
        summaryCard: slideItemSchema.optional(),
        showcase: z.strictObject({
          windowTitle: z.string().optional(),
          leftTitle: z.string().optional(),
          leftLines: z.array(z.string()).max(10).optional(),
          centerTitle: z.string().optional(),
          centerNodes: z.array(z.string()).min(2).max(5).optional(),
          rightTitle: z.string().optional(),
          rightLines: z.array(z.string()).max(8).optional()
        }).optional(),
        imageRelPath: relPathSchema.optional(),
        imageMarkers: z.array(z.strictObject({ x: z.number().min(0).max(1), y: z.number().min(0).max(1) })).min(1).max(4).optional(),
        imageSide: z.enum(['left', 'right']).optional(),
        imageFit: z.enum(['contain', 'cover']).optional(),
        caption: z.string().optional(),
        notes: z.string().optional()
      })).min(1).max(80)
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const template = resolveWorkspacePath(workspacePath, p.templateRelPath);
      const output = resolveWorkspacePath(workspacePath, p.outputRelPath);
      const samePath = template.absPath.toLowerCase() === output.absPath.toLowerCase();
      const sourceHash = p.replacePages ? artifacts.diskHash(template.absPath) : undefined;
      const tracked = p.replacePages && db.prepare(
        'SELECT id FROM artifacts WHERE workspaceId=? AND relPath=? AND deleted=0 AND latestHash=?'
      ).get(workspaceId, template.relPath, sourceHash ?? null);
      // 局部替换 (`replacePages`) 必须作用于已纳管的草稿版本，禁止直接覆写原始企业母版
      if (p.replacePages && ctx.runId && !tracked) {
        throw new ToolError(-32602, 'REPLACEMENT_REQUIRES_GENERATED_DRAFT', {
          source: template.relPath, action: 'Use the path of the previously generated, versioned PPTX as templateRelPath'
        });
      }
      if (samePath && !tracked) throw new ToolError(-32602, 'OUTPUT_IS_TEMPLATE');
      const slides = p.slides.map((s: any) => {
        if (['image', 'figure'].includes(s.layout) && !s.imageRelPath)
          throw new ToolError(-32602, 'IMAGE_REQUIRED', { title: s.title, field: 'imageRelPath' });
        if (['rows', 'columns', 'split', 'kpi', 'flow', 'timeline', 'diagram', 'bento', 'gallery', 'matrix', 'section_toc'].includes(s.layout) && !s.items.length)
          throw new ToolError(-32602, 'SLIDE_ITEMS_REQUIRED', { title: s.title, field: 'items', min: 1 });
        if (s.layout === 'chart' && !s.chartSpec && !s.items.length)
          throw new ToolError(-32602, 'CHART_CONTENT_REQUIRED', { title: s.title });
        if (s.chartSpec && s.chartSpec.series.some((sr: any) => sr.values.length !== s.chartSpec.categories.length))
          throw new ToolError(-32602, 'CHART_SERIES_LENGTH_MISMATCH', { title: s.title });
        if (s.layout === 'showcase' && !s.imageRelPath && !s.showcase && !s.items.length)
          throw new ToolError(-32602, 'SHOWCASE_CONTENT_REQUIRED', { title: s.title });
        if (s.imageMarkers && (s.layout !== 'image' || s.imageFit === 'cover' || s.imageMarkers.length !== s.items.length))
          throw new ToolError(-32602, 'INVALID_IMAGE_MARKERS', { title: s.title, action: 'Use image with contain and one marker per item' });
        if (s.layout === 'table' && (!s.table || s.table.rows.some((row: string[]) => row.length !== s.table.headers.length)))
          throw new ToolError(-32602, 'SLIDE_TABLE_REQUIRED', { title: s.title, field: 'table' });
        if (['rows', 'image', 'timeline'].includes(s.layout) && s.items.length > 6)
          throw new ToolError(-32602, 'TOO_MANY_ITEMS', { title: s.title, max: 6 });
        if (['columns', 'gallery'].includes(s.layout) && s.items.length > 4)
          throw new ToolError(-32602, 'TOO_MANY_ITEMS', { title: s.title, max: 4 });
        if (s.layout === 'flow' && s.items.length > 5)
          throw new ToolError(-32602, 'TOO_MANY_ITEMS', { title: s.title, max: 5 });
        const mappedItems = (s.items ?? []).map((it: any) => ({
          ...it,
          imagePath: it.imageRelPath ? resolveWorkspacePath(workspacePath, it.imageRelPath).absPath : undefined
        }));
        return { ...s, items: mappedItems, imagePath: s.imageRelPath && resolveWorkspacePath(workspacePath, s.imageRelPath).absPath };
      });
      const requiredImages = (p.requiredImages ?? []).map((source: string) => {
        const resolved = resolveWorkspacePath(workspacePath, source);
        return { source: resolved.relPath, path: resolved.absPath };
      });
      const result = await officeWorker.invoke('ppt.compose', {
        templatePath: template.absPath, slides, requiredImages, accent: p.accent, replacePages: p.replacePages
      }) as { contentBase64: string; slideCount: number; regressionPassed?: boolean; regressionIssues?: unknown[] };
      const saved = artifacts.writeArtifact({
        workspaceId, relPath: output.relPath, data: Buffer.from(result.contentBase64, 'base64'),
        runId: ctx.runId, mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        expectedHash: samePath ? sourceHash : undefined,
        metadata: { tool: 'office.ppt.compose', template: p.templateRelPath, resultIds: p.resultIds }
      });
      return {
        artifactId: saved.id,
        relPath: saved.relPath,
        version: saved.version,
        slideCount: result.slideCount,
        resultIds: p.resultIds,
        regressionPassed: result.regressionPassed ?? true,
        regressionIssues: result.regressionIssues ?? [],
        nextStep: (result.regressionIssues?.length)
          ? 'Fix the flagged slides in-place using replacePages with this outputRelPath as templateRelPath, then run office.verify and office.ppt.audit.'
          : (ctx.reviewSlides ? 'Run office.verify and office.ppt.audit before final delivery.' : 'Run office.verify before final delivery.')
      };
    }
  });

  register({
    name: 'office.ppt.preview',
    pack: 'office',
    description: 'Render one PowerPoint slide as a PNG for visual review.',
    paramsSchema: z.strictObject({ relPath: relPathSchema, slideNumber: z.number().int().positive() }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('ppt.preview', { path: resolveWorkspacePath(workspacePath, p.relPath).absPath, slideNumber: p.slideNumber }, 120_000);
    }
  });

  register({
    name: 'office.ppt.review_pages',
    pack: 'office',
    description: 'Render 1–5 key slides in one pass at full preview resolution. Check legibility, evidence, and consistency before delivery.',
    paramsSchema: z.strictObject({ relPath: relPathSchema, slideNumbers: z.array(z.number().int().positive()).min(1).max(5) }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('ppt.preview', { path: resolveWorkspacePath(workspacePath, p.relPath).absPath, slideNumbers: p.slideNumbers }, 120_000);
    }
  });

  register({
    name: 'office.ppt.objects',
    pack: 'office',
    description: 'List pictures and their slide/object IDs, bounds, source paths and deck version hash before a targeted edit.',
    paramsSchema: z.strictObject({ relPath: relPathSchema, slideNumber: z.number().int().positive() }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      return officeWorker.invoke('ppt.objects', { ...p, path: resolveWorkspacePath(workspacePath, p.relPath).absPath });
    }
  });

  register({
    name: 'office.ppt.replace_picture',
    pack: 'office',
    description: 'Replace only the identified picture in-place, preserving slide geometry and other pages. Requires the hash returned by office.ppt.objects.',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      slideId: z.number().int().positive(),
      objectId: z.number().int().positive(),
      deckHash: z.string().regex(/^[a-f0-9]{64}$/),
      imageRelPath: relPathSchema
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspaceId, workspacePath } = requireWorkspace(ctx);
      const path = resolveWorkspacePath(workspacePath, p.relPath);
      const image = resolveWorkspacePath(workspacePath, p.imageRelPath);
      const result = await officeWorker.invoke('ppt.replace_picture', {
        ...p, path: path.absPath, imagePath: image.absPath, imageRelPath: image.relPath
      }) as { contentBase64: string };
      return artifacts.writeArtifact({
        workspaceId, relPath: path.relPath, expectedHash: p.deckHash, runId: ctx.runId,
        data: Buffer.from(result.contentBase64, 'base64'),
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
        metadata: { tool: 'office.ppt.replace_picture', slideId: p.slideId, objectId: p.objectId, source: image.relPath }
      });
    }
  });

  register({
    name: 'office.ppt.audit',
    pack: 'office',
    description: '在独立视觉上下文中执行“全稿缩略总览图 + 关键页高清图”双层回归审稿。交付前必须调用，用于自动检查遮挡截图文字、半截空白卡片、章节过渡页缺漏、缺少核心成果视觉图、封底口令错位及图文不一致等问题。',
    paramsSchema: z.strictObject({
      relPath: relPathSchema,
      slideNumbers: z.array(z.number().int().positive()).max(5).default([]),
      audienceAndPurpose: z.string().min(1).max(1200)
    }),
    resultSchema: z.unknown(),
    async execute(p, ctx) {
      const { workspacePath } = requireWorkspace(ctx);
      const review = ctx.reviewSlides;
      if (!review) throw new ToolError(-32004, 'VISUAL_REVIEW_UNAVAILABLE');
      const slideNumbers = [...new Set<number>(p.slideNumbers)];
      const bundle = await officeWorker.invoke('ppt.preview', {
        path: resolveWorkspacePath(workspacePath, p.relPath).absPath,
        contactSheet: true,
        slideNumbers
      }, 120_000) as {
        totalSlides: number;
        sheets: { range: string; contentBase64: string }[];
        focusPages: { slideNumber: number; contentBase64: string }[];
      };
      const tasks: Array<{ label: string; slideNumber?: number; prompt: string; image: string }> = [];
      for (const sheet of bundle.sheets) {
        tasks.push({
          label: `Overview (${sheet.range}/${bundle.totalSlides})`,
          prompt: `Audience and purpose: ${p.audienceAndPurpose}\nThis contact sheet shows slides ${sheet.range} of ${bundle.totalSlides} with slide numbers underneath each thumbnail.\nAudit structure, visual balance, and narrative flow:\n1. Do section divider slides cover all chapters listed in the TOC?\n2. Do chapters explaining a visual product/graph/system show at least one visual or diagram view rather than only text lists?\n3. Are any cards leaving >60% blank bottom space, titles orphan-wrapping 1-2 chars, or closing slide showing mid-talk call-to-action?\nReport concrete slide numbers and surgical fixes via replacePages, or state PASS.`,
          image: sheet.contentBase64
        });
      }
      for (const page of bundle.focusPages) {
        tasks.push({
          label: `Slide ${page.slideNumber}`,
          slideNumber: page.slideNumber,
          prompt: `Audience and purpose: ${p.audienceAndPurpose}\nThis image is rendered slide ${page.slideNumber}. Audit only this slide:\n1. Do any callout markers/badges cover or obscure text, avatars, or key UI controls inside the screenshot?\n2. Does any card text hit/cross the card bottom border, or expose raw internal code variable names to non-technical audiences, or misread text inside the screenshot?\nState what is visible and give a concrete surgical repair, or state PASS.`,
          image: page.contentBase64
        });
      }
      const results = [];
      const runOne = async (item: typeof tasks[number]) => {
        try {
          const critique = await review(item.prompt, [{ type: 'image', mimeType: 'image/png', data: item.image }]);
          return { target: item.label, slideNumber: item.slideNumber ?? null, status: 'reviewed', critique };
        } catch (error) {
          return {
            target: item.label, slideNumber: item.slideNumber ?? null, status: 'unavailable',
            reason: error instanceof ToolError ? error.message : 'VISUAL_REVIEW_FAILED'
          };
        }
      };
      // 限制视觉审稿并发度为 2，避免一次性并发过多大图请求触发模型限流或超时
      for (let i = 0; i < tasks.length; i += 2) {
        results.push(...await Promise.all(tasks.slice(i, i + 2).map(runOne)));
      }
      return {
        totalSlides: bundle.totalSlides,
        slideNumbers,
        reviews: results,
        critique: results.map(r => `${r.target}: ${r.critique ?? r.reason}`).join('\n\n')
      };
    }
  });
}
