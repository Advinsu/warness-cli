// 统一工具注册表：汇聚 core/coding/office 工具包，并按能力开关与只读白名单适配为 pi-agent 工具协议。
import { createWorkspaceMcp } from './workspace-mcp.ts';
import type { DatabaseSync } from 'node:sqlite';
import { z } from 'zod';
import type { ArtifactManager } from '../store/organize.ts';
import { registerCodingTools } from './coding.ts';
import { registerCoreTools } from './core.ts';
import { registerDocumentTools } from './office/document.ts';
import { registerMediaTools } from './office/media.ts';
import { registerPresentationTools } from './office/presentation.ts';
import type { OfficeWorkerClient } from './office/worker-client.ts';
import { registerWorkbookTools } from './office/workbook.ts';
import { ToolError, type ToolContext, type ToolDefinition, type ToolPack } from './types.ts';

export { ToolError, type ToolContext, type ToolDefinition, type ToolPack };

const EXPLORE_READ_ONLY_TOOLS = new Set([
  'fs.list',
  'fs.read',
  'fs.search',
  'office.workbook.inspect',
  'office.workbook.read_range',
  'office.word.extract',
  'office.archive.inspect',
  'office.graph.inspect',
  'office.ppt.inspect_template'
]);

export function createToolRegistry(deps: {
  db: DatabaseSync;
  artifacts: ArtifactManager;
  officeWorker: OfficeWorkerClient;
}) {
  const tools = new Map<string, ToolDefinition>();
  const mcp = createWorkspaceMcp();
  const register = (def: ToolDefinition) => { tools.set(def.name, def); };
  const toolDeps = { ...deps, register };

  registerCoreTools(toolDeps);
  registerCodingTools(toolDeps, mcp.shellCredentials);
  registerWorkbookTools(toolDeps);
  registerDocumentTools(toolDeps);
  registerMediaTools(toolDeps);
  registerPresentationTools(toolDeps);

  function list(pack?: ToolPack) {
    return Array.from(tools.values())
      .filter(t => !pack || t.pack === pack)
      .map(t => ({ name: t.name, pack: t.pack, description: t.description }));
  }

  function describe(name: string) {
    const t = tools.get(name);
    if (!t) throw new ToolError(-32004, 'TOOL_NOT_FOUND', { name });
    return {
      name: t.name,
      pack: t.pack,
      description: t.description,
      params: z.toJSONSchema(t.paramsSchema, { io: 'input' }),
      result: z.toJSONSchema(t.resultSchema, { io: 'output' })
    };
  }

  async function invoke(name: string, rawParams: unknown, ctx: ToolContext) {
    const t = tools.get(name);
    if (!t) throw new ToolError(-32004, 'TOOL_NOT_FOUND', { name });
    const parsed = t.paramsSchema.parse(rawParams ?? {});
    return t.execute(parsed, ctx);
  }

  function wrapPiTool(t: ToolDefinition, ctx: ToolContext) {
    return {
      // OpenAI Function Calling 工具名不允许含点号，暴露给模型时映射为双下划线
      name: t.name.replaceAll('.', '__'),
      label: t.name,
      description: t.description,
      parameters: z.toJSONSchema(t.paramsSchema, { io: 'input' }) as any,
      async execute(_toolCallId: string, params: unknown) {
        let result: unknown;
        try {
          result = await invoke(t.name, params, ctx);
        } catch (error) {
          if (error instanceof ToolError && error.data) {
            throw Error(JSON.stringify({ code: error.code, reason: error.message, detail: error.data }));
          }
          throw error;
        }
        if (t.name === 'office.ppt.review_pages') {
          const pages = result as { slideNumber: number; contentBase64: string }[];
          return {
            content: pages.flatMap(page => [
              { type: 'text' as const, text: 'Slide ' + page.slideNumber },
              { type: 'image' as const, mimeType: 'image/png', data: page.contentBase64 }
            ]),
            details: { slideNumbers: pages.map(page => page.slideNumber) }
          };
        }
        if (['office.ppt.preview', 'office.image.preview'].includes(t.name)) {
          const { contentBase64 } = result as { contentBase64: string };
          return {
            content: [{ type: 'image' as const, mimeType: 'image/png', data: contentBase64 }],
            details: { relPath: (params as any).relPath, slideNumber: (params as any).slideNumber }
          };
        }
        return {
          content: [{ type: 'text' as const, text: JSON.stringify(result) }],
          details: result
        };
      }
    };
  }

  function toPiTools(ctx: ToolContext, packs?: ToolPack[]) {
    const allowed = new Set<ToolPack>(packs ?? ['core', 'coding', 'office']);
    // 按模型视觉能力、外网策略和已解锁工具包做动态裁剪：
    // 仅当 office 未解锁且运行时支持热加载时才暴露 `office.enable`，减少无效工具 schema 干扰。
    const builtins = Array.from(tools.values())
      .filter(t => !['office.ppt.preview', 'office.image.preview', 'office.ppt.review_pages'].includes(t.name) || ctx.supportsImages)
      .filter(t => t.name !== 'office.ppt.audit' || Boolean(ctx.reviewSlides))
      .filter(t => t.name !== 'office.image.search_web' || ctx.allowWebImages !== false)
      .filter(t => t.name !== 'task.explore' || Boolean(ctx.runExploreSubAgent))
      .filter(t => t.name !== 'office.enable' || (!allowed.has('office') && Boolean(ctx.enableToolPack)))
      .filter(t => allowed.has(t.pack))
      .map(t => wrapPiTool(t, ctx));
    return [...builtins, ...mcp.tools(ctx.workspaceId)];
  }

  function toExplorePiTools(ctx: ToolContext) {
    return Array.from(tools.values())
      .filter(t => EXPLORE_READ_ONLY_TOOLS.has(t.name))
      .map(t => wrapPiTool(t, ctx));
  }

  function toMemberTools(ctx: ToolContext, writable: boolean) {
    if (!ctx.sessionId || !ctx.runId) throw Error('MEMBER_SESSION_REQUIRED');
    const writes = writable ? Array.from(tools.values())
      .filter(t => t.name === 'fs.write' || t.name === 'fs.edit')
      .map(t => {
        const wrapped = wrapPiTool(t, ctx);
        return { ...wrapped, execute(callId: string, params: unknown) {
          const path = (params as { relPath?: string })?.relPath;
          if (typeof path !== 'string' || !path.startsWith('members/' + ctx.runId + '/') ||
              path.includes('..') || path.includes('\\')) throw Error('MEMBER_WRITE_OUTSIDE_DIRECTORY');
          return wrapped.execute(callId, params);
        } };
      }) : [];
    return [...toExplorePiTools(ctx), ...writes, ...mcp.tools('session:' + ctx.sessionId)];
  }

  return { toMemberTools, configureMcp: mcp.configure, list, describe, invoke, toPiTools, toExplorePiTools };
}

export type ToolRegistry = ReturnType<typeof createToolRegistry>;
