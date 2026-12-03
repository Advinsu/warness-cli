// 统一工具注册表的核心类型定义、错误基类以及工作区前置校验辅助。
import type { DatabaseSync } from 'node:sqlite';
import { z } from 'zod';
import type { ToolPack } from '../runtime/policy.ts';
import type { ArtifactManager } from '../store/organize.ts';
import type { OfficeWorkerClient } from './office/worker-client.ts';

export type { ToolPack };

export interface ToolContext {
  publish?: (path: string, name?: string) => Promise<unknown>;
  supportsImages?: boolean;
  allowWebImages?: boolean;
  sessionId?: string;
  workspaceId?: string;
  workspacePath?: string;
  runId?: string;
  askUser?: (question: string, options?: string[]) => Promise<string>;
  reviewSlides?: (prompt: string, images: Array<{ type: 'image'; mimeType: string; data: string }>) => Promise<string>;
  runExploreSubAgent?: (goal: string, paths?: string[]) => Promise<string>;
  enableToolPack?: (pack: ToolPack) => string[];
}

export interface ToolDefinition {
  name: string;
  pack: ToolPack;
  description: string;
  paramsSchema: z.ZodType;
  resultSchema: z.ZodType;
  execute: (params: any, ctx: ToolContext) => Promise<unknown>;
}

export class ToolError extends Error {
  code: number;
  data?: unknown;
  constructor(code: number, message: string, data?: unknown) {
    super(message);
    this.code = code;
    this.data = data;
  }
}

export interface ToolDeps {
  db: DatabaseSync;
  artifacts: ArtifactManager;
  officeWorker: OfficeWorkerClient;
  register: (def: ToolDefinition) => void;
}

export const relPathSchema = z.string().trim().min(1);

export function requireWorkspace(ctx: ToolContext): { workspaceId: string; workspacePath: string } {
  if (!ctx.workspaceId || !ctx.workspacePath) {
    throw new ToolError(-32030, 'WORKSPACE_REQUIRED');
  }
  return { workspaceId: ctx.workspaceId, workspacePath: ctx.workspacePath };
}
