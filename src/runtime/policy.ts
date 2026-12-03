// 运行策略路由：根据用户输入与工作区内容决定外网配图开关、初始工具包、自动技能以及任务计划提示词。
import { readdirSync } from 'node:fs';
import type { DatabaseSync } from 'node:sqlite';

export type ToolPack = 'core' | 'coding' | 'office';

export interface PlanItem {
  id: string;
  title: string;
  status: 'pending' | 'in_progress' | 'done' | 'blocked';
  note?: string;
}

export function detectWebImageOptOut(text: string): boolean {
  if (!text) return false;
  const patterns = [
    /(?:不要|禁止|不许|不允许|不可|切勿|严禁|别|勿|无需|不用)\s*(?:联网|上网|从网上|在网上|去网上|网络|外网|外部)\s*(?:搜索?|查找?|下载|抓取|收集|搜集|找|拿|用|使用)?\s*(?:图|配图|图片|照片|素材)?/i,
    /(?:不要|禁止|不许|不允许|不可|切勿|严禁|别|勿|无需|不用)\s*(?:搜索?|查找?|搜集|抓取)\s*(?:网络|网上|外部)?\s*(?:图|配图|图片|照片)/i,
    /(?:不要|禁止|不许|不允许|不可|切勿|严禁|别|勿|不用)\s*(?:用|使用)\s*(?:网络|网上|外网|外部)\s*(?:图|配图|图片|照片|素材)/i,
    /(?:仅用|只用|只使用|仅使用)\s*(?:本地|提供的|工作区|现有|给定|已有)\s*(?:图|图片|配图|素材|文件|资料)/i,
    /\b(?:no\s+web\s+(?:images?|photos?|search)|offline\s+only|local\s+(?:images?|assets?)\s+only|do\s+not\s+search\s+(?:the\s+)?web(?:\s+for\s+images?)?)\b/i,
  ];
  return patterns.some(re => re.test(text));
}

const OFFICE_CUE_REGEX = /(?:\.(?:pptx?|xlsx?|xlsm|csv|docx?|zip)\b|ppt|excel|word|幻灯片|演示稿|演示文稿|汇报|报告|简报|周报|月报|年报|财报|经营会|工作簿|表格|文档|模板|图表|配图|口径|汇总|slides?|deck|spreadsheet|workbook|presentation)/i;
const CODING_CUE_REGEX = /(?:代码|源码|重构|修复|编译|测试|单元测试|脚本|模块|函数|接口|组件|仓库|命令行|bug|fix|refactor|test|build|lint|typecheck|typescript|javascript|python|rust|go|java|git|npm|node|\.ts\b|\.py\b|\.js\b|\.json\b)/i;

export function workspaceHasOfficeFiles(workspacePath: string): boolean {
  try {
    // 仅浅扫根目录前 80 项作为启发式信号，避免在大仓库下同步 readdir 拖慢首包延迟
    const entries = readdirSync(workspacePath, { withFileTypes: true }).slice(0, 80);
    return entries.some(e => e.isFile() && /\.(?:pptx?|xlsx?|xlsm|docx|csv)$/i.test(e.name));
  } catch {
    return false;
  }
}

/**
 * Dynamically selects active toolPacks when caller omits explicit `toolPacks`.
 * - Pure coding / engineering prompts keep a lean `['core', 'coding']` schema (~3,000 fewer prompt tokens),
 *   while `office.enable` in `core` lets the agent unlock `office` mid-run on demand.
 * - Any Office deliverable / data / document cue (or mixed coding+office prompt) activates `['core', 'coding', 'office']`.
 */
export function selectInitialToolPacks(
  content: string,
  requestedPacks?: ToolPack[],
  recentConversationText = '',
  workspacePath?: string
): ToolPack[] {
  if (process.env.WARNESS_PLATFORM_OFFICE === '1') return ['core', 'coding', 'office'];
  if (requestedPacks && requestedPacks.length > 0) {
    return Array.from(new Set<ToolPack>(['core', ...requestedPacks]));
  }
  const combined = `${content}\n${recentConversationText}`;
  if (OFFICE_CUE_REGEX.test(combined)) {
    return ['core', 'coding', 'office'];
  }
  if (CODING_CUE_REGEX.test(content)) {
    return ['core', 'coding'];
  }
  if (workspacePath && workspaceHasOfficeFiles(workspacePath)) {
    return ['core', 'coding', 'office'];
  }
  return ['core', 'coding'];
}

export function selectAutoSkills(content: string): string[] {
  const autoSkills: string[] = [];
  if (/pptx?|幻灯片|演示稿|演示文稿|slides?|deck/i.test(content)) autoSkills.push('presentation-authoring');
  if (/xlsx?|csv|经营会|汇总|财报|口径|表格|工作簿|word|docx|报告|简报/i.test(content)) autoSkills.push('operating-review');
  if (CODING_CUE_REGEX.test(content)) autoSkills.push('coding-workflow');
  return autoSkills;
}

export function readSessionPlan(db: DatabaseSync, sessionId: string): { items: PlanItem[]; updatedAt: number | null } {
  const row = db.prepare('SELECT itemsJson, updatedAt FROM task_plans WHERE sessionId=?').get(sessionId) as
    | { itemsJson: string; updatedAt: number }
    | undefined;
  if (!row) return { items: [], updatedAt: null };
  try {
    return { items: JSON.parse(String(row.itemsJson)) as PlanItem[], updatedAt: Number(row.updatedAt) };
  } catch {
    return { items: [], updatedAt: null };
  }
}

export function formatTaskPlanPrompt(db: DatabaseSync, sessionId: string): string {
  const { items } = readSessionPlan(db, sessionId);
  if (!items.length) return '';
  const iconMap: Record<PlanItem['status'], string> = {
    done: '[x]',
    in_progress: '[~]',
    blocked: '[!]',
    pending: '[ ]'
  };
  const lines = items.map(it => `${iconMap[it.status] ?? '[ ]'} (${it.id}) ${it.title}${it.note ? ` — ${it.note}` : ''}`);
  return [
    '## Active Task Plan Ledger (persisted across turns & compactions)',
    'Keep this ledger up to date via `task.plan` as you complete milestones:',
    ...lines
  ].join('\n');
}
