// Agent 执行内核：封装 pi-agent-core 对话循环、上下文溢出降级重试、断点消息修复及摘要生成。
import { readFileSync } from 'node:fs';
import { z } from 'zod';
import { fitContext } from './context-budget.ts';

export const profileParams = z.strictObject({
  id: z.string().trim().min(1),
  protocol: z.literal('openai-completions'),
  baseUrl: z.url().refine(value => {
    const url = new URL(value);
    return ['https:', 'http:'].includes(url.protocol) && !url.username && !url.password && !url.search && !url.hash;
  }, 'Expected an HTTP(S) API base URL without embedded credentials, query or fragment'),
  modelId: z.string().trim().min(1),
  contextWindow: z.number().int().positive(),
  // 0 leaves the output limit to the upstream model provider.
  maxTokens: z.number().int().nonnegative(),
  supportsImages: z.boolean().optional(),
  apiKey: z.string().min(1)
});

export type Profile = Omit<z.infer<typeof profileParams>, 'apiKey'>;

export const DEFAULT_SYSTEM_PROMPT = readFileSync(new URL('../../prompts/base-v2.md', import.meta.url), 'utf8').trim();

export interface GenerateOptions {
  systemPrompt?: string;
  images?: Array<{ type: 'image'; mimeType: string; data: string }>;
  tools?: any[];
  resumeMessages?: any[];
  bindDynamicTools?: (updater: (newTools: any[]) => void) => void;
  itemReference?: (toolCallId: string) => number | undefined;
  onBudget?: (info: Record<string, unknown>) => void;
  onMessage?: (message: any) => void;
  onThinking?: (kind: 'thinking.delta' | 'thinking.done', data: Record<string, unknown>) => void;
  onToolEvent?: (kind: 'tool.started' | 'tool.completed', data: Record<string, unknown>) => void;
}

function summarizeToolArgs(args: unknown): string {
  if (!args || typeof args !== 'object') return '';
  const obj = args as Record<string, unknown>;
  const priorityKeys = ['relPath', 'outputRelPath', 'command', 'query', 'dir', 'action', 'goal', 'title', 'kind', 'path', 'slideNumber'];
  for (const key of priorityKeys) {
    const val = obj[key];
    if (typeof val === 'string' && val.trim()) {
      const clean = val.trim().replace(/\s+/g, ' ');
      return clean.length > 56 ? clean.slice(0, 55) + '…' : clean;
    }
    if (typeof val === 'number') return `${key}=${val}`;
  }
  return '';
}

/**
 * Repairs partial `run_items` from an interrupted/failed run so `agent.continue()` can resume cleanly
 * without losing completed tool executions or violating OpenAI toolCall <-> toolResult pairing rules.
 */
export function normalizeResumeMessages(priorHistory: any[], userMsg: any, savedRunItems: any[]): {
  messages: any[];
  shouldContinue: boolean;
} {
  const items = [...savedRunItems];
  // 丢弃尾部无 toolCall 的失败/中止 assistant 消息，避免把半截报错当作已完成回复喂回模型
  while (items.length > 0) {
    const tail = items[items.length - 1];
    if (tail?.role === 'assistant' && (tail.stopReason === 'error' || tail.stopReason === 'aborted')) {
      const hasToolCalls = Array.isArray(tail.content) && tail.content.some((p: any) => p?.type === 'toolCall');
      if (!hasToolCalls) {
        items.pop();
        continue;
      }
    }
    break;
  }

  if (items.length === 0) {
    return { messages: priorHistory, shouldContinue: false };
  }

  const answeredCallIds = new Set<string>();
  for (const it of items) {
    if (it?.role === 'toolResult' && typeof it.toolCallId === 'string') {
      answeredCallIds.add(it.toolCallId);
    }
  }

  // 为中断前已发出但尚未落盘结果的悬空 toolCall 补齐占位 toolResult，满足 OpenAI 工具配对协议
  const repaired: any[] = [];
  for (const it of items) {
    repaired.push(it);
    if (it?.role === 'assistant' && Array.isArray(it.content)) {
      for (const part of it.content) {
        if (part?.type === 'toolCall' && typeof part.id === 'string' && !answeredCallIds.has(part.id)) {
          answeredCallIds.add(part.id);
          repaired.push({
            role: 'toolResult',
            toolCallId: part.id,
            toolName: part.name ?? 'unknown',
            isError: true,
            content: [{
              type: 'text',
              text: JSON.stringify({
                interrupted: true,
                note: 'Run was interrupted before this tool completed. Check current workspace state and retry if still needed.'
              })
            }],
            timestamp: Date.now()
          });
        }
      }
    }
  }

  const tailRole = repaired[repaired.length - 1]?.role;
  if (tailRole === 'assistant') {
    repaired.push({
      role: 'user',
      content: '请基于上述已完成步骤继续执行并完成剩余任务，无需重复已成功生成的产物。',
      timestamp: Date.now()
    });
  }

  return {
    messages: [...priorHistory, userMsg, ...repaired],
    shouldContinue: true
  };
}

export async function generate(
  profile: Profile,
  key: string,
  history: string,
  content: string,
  signal: AbortSignal,
  onDelta: (delta: string) => void,
  options: GenerateOptions = {}
) {
  const [{ Agent }, { streamSimple }] = await Promise.all([
    import('@earendil-works/pi-agent-core'),
    import('@earendil-works/pi-ai/api/openai-completions')
  ]);
  signal.throwIfAborted();
  let recoveryScale = 1;
  const prefixSummaries = new Map<string, string>();
  const initialMessages = options.resumeMessages ?? JSON.parse(history);

  const agent = new Agent({
    streamFn: (model, ctx, streamOpts) => streamSimple({ ...model, api: 'openai-completions' }, ctx, streamOpts),
    getApiKey: () => key,
    transformContext: options.onBudget
      ? async (messages, sig) => fitContext(
          messages,
          {
            ...options,
            contextWindow: profile.contextWindow,
            maxTokens: profile.maxTokens,
            summarize: text => summarizeText(profile, key, text, '保留已确认口径、文件版本、素材来源、任务计划进度、未完成事项与可重读 itemId。', sig ?? new AbortController().signal)
          },
          prefixSummaries,
          recoveryScale
        )
      : undefined,
    initialState: {
      model: {
        id: profile.modelId,
        name: profile.modelId,
        provider: 'warness-custom',
        api: 'openai-completions',
        baseUrl: profile.baseUrl,
        input: profile.supportsImages ? ['text', 'image'] : ['text'],
        reasoning: false,
        cost: { input: 0, output: 0, cacheRead: 0, cacheWrite: 0 },
        contextWindow: profile.contextWindow,
        maxTokens: profile.maxTokens
      },
      systemPrompt: options.systemPrompt ?? DEFAULT_SYSTEM_PROMPT,
      tools: options.tools ?? [],
      messages: initialMessages
    }
  });

  options.bindDynamicTools?.(newTools => {
    agent.state.tools = newTools;
  });

  agent.subscribe((event: any) => {
    if (event.type === 'message_end') options.onMessage?.(event.message);
    if (event.type === 'message_update') {
      const ae = event.assistantMessageEvent;
      if (ae?.type === 'text_delta' && typeof ae.delta === 'string') {
        onDelta(ae.delta);
      } else if (ae?.type === 'thinking_delta' && typeof ae.delta === 'string') {
        options.onThinking?.('thinking.delta', { delta: ae.delta });
      } else if (ae?.type === 'thinking_end') {
        options.onThinking?.('thinking.done', {});
      }
    } else if (event.type === 'tool_execution_start' && options.onToolEvent) {
      const argsPreview = summarizeToolArgs(event.args);
      options.onToolEvent('tool.started', {
        toolCallId: event.toolCallId,
        // 模型侧工具名不支持点号，注册时转为 `__`，上报事件时还原为规范点分名
        toolName: event.toolName.replaceAll('__', '.'),
        ...(argsPreview ? { argsPreview } : {})
      });
    } else if (event.type === 'tool_execution_end' && options.onToolEvent) {
      options.onToolEvent('tool.completed', {
        toolCallId: event.toolCallId,
        toolName: event.toolName.replaceAll('__', '.'),
        isError: Boolean(event.isError)
      });
    }
  });

  const abort = () => agent.abort();
  signal.addEventListener('abort', abort, { once: true });
  try {
    if (options.resumeMessages) {
      await agent.continue();
    } else {
      await agent.prompt(content, options.images);
    }
    signal.throwIfAborted();
    let last = agent.state.messages.at(-1);
    if (options.onBudget && last?.role === 'assistant' && last.stopReason === 'error') {
      const { isContextOverflow } = await import('@earendil-works/pi-ai/utils/overflow');
      const prior = agent.state.messages.at(-2);
      // 预估预算偏宽松导致服务端仍报上下文溢出时，将预算收缩到 70% 并剥离错误帧后原地重试一次
      if (isContextOverflow(last, profile.contextWindow) && (prior?.role === 'user' || prior?.role === 'toolResult')) {
        recoveryScale = 0.70;
        options.onBudget({ reason: 'provider_overflow', retry: 1 });
        agent.state.messages = agent.state.messages.slice(0, -1);
        await agent.continue();
        signal.throwIfAborted();
        last = agent.state.messages.at(-1);
      }
    }
    if (last?.role !== 'assistant' || last.stopReason === 'error' || last.stopReason === 'aborted') {
      throw new Error('MODEL_REQUEST_FAILED');
    }
    return last;
  } finally {
    signal.removeEventListener('abort', abort);
  }
}

export function extractAssistantText(msg: unknown): string {
  const rawContent = (msg as { content?: unknown } | undefined)?.content;
  if (typeof rawContent === 'string') return rawContent.trim();
  if (Array.isArray(rawContent)) {
    return rawContent
      .map(p => (p && typeof p === 'object' && (p as { type?: unknown }).type === 'text' ? String((p as { text?: unknown }).text ?? '') : ''))
      .join('')
      .trim();
  }
  return '';
}

export async function summarizeText(
  profile: Profile,
  key: string,
  transcriptText: string,
  instructions: string | undefined,
  signal: AbortSignal
): Promise<string> {
  const prompt = [
    '请将以下对话压缩为结构化上下文摘要，必须保留：',
    '1. 已确认的任务目标、业务口径与约束；',
    '2. 关键数字、计算结果 ID、文件路径与来源锚点；',
    '3. 已完成的产出与尚未解决的问题。',
    instructions ? `额外要求：${instructions}` : '',
    '',
    '对话内容：',
    transcriptText
  ].filter(Boolean).join('\n');

  let collected = '';
  const msg = await generate(
    profile,
    key,
    '[]',
    prompt,
    signal,
    delta => { collected += delta; },
    { systemPrompt: '你是 Warness 上下文压缩器。输出精炼、准确的中文摘要，不编造未在对话中出现的事实。' }
  );
  return collected.trim() || extractAssistantText(msg);
}
