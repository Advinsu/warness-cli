// 上下文窗口预算控制器：超限时先折叠大体积 toolResult，再在安全轮次边界切分并滚动摘要旧前缀。
export interface BudgetOptions {
  contextWindow: number;
  maxTokens: number;
  itemReference?: (toolCallId: string) => number | undefined;
  onBudget?: (info: Record<string, unknown>) => void;
  summarize: (text: string) => Promise<string>;
}

export async function fitContext(
  messages: any[],
  options: BudgetOptions,
  prefixSummaries: Map<string, string>,
  recoveryScale = 1
) {
  const withoutImageData = (_key: string, value: any) =>
    value?.type === 'image' && typeof value.data === 'string'
      ? { type: 'image', mimeType: value.mimeType }
      : value;

  // 按 UTF-8 字节数 / 2 粗估文本 token（兼容中英文偏保守估算），每张图片固定按 2048 token 计入预算
  function estimate(value: unknown) {
    let imageCount = 0;
    const serialized = JSON.stringify(value, (key, part) => {
      const projected = withoutImageData(key, part);
      if (projected !== part) imageCount++;
      return projected;
    });
    return Math.ceil(Buffer.byteLength(serialized, 'utf8') / 2) + imageCount * 2048;
  }

  const budget = Math.floor(
    recoveryScale * (options.contextWindow - Math.min(options.maxTokens, Math.floor(options.contextWindow / 2)))
  );
  const system = messages.filter(m => m.role === 'system');
  const conversation = messages.filter(m => m.role !== 'system');
  const fixed = estimate(system);
  const before = estimate(conversation) + fixed;
  if (before <= budget) return messages;

  const projected = conversation.map((msg: any) => {
    if (msg.role !== 'toolResult') return msg;
    const itemId = options.itemReference?.(msg.toolCallId);
    if (!itemId || estimate(msg.content) < 1024) return msg;
    return {
      ...msg,
      details: undefined,
      content: [{
        type: 'text',
        text: JSON.stringify({
          itemId,
          readWith: 'context.read_item',
          preview: msg.content.find((p: any) => p.type === 'text')?.text?.slice(0, 1024)
        })
      }]
    };
  });

  // 仅在 user 消息或紧随 toolResult 的 assistant 处截断，绝不拆散 toolCall 与 toolResult 配对
  let cut = 0;
  const latestUser = projected.findLastIndex(m => m.role === 'user');
  for (let i = 1; i < projected.length && estimate(projected.slice(cut)) + fixed > budget; i++) {
    if (projected[i].role === 'user' || (projected[i].role === 'assistant' && projected[i - 1].role === 'toolResult')) {
      cut = i;
    }
  }
  let kept = projected.slice(cut);
  // 无论截断多深都保留最近一条用户输入，防止模型丢失当前轮次的原始诉求
  if (latestUser >= 0 && latestUser < cut) kept.unshift(projected[latestUser]);
  if (cut) {
    const prefix = JSON.stringify(projected.slice(0, cut), withoutImageData);
    let digest = prefixSummaries.get(prefix);
    if (!digest) {
      const chunkSize = Math.max(256, Math.floor(budget / 3));
      digest = '';
      for (let start = 0; start < prefix.length; start += chunkSize) {
        digest = await options.summarize(JSON.stringify({ previous: digest, history: prefix.slice(start, start + chunkSize) }));
      }
      prefixSummaries.set(prefix, digest);
    }
    kept = [{ role: 'user', content: digest, timestamp: Date.now() }, ...kept];
  }
  const after = estimate(kept) + fixed;
  options.onBudget?.({ estimatedBefore: before, estimatedAfter: after, budget, droppedMessages: cut });
  if (after > budget) throw Error('CONTEXT_BUDGET_EXCEEDED');
  return [...system, ...kept];
}
