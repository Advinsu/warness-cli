// 终端流式事件渲染器：负责单行旋转状态栏、思考折叠摘要、工具耗时回显与正文流式输出。
import type { RunEventNotification } from '../rpc/client.ts';
import { style } from './banner.ts';

export type ThinkingDisplayMode = 'compact' | 'full' | 'off';

const SPINNER_FRAMES = ['⠋', '⠙', '⠹', '⠸', '⠼', '⠴', '⠦', '⠧', '⠇', '⠏'];

function cleanOneLine(text: string): string {
  return text.replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim();
}

// 按终端显示列宽截断：非 ASCII 字符（如中文）按 2 列估算，防止单行状态栏换行破坏光标定位
function truncateDisplay(text: string, maxCols: number): string {
  let cols = 0;
  let out = '';
  for (const ch of text) {
    const w = ch.charCodeAt(0) > 127 ? 2 : 1;
    if (cols + w > maxCols) return out + '…';
    out += ch;
    cols += w;
  }
  return out;
}

function tailSnippet(text: string, maxCols: number): string {
  const cleaned = cleanOneLine(text);
  if (!cleaned) return '';
  const sentences = cleaned.split(/(?<=[。！？.!?;；])\s*/).filter(Boolean);
  const latest = sentences[sentences.length - 1] || cleaned;
  return truncateDisplay(latest, maxCols);
}

function headSummary(text: string, maxCols: number): string {
  const cleaned = cleanOneLine(text);
  if (!cleaned) return '';
  return truncateDisplay(cleaned, maxCols);
}

/**
 * Claude-Code-style terminal stream renderer:
 * - Shows a live 1-line Braille spinner + rolling latest thinking clause while reasoning
 * - Collapses completed thinking into a single concise dim summary line (`∴ 思考完成 (Xs · N字) — ...`)
 * - Shows compact 1-line tool start/completion indicators with timing
 * - Preserves full thinking text in memory so `/thinking` can expand it on demand
 */
export function createStreamRenderer(options: {
  getThinkingMode: () => ThinkingDisplayMode;
  onSaveLastThinking: (text: string) => void;
}) {
  const isTTY = Boolean(process.stdout.isTTY);
  let frameIdx = 0;
  let timer: ReturnType<typeof setInterval> | null = null;
  let statusLineActive = false;

  let phase: 'idle' | 'waiting' | 'thinking' | 'tool' | 'text' = 'idle';
  let phaseStartedAt = Date.now();
  let currentThinking = '';
  let allThinkingBlocks: string[] = [];
  let activeToolName = '';
  let activeToolArgs = '';
  let toolStartedAt = new Map<string, { name: string; args: string; at: number }>();
  let fullThinkingHeaderPrinted = false;

  function clearStatusLine() {
    if (!isTTY || !statusLineActive) return;
    // `\r` 回行首 + `ESC[2K` 清除整行，确保后续正文或日志不与旋转指示器残影重叠
    process.stdout.write('\r\x1b[2K');
    statusLineActive = false;
  }

  function renderStatusLine() {
    if (!isTTY || phase === 'idle' || phase === 'text') return;
    const frame = SPINNER_FRAMES[frameIdx++ % SPINNER_FRAMES.length];
    const sec = ((Date.now() - phaseStartedAt) / 1000).toFixed(1);
    const maxCols = Math.max(28, Math.min(76, (process.stdout.columns || 96) - 28));
    let line = '';

    if (phase === 'thinking') {
      const mode = options.getThinkingMode();
      if (mode === 'off') {
        line = `  ${style.cyan(frame)} ${style.dim(`思考中 (${sec}s)…`)}`;
      } else {
        const snippet = tailSnippet(currentThinking, maxCols);
        line = snippet
          ? `  ${style.cyan(frame)} ${style.dim(`思考中 (${sec}s) · ${snippet}`)}`
          : `  ${style.cyan(frame)} ${style.dim(`思考中 (${sec}s)…`)}`;
      }
    } else if (phase === 'tool') {
      const argPart = activeToolArgs ? ` (${truncateDisplay(activeToolArgs, 44)})` : '';
      line = `  ${style.cyan(frame)} ${style.dim(`执行 ${activeToolName}${argPart} (${sec}s)…`)}`;
    } else if (phase === 'waiting') {
      line = `  ${style.cyan(frame)} ${style.dim(`思考中 (${sec}s)…`)}`;
    }

    if (line) {
      process.stdout.write(`\r\x1b[2K${line}`);
      statusLineActive = true;
    }
  }

  function startSpinner(nextPhase: 'waiting' | 'thinking' | 'tool') {
    phase = nextPhase;
    phaseStartedAt = Date.now();
    if (!isTTY) return;
    renderStatusLine();
    if (!timer) {
      timer = setInterval(renderStatusLine, 90);
    }
  }

  function stopSpinner() {
    if (timer) {
      clearInterval(timer);
      timer = null;
    }
    clearStatusLine();
  }

  function finalizeThinkingBlock() {
    if (!currentThinking.trim()) {
      if (phase === 'thinking') phase = 'idle';
      return;
    }
    const text = currentThinking.trim();
    allThinkingBlocks.push(text);
    const elapsedSec = ((Date.now() - phaseStartedAt) / 1000).toFixed(1);
    const mode = options.getThinkingMode();
    stopSpinner();

    if (mode === 'compact') {
      const summary = headSummary(text, 54);
      console.log(style.dim(`  ∴ 思考完成 (${elapsedSec}s · ${text.length}字) — ${summary}`));
    } else if (mode === 'full') {
      if (fullThinkingHeaderPrinted) process.stdout.write('\n');
      fullThinkingHeaderPrinted = false;
    }
    currentThinking = '';
    phase = 'idle';
  }

  function startRun() {
    allThinkingBlocks = [];
    currentThinking = '';
    toolStartedAt.clear();
    startSpinner('waiting');
  }

  function handleEvent(ev: RunEventNotification) {
    if (ev.kind === 'thinking.delta' && typeof ev.data.delta === 'string') {
      const delta = ev.data.delta;
      if (phase === 'text') {
        process.stdout.write('\n');
      }
      if (phase !== 'thinking') {
        currentThinking = '';
        phaseStartedAt = Date.now();
        if (options.getThinkingMode() === 'full') {
          stopSpinner();
          process.stdout.write(style.dim('  ∴ 思考过程: '));
          fullThinkingHeaderPrinted = true;
        } else {
          startSpinner('thinking');
        }
        phase = 'thinking';
      }
      currentThinking += delta;
      if (options.getThinkingMode() === 'full') {
        process.stdout.write(style.dim(delta));
      } else {
        renderStatusLine();
      }
      return;
    }

    if (ev.kind === 'thinking.done') {
      finalizeThinkingBlock();
      return;
    }

    if (ev.kind === 'tool.started') {
      finalizeThinkingBlock();
      if (phase === 'text') process.stdout.write('\n');
      const callId = String(ev.data.toolCallId ?? '');
      const toolName = String(ev.data.toolName ?? 'tool');
      const argsPreview = typeof ev.data.argsPreview === 'string' ? ev.data.argsPreview : '';
      toolStartedAt.set(callId, { name: toolName, args: argsPreview, at: Date.now() });
      activeToolName = toolName;
      activeToolArgs = argsPreview;
      if (isTTY) {
        startSpinner('tool');
      } else {
        const argPart = argsPreview ? ` (${argsPreview})` : '';
        console.log(style.dim(`  ▸ ${toolName}${argPart}`));
      }
      return;
    }

    if (ev.kind === 'tool.completed') {
      stopSpinner();
      const callId = String(ev.data.toolCallId ?? '');
      const toolName = String(ev.data.toolName ?? activeToolName ?? 'tool');
      const isError = Boolean(ev.data.isError);
      const started = toolStartedAt.get(callId);
      toolStartedAt.delete(callId);
      const dur = started ? `${((Date.now() - started.at) / 1000).toFixed(1)}s` : '';
      const argPart = started?.args ? ` (${truncateDisplay(started.args, 42)})` : '';
      const badge = isError ? style.red('✗') : style.green('✓');
      console.log(`  ${badge} ${style.dim(`${toolName}${argPart}${dur ? ' · ' + dur : ''}`)}`);
      startSpinner('waiting');
      return;
    }

    if (ev.kind === 'text.delta' && typeof ev.data.delta === 'string') {
      finalizeThinkingBlock();
      if (phase !== 'text') {
        stopSpinner();
        phase = 'text';
        process.stdout.write(`\n${style.boldCyan('warness')} > `);
      }
      process.stdout.write(ev.data.delta);
      return;
    }

    if (ev.kind === 'run.clarification_required') {
      finalizeThinkingBlock();
      stopSpinner();
      if (phase === 'text') process.stdout.write('\n');
      phase = 'idle';
      return;
    }
  }

  function finishRun(terminalKind: string, data: Record<string, unknown>) {
    finalizeThinkingBlock();
    stopSpinner();
    if (allThinkingBlocks.length > 0) {
      options.onSaveLastThinking(allThinkingBlocks.join('\n\n---\n\n'));
    }
    if (phase === 'text') process.stdout.write('\n');
    if (terminalKind === 'run.failed') {
      console.error(style.red(`  ✗ 运行失败（输入 /resume 可从断点续跑）: ${JSON.stringify(data)}\n`));
    } else {
      process.stdout.write('\n');
    }
    phase = 'idle';
  }

  return { startRun, handleEvent, finishRun, stop: stopSpinner };
}
