// 首次启动引导、模型配置持久化以及支持多行缓冲的交互式行读取器。
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { style } from './banner.ts';
import type { CliTransport } from './transport.ts';

export interface SavedCliModelConfig {
  id: string;
  baseUrl: string;
  apiKey: string;
  modelId: string;
  contextWindow: number;
  maxTokens: number;
  supportsImages: boolean;
}

export interface LinePrompter {
  askLine: (prompt: string) => Promise<string | null>;
  askWithDefault: (question: string, defaultVal?: string) => Promise<string>;
  close: () => void;
}

// 使用自维护队列解耦 readline 的 `line` 事件与异步 askLine 调用：
// 当通过管道一次输入多行（或用户提前敲入下一条指令）时，未消费的行会暂存在 bufferedLines，避免丢行或竞态。
export function createLinePrompter(): LinePrompter {
  const rl = createInterface({ input: process.stdin, output: process.stdout, terminal: Boolean(process.stdin.isTTY) });
  const bufferedLines: string[] = [];
  const waiters: Array<(line: string | null) => void> = [];
  let closed = false;

  rl.on('line', line => {
    const next = waiters.shift();
    if (next) next(line);
    else bufferedLines.push(line);
  });

  rl.on('close', () => {
    closed = true;
    while (waiters.length) {
      const next = waiters.shift();
      next?.(null);
    }
  });

  function askLine(prompt: string): Promise<string | null> {
    if (prompt) process.stdout.write(prompt);
    if (bufferedLines.length > 0) {
      return Promise.resolve(bufferedLines.shift()!);
    }
    if (closed) return Promise.resolve(null);
    return new Promise(resolve => {
      waiters.push(resolve);
    });
  }

  async function askWithDefault(question: string, defaultVal = ''): Promise<string> {
    const suffix = defaultVal ? ` [${defaultVal}]: ` : ': ';
    const ans = await askLine(`${question}${suffix}`);
    if (ans === null) throw new Error('输入已中断');
    return ans.trim() || defaultVal;
  }

  return {
    askLine,
    askWithDefault,
    close: () => rl.close()
  };
}

const CONFIG_FILENAME = 'cli-config.json';

export function normalizeBaseUrl(raw: string): string {
  let cleaned = raw.trim().replace(/\/+$/, '');
  // 用户常直接粘贴完整补全端点，统一裁剪为 OpenAI 兼容的 baseUrl 根路径
  if (cleaned.endsWith('/chat/completions')) {
    cleaned = cleaned.slice(0, -'/chat/completions'.length);
  }
  const parsed = new URL(cleaned);
  if (!['http:', 'https:'].includes(parsed.protocol)) {
    throw new Error('接口地址必须以 http:// 或 https:// 开头');
  }
  // 剥离凭据、查询串与 hash，防止拼装 `/models` 或 `/chat/completions` 时产生非法路径
  parsed.username = '';
  parsed.password = '';
  parsed.search = '';
  parsed.hash = '';
  return parsed.toString().replace(/\/+$/, '');
}

export function loadSavedCliConfig(home: string): SavedCliModelConfig | null {
  const filePath = join(home, CONFIG_FILENAME);
  if (!existsSync(filePath)) return null;
  try {
    const parsed = JSON.parse(readFileSync(filePath, 'utf8')) as Partial<SavedCliModelConfig>;
    if (parsed.baseUrl && parsed.apiKey && parsed.modelId) {
      return {
        id: parsed.id || 'default',
        baseUrl: normalizeBaseUrl(parsed.baseUrl),
        apiKey: parsed.apiKey,
        modelId: parsed.modelId,
        contextWindow: Number(parsed.contextWindow || 128000),
        maxTokens: Number(parsed.maxTokens ?? 8192),
        supportsImages: parsed.supportsImages ?? true
      };
    }
  } catch {}
  return null;
}

export function saveCliConfig(home: string, cfg: SavedCliModelConfig) {
  const filePath = join(home, CONFIG_FILENAME);
  // 配置文件含明文 API Key，POSIX 下限制为仅当前用户可读写
  writeFileSync(filePath, JSON.stringify(cfg, null, 2) + '\n', { encoding: 'utf8', mode: 0o600 });
}

// 尽力探测远端 `/models` 列表用于交互提示；2.5s 超时即静默降级，不阻塞配置流程
async function probeRemoteModels(baseUrl: string, apiKey: string): Promise<string[]> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 2500);
  try {
    const res = await fetch(`${baseUrl}/models`, {
      headers: { Authorization: `Bearer ${apiKey}` },
      signal: ctrl.signal
    });
    if (!res.ok) return [];
    const body = await res.json() as { data?: Array<{ id?: string }> };
    if (!Array.isArray(body?.data)) return [];
    return body.data.map(m => String(m.id ?? '').trim()).filter(Boolean).slice(0, 8);
  } catch {
    return [];
  } finally {
    clearTimeout(timer);
  }
}

export async function interactiveConfigure(
  ask: (q: string, def?: string) => Promise<string>,
  defaults: Partial<SavedCliModelConfig> = {},
  profileId = 'default'
): Promise<SavedCliModelConfig> {
  let baseUrl = '';
  while (!baseUrl) {
    const rawUrl = await ask('  请输入 HN_BASE_URL (OpenAI 兼容接口地址，如 https://api.openai.com/v1)', defaults.baseUrl ?? '');
    if (!rawUrl) {
      console.log(style.yellow('  ! 接口地址不能为空，请重新输入。'));
      continue;
    }
    try {
      baseUrl = normalizeBaseUrl(rawUrl);
    } catch (err) {
      console.log(style.yellow(`  ! 接口地址格式有误 (${err instanceof Error ? err.message : '无效 URL'})，请重新输入。`));
    }
  }

  let apiKey = '';
  while (!apiKey) {
    const maskHint = defaults.apiKey ? `${defaults.apiKey.slice(0, 4)}****` : '';
    const rawKey = await ask(`  请输入 HN_APIKEY (接口密钥${maskHint ? '，直接回车沿用 ' + maskHint : ''})`);
    apiKey = rawKey || defaults.apiKey || '';
    if (!apiKey) {
      console.log(style.yellow('  ! HN_APIKEY 不能为空，请重新输入。'));
    }
  }

  const discoveredModels = await probeRemoteModels(baseUrl, apiKey);
  if (discoveredModels.length > 0) {
    console.log(style.dim(`  已探测到可用模型: ${discoveredModels.slice(0, 5).join(', ')}`));
  }
  const suggestedModel = process.env.HN_MODEL?.trim() || defaults.modelId || discoveredModels[0] || 'gpt-4o';
  const modelId = await ask('  请输入模型名称 (Model ID)', suggestedModel);
  const visionAns = await ask('  该模型是否支持视觉识图审稿? (y/n)', defaults.supportsImages === false ? 'n' : 'y');
  const supportsImages = /^(y|yes|true|1)$/i.test(visionAns);

  return {
    id: profileId,
    baseUrl,
    apiKey,
    modelId,
    contextWindow: defaults.contextWindow ?? 128000,
    maxTokens: defaults.maxTokens ?? 8192,
    supportsImages
  };
}

export async function ensureOnboardingReady(
  transport: CliTransport,
  ask: (q: string, def?: string) => Promise<string>,
  profileId: string
): Promise<{ modelId: string; baseUrl: string }> {
  const envBaseUrl = process.env.HN_BASE_URL?.trim();
  const envApiKey = process.env.HN_APIKEY?.trim();
  const envModel = process.env.HN_MODEL?.trim();
  const saved = loadSavedCliConfig(transport.home);

  let finalConfig: SavedCliModelConfig | null = null;

  // 配置优先级：环境变量 > 本地 cli-config.json > 已运行的 daemon 注册配置 > 交互式引导
  if (envBaseUrl && envApiKey) {
    const baseUrl = normalizeBaseUrl(envBaseUrl);
    let modelId = envModel || saved?.modelId || '';
    if (!modelId) {
      const models = await probeRemoteModels(baseUrl, envApiKey);
      if (models.length > 0) {
        console.log(style.dim(`  已检测到环境变量 HN_BASE_URL 与 HN_APIKEY（可用模型: ${models.slice(0, 5).join(', ')}）`));
      } else {
        console.log(style.green('  ✓ 已检测到环境变量 HN_BASE_URL 与 HN_APIKEY'));
      }
      modelId = await ask('  请指定默认模型名称 (或设置环境变量 HN_MODEL)', models[0] || 'gpt-4o');
    } else {
      console.log(style.green('  ✓ 已加载环境变量 HN_BASE_URL 与 HN_APIKEY'));
    }
    finalConfig = {
      id: profileId,
      baseUrl,
      apiKey: envApiKey,
      modelId,
      contextWindow: saved?.contextWindow ?? 128000,
      maxTokens: saved?.maxTokens ?? 8192,
      supportsImages: saved?.supportsImages ?? true
    };
    saveCliConfig(transport.home, finalConfig);
  } else if (saved) {
    finalConfig = {
      ...saved,
      id: profileId,
      baseUrl: envBaseUrl ? normalizeBaseUrl(envBaseUrl) : saved.baseUrl,
      apiKey: envApiKey || saved.apiKey,
      modelId: envModel || saved.modelId
    };
  } else {
    const listReply = await transport.request('model.list', {});
    const existingProfiles = Array.isArray(listReply.result) ? (listReply.result as Array<any>) : [];
    const daemonReady = existingProfiles.find(p => p.id === profileId && p.ready);
    if (daemonReady) {
      return { modelId: String(daemonReady.modelId), baseUrl: String(daemonReady.baseUrl) };
    }

    const missingVars = [
      !envBaseUrl ? 'HN_BASE_URL' : '',
      !envApiKey ? 'HN_APIKEY' : ''
    ].filter(Boolean).join('、');
    console.log(style.yellow(`  ! 未检测到环境变量 ${missingVars}，请先完成连接配置（也可配置环境变量后直接启动）：\n`));
    finalConfig = await interactiveConfigure(ask, {
      baseUrl: envBaseUrl,
      apiKey: envApiKey,
      modelId: envModel
    }, profileId);
    saveCliConfig(transport.home, finalConfig);
    console.log(style.green('\n  ✓ 配置已保存，正在进入当前工作区对话...\n'));
  }

  const cfgReply = await transport.request('model.configure', {
    id: profileId,
    protocol: 'openai-completions',
    baseUrl: finalConfig.baseUrl,
    modelId: finalConfig.modelId,
    contextWindow: finalConfig.contextWindow,
    maxTokens: finalConfig.maxTokens,
    supportsImages: finalConfig.supportsImages,
    apiKey: finalConfig.apiKey
  });
  if (cfgReply.error) {
    throw new Error(`模型配置注册失败: ${cfgReply.error.message}`);
  }
  return { modelId: finalConfig.modelId, baseUrl: finalConfig.baseUrl };
}
