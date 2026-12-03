// `warness config` 子命令：支持命令行参数直配或交互式引导，并同步注册到 RPC 服务。
import { style } from './banner.ts';
import {
  createLinePrompter,
  interactiveConfigure,
  loadSavedCliConfig,
  normalizeBaseUrl,
  saveCliConfig
} from './onboarding.ts';
import { connectCliTransport } from './transport.ts';

export async function configureProfileCli(args: string[]) {
  const flags: Record<string, string | boolean> = {};
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === '--vision') flags.vision = true;
    else if (a === '--no-vision') flags.vision = false;
    else if (a.startsWith('--') && i + 1 < args.length) flags[a.slice(2)] = args[++i];
  }

  const transport = await connectCliTransport();
  const prompter = createLinePrompter();
  try {
    const saved = loadSavedCliConfig(transport.home);
    const id = String(flags.id || 'default');
    const flagUrl = String(flags['base-url'] || flags.url || process.env.HN_BASE_URL || '');
    const flagKey = String(flags['api-key'] || flags.key || process.env.HN_APIKEY || '');
    const flagModel = String(flags.model || process.env.HN_MODEL || '');

    let cfg;
    // 三个必填项均已通过参数或环境变量给出时走无交互直通模式，方便 CI/脚本自动化
    if (flagUrl && flagKey && flagModel) {
      cfg = {
        id,
        baseUrl: normalizeBaseUrl(flagUrl),
        apiKey: flagKey,
        modelId: flagModel,
        contextWindow: Number(flags.context || saved?.contextWindow || 128000),
        maxTokens: Number(flags['max-tokens'] ?? saved?.maxTokens ?? 8192),
        supportsImages: flags.vision !== undefined ? Boolean(flags.vision) : (saved?.supportsImages ?? true)
      };
    } else {
      cfg = await interactiveConfigure(prompter.askWithDefault, {
        ...saved,
        ...(flagUrl ? { baseUrl: flagUrl } : {}),
        ...(flagKey ? { apiKey: flagKey } : {}),
        ...(flagModel ? { modelId: flagModel } : {})
      }, id);
      if (flags.context) cfg.contextWindow = Number(flags.context);
      if (flags['max-tokens']) cfg.maxTokens = Number(flags['max-tokens']);
      if (flags.vision !== undefined) cfg.supportsImages = Boolean(flags.vision);
    }

    saveCliConfig(transport.home, cfg);
    const reply = await transport.request('model.configure', {
      id: cfg.id,
      protocol: 'openai-completions',
      baseUrl: cfg.baseUrl,
      modelId: cfg.modelId,
      contextWindow: cfg.contextWindow,
      maxTokens: cfg.maxTokens,
      supportsImages: cfg.supportsImages,
      apiKey: cfg.apiKey
    });
    if (reply.error) throw Error(reply.error.message);
    console.log(style.green('✓ 模型配置已保存并生效:'), JSON.stringify(reply.result, null, 2));
  } finally {
    prompter.close();
    transport.close();
  }
}
