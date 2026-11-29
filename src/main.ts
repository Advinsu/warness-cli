#!/usr/bin/env node
import { interactiveChat } from './cli/chat.ts';
import {
  createPresentation,
  inspectLocal,
  resumeRunCli,
  runDiscoverOrCall,
  runToolCli,
  watch
} from './cli/commands.ts';
import { configureProfileCli } from './cli/config.ts';
import { serve } from './cli/serve.ts';

function printHelp() {
  console.log([
    'Warness CLI — All-Round Coding & Office Agent Harness',
    '',
    '用法:',
    '  warness [WORKSPACE_DIR] [--profile ID] [--no-web-images]   进入交互式工作区对话（默认使用当前目录）',
    '  warness config                                             配置或修改 HN_BASE_URL / HN_APIKEY / 模型',
    '  warness ppt PROFILE WORKSPACE "PROMPT" [FILES...]          单次命令行生成汇报 PPT',
    '  warness resume RUN_ID [--profile ID]                       断点续跑中断或失败的任务',
    '  warness inspect FILE                                       零模型本地检查 Excel/Word/PPT/ZIP 结构',
    '  warness serve | stdio                                      启动后台共享 JSON-RPC 服务 / stdio 管道',
    '  warness discover | call METHOD [JSON] | watch RUN_ID       底层 RPC 调试与订阅工具',
    '  warness tool list [pack] | describe NAME | invoke NAME     直接列出或调用统一工具注册表',
    '',
    '环境变量:',
    '  HN_BASE_URL    OpenAI 兼容接口地址 (例如 https://api.openai.com/v1)',
    '  HN_APIKEY      模型接口密钥',
    '  HN_MODEL       可选默认模型名称 (例如 gpt-4o / claude-sonnet-4-5 / deepseek-chat)'
  ].join('\n'));
}

async function main() {
  const args = process.argv.slice(2);
  const [command, ...rest] = args;

  if (!command || command.startsWith('--') && command !== '--help') {
    return interactiveChat(args);
  }
  if (command === '-h' || command === '--help' || command === 'help') {
    return printHelp();
  }
  if (command === 'serve' || command === 'stdio') return serve(command);
  if (command === 'config') return configureProfileCli(rest);
  if (command === 'chat') return interactiveChat(rest);
  if (command === 'ppt') return createPresentation(rest);
  if (command === 'resume') return resumeRunCli(rest);
  if (command === 'watch') return watch(rest);
  if (command === 'inspect') return inspectLocal(rest);
  if (command === 'tool') return runToolCli(rest);
  if (command === 'discover' || command === 'call') return runDiscoverOrCall(command, rest);

  // Treat a positional path argument (e.g. `warness ./my-project`) as workspace directory for interactive chat
  return interactiveChat(args);
}

main().catch(error => {
  console.error(error instanceof Error ? error.message : String(error));
  process.exitCode = 1;
});
