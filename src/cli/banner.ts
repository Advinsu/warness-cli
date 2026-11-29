// 终端样式、启动 Banner 与会话元信息卡片渲染。
// 遵循 NO_COLOR 约定，非 TTY（如管道重定向）时自动剥离 ANSI 转义码。
const useColor = Boolean(process.stdout.isTTY && !process.env.NO_COLOR);

export const style = {
  cyan: (s: string) => (useColor ? `\x1b[36m${s}\x1b[0m` : s),
  boldCyan: (s: string) => (useColor ? `\x1b[1;36m${s}\x1b[0m` : s),
  bold: (s: string) => (useColor ? `\x1b[1m${s}\x1b[0m` : s),
  green: (s: string) => (useColor ? `\x1b[32m${s}\x1b[0m` : s),
  yellow: (s: string) => (useColor ? `\x1b[33m${s}\x1b[0m` : s),
  red: (s: string) => (useColor ? `\x1b[31m${s}\x1b[0m` : s),
  dim: (s: string) => (useColor ? `\x1b[2m${s}\x1b[0m` : s)
};

export const WARNESS_ASCII_LOGO = [
  ' __        __    _    ____  _   _ _____ ____ ____  ',
  ' \\ \\      / /   / \\  |  _ \\| \\ | | ____/ ___/ ___| ',
  '  \\ \\ /\\ / /   / _ \\ | |_) |  \\| |  _| \\___ \\___ \\ ',
  '   \\ V  V /   / ___ \\|  _ <| |\\  | |___ ___) |__) |',
  '    \\_/\\_/   /_/   \\_\\_| \\_\\_| \\_|_____|____/____/ '
].join('\n');

export function printBanner() {
  console.log('');
  console.log(style.boldCyan(WARNESS_ASCII_LOGO));
  console.log(style.dim('  All-Round Coding & Office Agent Harness · v0.1.0\n'));
}

export function printSessionCard(info: {
  workspacePath: string;
  modelId: string;
  baseUrl: string;
  sessionId: string;
  mode: 'daemon' | 'embedded';
}) {
  const modeLabel = info.mode === 'daemon' ? 'rpc-daemon' : 'local-engine';
  console.log(style.dim('  ──────────────────────────────────────────────────────────────'));
  console.log(`  ${style.bold('workspace')} : ${style.cyan(info.workspacePath)}`);
  console.log(`  ${style.bold('model')}     : ${style.green(info.modelId)} ${style.dim(`(${info.baseUrl} · ${modeLabel})`)}`);
  console.log(`  ${style.bold('session')}   : ${style.dim(info.sessionId)}`);
  console.log(style.dim('  ──────────────────────────────────────────────────────────────'));
  console.log(
    style.dim('  快捷指令  : /thinking 思考展开 · /new 新建会话 · /model 切换模型 · /config 配置 · /plan 账本 · /resume 续跑 · /exit 退出\n')
  );
}
