import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';

export const host = process.env.WARNESS_HOST ?? '127.0.0.1';
export const port = Number(process.env.WARNESS_PORT ?? 47831);
const clientHost = host === '0.0.0.0' || host === '::' ? '127.0.0.1' : host;
export const endpoint = process.env.WARNESS_ENDPOINT ?? ('ws://' + clientHost + ':' + port);
export const maxWsBufferedBytes = 1024 * 1024;

export function token(): string {
  const value = process.env.WARNESS_TOKEN;
  if (!value) throw Error('请配置 WARNESS_TOKEN');
  return value;
}

export function digest(value: string): Buffer {
  return createHash('sha256').update(value).digest();
}

export function parseJsonArg(arg?: string): unknown {
  const raw = arg === '-' ? readFileSync(0, 'utf8') : arg?.startsWith('@') ? readFileSync(arg.slice(1), 'utf8') : arg;
  return JSON.parse((raw ?? '{}').replace(/^\uFEFF/, ''));
}
