// Python Office Worker 常驻子进程客户端：按需懒启动并通过 stdio JSON-RPC 2.0 复用进程，避免反复冷启动 Python。
import { spawn, spawnSync, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { existsSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';

const WORKER_SCRIPT = join(dirname(fileURLToPath(import.meta.url)), '..', '..', '..', 'workers', 'office', 'worker.py');
const DEFAULT_WORKER_TIMEOUT_MS = 60_000;
let cachedPythonBin: string | null = null;

// 探测已安装 python-pptx 与 Pillow 的 Python 解释器并缓存结果，规避多版本 Python 环境错配
function resolvePythonBin(): string {
  if (process.env.WARNESS_PYTHON) return process.env.WARNESS_PYTHON;
  if (cachedPythonBin) return cachedPythonBin;
  const candidates = process.platform === 'win32'
    ? ['python', 'py', 'D:\\env\\python\\python310\\python.exe', 'C:\\Python312\\python.exe', 'C:\\Python311\\python.exe', 'C:\\Python310\\python.exe']
    : ['python3', 'python'];
  for (const bin of candidates) {
    if (bin.includes('\\') && !existsSync(bin)) continue;
    const probe = spawnSync(bin, ['-c', 'import pptx, PIL; print(1)'], { timeout: 4000, windowsHide: true });
    if (probe.status === 0 && String(probe.stdout).trim() === '1') {
      cachedPythonBin = bin;
      return bin;
    }
  }
  cachedPythonBin = process.platform === 'win32' ? 'python' : 'python3';
  return cachedPythonBin;
}

export class OfficeWorkerError extends Error {
  code: number;
  constructor(code: number, message: string) {
    super(message);
    this.code = code;
  }
}

export class OfficeWorkerClient {
  private proc: ChildProcessWithoutNullStreams | null = null;
  private nextId = 1;
  private pending = new Map<number, { resolve: (value: unknown) => void; reject: (error: Error) => void; timer: ReturnType<typeof setTimeout> }>();

  private ensureStarted() {
    if (this.proc && !this.proc.killed && this.proc.exitCode === null) return this.proc;
    const proc = spawn(resolvePythonBin(), [WORKER_SCRIPT], { stdio: ['pipe', 'pipe', 'pipe'] });
    this.proc = proc;

    const rl = createInterface({ input: proc.stdout, crlfDelay: Infinity });
    rl.on('line', line => {
      const trimmed = line.trim();
      if (!trimmed) return;
      let msg: Record<string, unknown>;
      try { msg = JSON.parse(trimmed) as Record<string, unknown>; } catch { return; }
      const id = msg.id;
      if (typeof id !== 'number') return;
      const entry = this.pending.get(id);
      if (!entry) return;
      this.pending.delete(id);
      clearTimeout(entry.timer);
      if (msg.error && typeof msg.error === 'object') {
        const err = msg.error as { code?: number; message?: string };
        entry.reject(new OfficeWorkerError(err.code ?? -32050, err.message ?? 'OFFICE_WORKER_ERROR'));
      } else {
        entry.resolve(msg.result);
      }
    });

    const failAll = (reason: string) => {
      for (const [id, entry] of this.pending) {
        this.pending.delete(id);
        clearTimeout(entry.timer);
        entry.reject(new OfficeWorkerError(-32051, reason));
      }
      if (this.proc === proc) this.proc = null;
    };

    proc.on('error', err => failAll('OFFICE_WORKER_SPAWN_FAILED: ' + err.message));
    proc.on('exit', code => failAll('OFFICE_WORKER_EXITED: ' + String(code)));
    return proc;
  }

  invoke(method: string, params: Record<string, unknown>, timeoutMs = DEFAULT_WORKER_TIMEOUT_MS): Promise<unknown> {
    const proc = this.ensureStarted();
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new OfficeWorkerError(-32052, 'OFFICE_WORKER_TIMEOUT'));
      }, timeoutMs);
      this.pending.set(id, { resolve, reject, timer });
      proc.stdin.write(JSON.stringify({ jsonrpc: '2.0', id, method, params }) + '\n', err => {
        if (err) {
          this.pending.delete(id);
          clearTimeout(timer);
          reject(new OfficeWorkerError(-32051, err.message));
        }
      });
    });
  }

  shutdown() {
    if (this.proc && !this.proc.killed) {
      this.proc.kill();
      this.proc = null;
    }
  }
}
