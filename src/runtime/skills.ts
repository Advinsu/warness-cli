// Skill 发现与加载器：合并内置技能与工作区 `.warness/skills/` 自定义技能（同名时工作区优先覆盖）。
import { existsSync, lstatSync, readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const BUILTIN_SKILLS_DIR = join(dirname(fileURLToPath(import.meta.url)), '..', '..', 'skills');

export interface SkillMeta {
  name: string;
  title: string;
  description: string;
  scope: 'builtin' | 'workspace';
  path: string;
}

function parseSkillHeader(content: string, fallbackName: string): { title: string; description: string } {
  const lines = content.split(/\r?\n/);
  let title = fallbackName;
  let description = '';
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed) continue;
    if (trimmed.startsWith('# ') && title === fallbackName) {
      title = trimmed.slice(2).trim();
      continue;
    }
    if (!trimmed.startsWith('#') && !description) {
      description = trimmed;
      break;
    }
  }
  return { title, description };
}

function scanDir(dir: string, scope: 'builtin' | 'workspace'): SkillMeta[] {
  if (!existsSync(dir)) return [];
  const entries = readdirSync(dir, { withFileTypes: true });
  const results: SkillMeta[] = [];
  for (const entry of entries) {
    const packaged = entry.isDirectory();
    if (!packaged && (!entry.isFile() || !entry.name.endsWith('.md'))) continue;
    const name = packaged ? entry.name : entry.name.slice(0, -3);
    const fullPath = packaged ? join(dir, name, 'SKILL.md') : join(dir, entry.name);
    if (!existsSync(fullPath) || !lstatSync(fullPath).isFile()) continue;
    const content = readFileSync(fullPath, 'utf8');
    const { title, description } = parseSkillHeader(content, name);
    results.push({ name, title, description, scope, path: fullPath });
  }
  return results;
}

export function listSkills(workspacePath?: string): SkillMeta[] {
  const map = new Map<string, SkillMeta>();
  for (const item of scanDir(BUILTIN_SKILLS_DIR, 'builtin')) {
    map.set(item.name, item);
  }
  if (workspacePath && process.env.WARNESS_PLATFORM_OFFICE !== '1') {
    for (const item of scanDir(join(workspacePath, '.warness', 'skills'), 'workspace')) {
      map.set(item.name, item);
    }
  }
  return Array.from(map.values()).sort((a, b) => a.name.localeCompare(b.name));
}

export function loadSkill(name: string, workspacePath?: string): { meta: SkillMeta; content: string } | null {
  // Platform mounts are read-only packages scoped to this container's workspace.
  const mounted = /^platform-([0-9a-f]{24})$/.exec(name);
  if (workspacePath === '/workspace/work' && mounted) {
    const path = join('/workspace/.workspace/skills', mounted[1], 'SKILL.md');
    if (!existsSync(path) || !lstatSync(path).isFile()) return null;
    const content = readFileSync(path, 'utf8');
    return { meta: { name, ...parseSkillHeader(content, name), scope: 'workspace', path }, content };
  }
  const all = listSkills(workspacePath);
  const found = all.find(s => s.name === name);
  if (!found) return null;
  return { meta: found, content: readFileSync(found.path, 'utf8') };
}
