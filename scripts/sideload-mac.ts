/**
 * Sideload manifest.xml into Word / Excel / PowerPoint for Mac (or remove it again) by copying it
 * into the app's sandboxed `wef` folder, as Microsoft documents for Office on Mac. Safe by construction:
 *
 *  - writes exactly one file with its own name (office-ai-addin.manifest.xml);
 *  - never overwrites a file in that folder unless it is our own add-in (same <Id>);
 *  - unsideload only deletes that one file, and only if it still holds our <Id>;
 *  - never launches, focuses or quits Word / Excel / PowerPoint.
 *
 * Usage:  npm run sideload:mac   [-- --host word|excel|powerpoint|all] [--wef-dir <dir>] [--manifest <file>] [--dry-run]
 *         npm run unsideload:mac [-- --host word|excel|powerpoint|all] [--wef-dir <dir>]
 * `--host` defaults to `word` (backwards compatible); `--wef-dir` / the env override only apply to a single host.
 * Env:    OFFICE_ADDIN_WEF_DIR overrides the target folder (used by tests).
 */
import { existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseManifest } from './manifest.ts';

export const SIDELOAD_FILE_NAME = 'office-ai-addin.manifest.xml';
export const WEF_DIR_ENV = 'OFFICE_ADDIN_WEF_DIR';
export const WORD_CONTAINER = join('Library', 'Containers', 'com.microsoft.Word');

/** Office for Mac apps that support sideloading through a `wef` folder. */
export type MacHost = 'word' | 'excel' | 'powerpoint';
export const MAC_HOSTS: readonly MacHost[] = ['word', 'excel', 'powerpoint'];

/** Sandbox bundle id (container folder name) per host. Note Microsoft's own casing: "Powerpoint". */
export const MAC_HOST_BUNDLES: Record<MacHost, string> = {
  word: 'com.microsoft.Word',
  excel: 'com.microsoft.Excel',
  powerpoint: 'com.microsoft.Powerpoint',
};

export const MAC_HOST_APP_NAMES: Record<MacHost, string> = {
  word: 'Microsoft Word',
  excel: 'Microsoft Excel',
  powerpoint: 'Microsoft PowerPoint',
};

export function defaultWefDir(home: string = homedir(), host: MacHost = 'word'): string {
  return join(home, 'Library', 'Containers', MAC_HOST_BUNDLES[host], 'Data', 'Documents', 'wef');
}

export function resolveWefDir(opts: { wefDir?: string; env?: Record<string, string | undefined>; home?: string; host?: MacHost } = {}): string {
  return resolve(opts.wefDir || opts.env?.[WEF_DIR_ENV] || defaultWefDir(opts.home, opts.host));
}

/**
 * Parse a `--host` value: `word|excel|powerpoint|all` (case-insensitive, `ppt` accepted).
 * Missing → `['word']` (backwards compatible). Unknown → an error message.
 */
export function parseHosts(value: string | undefined): { hosts: MacHost[] } | { error: string } {
  if (value === undefined || value === '') return { hosts: ['word'] };
  const v = value.trim().toLowerCase();
  if (v === 'all') return { hosts: [...MAC_HOSTS] };
  if (v === 'ppt') return { hosts: ['powerpoint'] };
  if ((MAC_HOSTS as readonly string[]).includes(v)) return { hosts: [v as MacHost] };
  return { error: `--host 取值无效：${value}（可选 word | excel | powerpoint | all）` };
}

export interface WefManifest {
  file: string;
  id?: string;
  displayName?: string;
}

/** Manifests currently in the wef folder (read-only). Missing folder → []. */
export function listWefManifests(wefDir: string): WefManifest[] {
  if (!existsSync(wefDir)) return [];
  return readdirSync(wefDir)
    .filter((f) => f.toLowerCase().endsWith('.xml'))
    .map((file) => {
      try {
        const info = parseManifest(readFileSync(join(wefDir, file), 'utf8'));
        return { file, id: info.id, displayName: info.displayName };
      } catch {
        return { file };
      }
    });
}

export type SideloadState = 'not-installed' | 'up-to-date' | 'outdated' | 'foreign';

/** Where our manifest stands in the wef folder (read-only). */
export function sideloadStatus(manifestXml: string, wefDir: string): { state: SideloadState; target: string; duplicates: string[] } {
  const target = join(wefDir, SIDELOAD_FILE_NAME);
  const id = parseManifest(manifestXml).id;
  const duplicates = listWefManifests(wefDir)
    .filter((m) => m.file !== SIDELOAD_FILE_NAME && id && m.id?.toLowerCase() === id.toLowerCase())
    .map((m) => m.file);
  if (!existsSync(target)) return { state: 'not-installed', target, duplicates };
  const current = readFileSync(target, 'utf8');
  if (parseManifest(current).id?.toLowerCase() !== id?.toLowerCase()) return { state: 'foreign', target, duplicates };
  return { state: current === manifestXml ? 'up-to-date' : 'outdated', target, duplicates };
}

export interface SideloadResult {
  ok: boolean;
  action: 'installed' | 'updated' | 'unchanged' | 'removed' | 'absent' | 'refused' | 'dry-run';
  target: string;
  message: string;
  /** Other manifests in wef that share our <Id> (e.g. left by office-addin-debugging). */
  duplicates?: string[];
}

export interface SideloadOptions {
  manifestPath: string;
  wefDir: string;
  dryRun?: boolean;
  /** Allow creating the wef folder even when Word's container is not found next to it. */
  allowMissingContainer?: boolean;
}

/**
 * The Office sandbox folder that must already exist for a default wef location (app launched once),
 * and which app it belongs to. Undefined for custom folders outside any Office container.
 */
export function containerOf(wefDir: string): { host: MacHost; documents: string } | undefined {
  for (const host of MAC_HOSTS) {
    const marker = join('Containers', MAC_HOST_BUNDLES[host]);
    const i = wefDir.indexOf(marker);
    // Match the whole folder name (com.microsoft.Word must not match com.microsoft.WordFoo).
    const next = wefDir.charAt(i + marker.length);
    if (i >= 0 && (next === '' || next === '/' || next === '\\')) {
      return { host, documents: join(wefDir.slice(0, i), 'Containers', MAC_HOST_BUNDLES[host], 'Data', 'Documents') };
    }
  }
  return undefined;
}

export function sideload(opts: SideloadOptions): SideloadResult {
  const target = join(opts.wefDir, SIDELOAD_FILE_NAME);
  if (!existsSync(opts.manifestPath)) return { ok: false, action: 'refused', target, message: `找不到清单：${opts.manifestPath}` };
  const xml = readFileSync(opts.manifestPath, 'utf8');
  const id = parseManifest(xml).id;
  if (!/<OfficeApp\b/.test(xml) || !id) return { ok: false, action: 'refused', target, message: `${opts.manifestPath} 不是有效的 Office 加载项清单（缺少 <OfficeApp>/<Id>）` };

  const container = containerOf(opts.wefDir);
  if (container && !existsSync(container.documents) && !opts.allowMissingContainer) {
    const app = MAC_HOST_APP_NAMES[container.host];
    return { ok: false, action: 'refused', target, message: `未找到 ${app.replace('Microsoft ', '')} 沙盒目录 ${container.documents}：请先安装并至少启动一次 ${app}。` };
  }
  if (existsSync(opts.wefDir) && !statSync(opts.wefDir).isDirectory()) {
    return { ok: false, action: 'refused', target, message: `${opts.wefDir} 存在但不是目录` };
  }

  const status = sideloadStatus(xml, opts.wefDir);
  const base = { target, duplicates: status.duplicates };
  if (status.state === 'foreign') {
    return { ...base, ok: false, action: 'refused', message: `${target} 已存在且属于另一个加载项（<Id> 不同），未覆盖。` };
  }
  if (status.state === 'up-to-date') return { ...base, ok: true, action: 'unchanged', message: `已侧载且内容一致：${target}` };
  if (opts.dryRun) return { ...base, ok: true, action: 'dry-run', message: `将${status.state === 'outdated' ? '更新' : '写入'} ${target}（dry-run，未改动）` };

  mkdirSync(opts.wefDir, { recursive: true });
  const tmp = join(dirname(target), `.${SIDELOAD_FILE_NAME}.${process.pid}.tmp`);
  writeFileSync(tmp, xml);
  renameSync(tmp, target);
  return {
    ...base,
    ok: true,
    action: status.state === 'outdated' ? 'updated' : 'installed',
    message: `${status.state === 'outdated' ? '已更新' : '已写入'} ${target}`,
  };
}

export function unsideload(opts: { wefDir: string; manifestPath?: string; dryRun?: boolean }): SideloadResult {
  const target = join(opts.wefDir, SIDELOAD_FILE_NAME);
  if (!existsSync(target)) return { ok: true, action: 'absent', target, message: `未侧载（${target} 不存在），无需移除。` };
  const ours = opts.manifestPath && existsSync(opts.manifestPath) ? parseManifest(readFileSync(opts.manifestPath, 'utf8')).id : undefined;
  if (!ours) return { ok: false, action: 'refused', target, message: '无法验证本项目清单的 <Id>，未删除任何侧载文件。' };
  const theirs = parseManifest(readFileSync(target, 'utf8')).id;
  if (ours && theirs?.toLowerCase() !== ours.toLowerCase()) {
    return { ok: false, action: 'refused', target, message: `${target} 的 <Id> 与本项目清单不同，未删除。` };
  }
  if (opts.dryRun) return { ok: true, action: 'dry-run', target, message: `将删除 ${target}（dry-run，未改动）` };
  rmSync(target);
  return { ok: true, action: 'removed', target, message: `已移除 ${target}（其他加载项清单未改动）` };
}

export function parseArgs(argv: string[]) {
  const out: { wefDir?: string; manifest?: string; host?: string; dryRun: boolean; remove: boolean; help: boolean } = { dryRun: false, remove: false, help: false };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--host') out.host = argv[++i] ?? '';
    else if (a.startsWith('--host=')) out.host = a.slice('--host='.length);
    else if (a === '--wef-dir') out.wefDir = argv[++i];
    else if (a.startsWith('--wef-dir=')) out.wefDir = a.slice('--wef-dir='.length);
    else if (a === '--manifest') out.manifest = argv[++i];
    else if (a.startsWith('--manifest=')) out.manifest = a.slice('--manifest='.length);
    else if (a === '--dry-run') out.dryRun = true;
    else if (a === '--remove' || a === '--uninstall') out.remove = true;
    else if (a === '-h' || a === '--help') out.help = true;
  }
  return out;
}

export interface HostRun {
  host: MacHost;
  wefDir: string;
  result: SideloadResult;
  /** `--host all`: the app is not installed / never launched, so it was skipped (not a failure). */
  skipped?: boolean;
}

/**
 * Run sideload / unsideload for one or more hosts. With several hosts, apps whose sandbox
 * container is missing are skipped instead of failing; `ok` is false when any host failed
 * or when nothing at all could be installed.
 */
export function runHosts(opts: {
  hosts: MacHost[];
  manifestPath: string;
  remove?: boolean;
  dryRun?: boolean;
  wefDir?: string;
  env?: Record<string, string | undefined>;
  home?: string;
}): { ok: boolean; runs: HostRun[]; error?: string } {
  const override = opts.wefDir || opts.env?.[WEF_DIR_ENV];
  if (override && opts.hosts.length > 1) {
    return { ok: false, runs: [], error: '--wef-dir / OFFICE_ADDIN_WEF_DIR 只能用于单个宿主，请改用 --host word|excel|powerpoint。' };
  }
  const multi = opts.hosts.length > 1;
  const runs: HostRun[] = opts.hosts.map((host) => {
    const wefDir = resolveWefDir({ wefDir: opts.wefDir, env: opts.env, home: opts.home, host });
    if (opts.remove) return { host, wefDir, result: unsideload({ wefDir, manifestPath: opts.manifestPath, dryRun: opts.dryRun }) };
    const container = containerOf(wefDir);
    if (multi && container && !existsSync(container.documents)) {
      return {
        host,
        wefDir,
        skipped: true,
        result: { ok: true, action: 'absent', target: join(wefDir, SIDELOAD_FILE_NAME), message: `跳过 ${MAC_HOST_APP_NAMES[host]}：未安装或尚未启动过（${container.documents} 不存在）` },
      };
    }
    return { host, wefDir, result: sideload({ manifestPath: opts.manifestPath, wefDir, dryRun: opts.dryRun, allowMissingContainer: !!override }) };
  });
  const failed = runs.some((r) => !r.result.ok);
  const nothing = !opts.remove && runs.length > 0 && runs.every((r) => r.skipped);
  return { ok: !failed && !nothing, runs, error: nothing ? '未找到任何已安装并启动过的 Office 应用（Word / Excel / PowerPoint）。' : undefined };
}

function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args.help) {
    console.log('用法: node scripts/sideload-mac.ts [--remove] [--host word|excel|powerpoint|all] [--wef-dir <dir>] [--manifest <file>] [--dry-run]');
    return;
  }
  const parsed = parseHosts(args.host);
  if ('error' in parsed) {
    console.error(parsed.error);
    process.exitCode = 1;
    return;
  }
  const manifestPath = resolve(args.manifest ?? 'manifest.xml');
  if (process.platform !== 'darwin' && !args.wefDir && !process.env[WEF_DIR_ENV]) {
    console.error('sideload:mac 仅适用于 macOS（或通过 --wef-dir 指定目标目录）。');
    process.exitCode = 1;
    return;
  }
  const { ok, runs, error } = runHosts({ hosts: parsed.hosts, manifestPath, remove: args.remove, dryRun: args.dryRun, wefDir: args.wefDir, env: process.env });
  if (error) console.error(`✗ ${error}`);
  const multi = runs.length > 1;
  for (const { host, result: r, skipped } of runs) {
    const prefix = multi ? `[${host}] ` : '';
    console.log(`${skipped ? '·' : r.ok ? '✓' : '✗'} ${prefix}${r.message}`);
    if (r.duplicates?.length) console.log(`! ${prefix}wef 中还有同 <Id> 的清单：${r.duplicates.join(', ')}（可能来自 office-addin-debugging），${MAC_HOST_APP_NAMES[host]} 可能显示两个条目。`);
  }
  const apps = runs.filter((r) => !r.skipped).map((r) => MAC_HOST_APP_NAMES[r.host].replace('Microsoft ', '')).join(' / ') || 'Word';
  if (ok && !args.remove && runs.some((r) => !r.skipped && r.result.action !== 'dry-run')) {
    console.log(`下一步：npm run dev（HTTPS）→ 重启 ${apps} → 开始 › 加载项（或 插入 › 我的加载项）› 选择「AI 文档助手」。`);
  }
  if (ok && args.remove && runs.some((r) => r.result.action === 'removed')) console.log(`重启 ${apps} 后加载项条目消失。`);
  if (!ok) process.exitCode = 1;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) main();
