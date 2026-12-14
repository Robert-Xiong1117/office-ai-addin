/**
 * `npm run build:manifest -- --url https://addin.example.com [--out dist/manifest.prod.xml] [--dry-run]`
 *
 * Generates a production Office Add-in manifest from manifest.xml: every dev URL
 * `https://localhost:3000` (in DefaultValue attributes and <AppDomain>) is replaced with the
 * production HTTPS base URL, and <AppDomains> is set to the production origin. The source
 * manifest is never modified. The output is re-checked (well-formed XML, Id/Version, HTTPS-only,
 * no dev URL left) before it is written. Node built-ins + erasable TypeScript only.
 */
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { DEV_ORIGIN, parseManifest } from './manifest.ts';

export const DEFAULT_OUT = join('dist', 'manifest.prod.xml');

export type UrlCheck = { ok: true; base: string; origin: string } | { ok: false; error: string };

const LOOPBACK = /^(localhost|127(?:\.\d{1,3}){3}|\[::1\]|0\.0\.0\.0|.*\.localhost)$/i;

/**
 * Strictly validate a production base URL: absolute `https://`, a real host name (not loopback),
 * no credentials, query string or fragment, and no characters that would need XML escaping.
 * Returns the normalized base (no trailing slash) and its origin.
 */
export function validateProductionUrl(input: string | undefined): UrlCheck {
  const raw = (input ?? '').trim();
  if (!raw) return { ok: false, error: '缺少 --url（例如 --url https://addin.example.com）' };
  if (/\s/.test(raw)) return { ok: false, error: `URL 不能包含空白字符：${raw}` };
  if (!/^https:\/\//i.test(raw)) return { ok: false, error: `生产地址必须以 https:// 开头：${raw}` };
  let u: URL;
  try {
    u = new URL(raw);
  } catch {
    return { ok: false, error: `不是合法的 URL：${raw}` };
  }
  if (u.protocol !== 'https:') return { ok: false, error: `生产地址必须使用 HTTPS：${raw}` };
  if (u.username || u.password || /^https:\/\/[^/]*@/i.test(raw)) return { ok: false, error: 'URL 不能包含用户名/密码等凭证' };
  if (raw.includes('?')) return { ok: false, error: 'URL 不能包含查询参数（?）' };
  if (raw.includes('#')) return { ok: false, error: 'URL 不能包含片段（#）' };
  if (!u.hostname || LOOPBACK.test(u.hostname)) return { ok: false, error: `生产地址不能是本机/回环地址：${u.hostname || '(空)'}` };
  if (!u.hostname.includes('.') && !u.hostname.startsWith('[')) return { ok: false, error: `主机名需为完整域名：${u.hostname}` };
  if (/[<>"'&\\]/.test(decodeURIComponentSafe(u.pathname)) || /[<>"'&\\]/.test(raw)) return { ok: false, error: 'URL 包含不允许的字符（< > " \' & \\）' };
  const base = `${u.origin}${u.pathname.replace(/\/+$/, '')}`;
  return { ok: true, base, origin: u.origin };
}

function decodeURIComponentSafe(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

export interface Replacement {
  /** Element (or attribute owner) the URL was found in, e.g. "IconUrl", "bt:Url", "AppDomain". */
  tag: string;
  from: string;
  to: string;
}

export interface BuildResult {
  xml: string;
  replacements: Replacement[];
  appDomains: string[];
  issues: string[];
}

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/** Remove XML comments (keeping offsets irrelevant: used only for checks). */
const stripComments = (xml: string) => xml.replace(/<!--[\s\S]*?-->/g, '');

/**
 * Minimal well-formedness check: balanced, properly nested elements; attribute quotes closed;
 * single root. Comments, the XML declaration and CDATA are skipped.
 */
export function checkWellFormed(xml: string): string[] {
  const issues: string[] = [];
  const body = xml.replace(/<!--[\s\S]*?-->/g, '').replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '').replace(/<\?[\s\S]*?\?>/g, '');
  const stack: string[] = [];
  let roots = 0;
  const tagRe = /<(\/?)([A-Za-z_][\w:.-]*)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g;
  let last = 0;
  for (let m = tagRe.exec(body); m; m = tagRe.exec(body)) {
    const between = body.slice(last, m.index);
    if (between.includes('<')) issues.push(`无法解析的标签附近：${between.slice(between.indexOf('<'), between.indexOf('<') + 40)}`);
    last = tagRe.lastIndex;
    const [, closing, name, , selfClosing] = m;
    if (closing) {
      const open = stack.pop();
      if (open !== name) {
        issues.push(`标签未正确嵌套：</${name}> 对应 <${open ?? '(无)'}>`);
        break;
      }
    } else if (!selfClosing) {
      if (!stack.length) roots++;
      stack.push(name);
    } else if (!stack.length) roots++;
  }
  const rest = body.slice(last);
  if (rest.includes('<')) issues.push('文档末尾存在无法解析的标签');
  if (stack.length) issues.push(`标签未闭合：<${stack.at(-1)}>`);
  if (roots !== 1) issues.push(`XML 必须有且只有一个根元素（实际 ${roots} 个）`);
  return issues;
}

/**
 * Replace the dev origin with `base` in DefaultValue attributes and <AppDomain>, then make
 * <AppDomains> list exactly the production origin. Pure: returns the new XML and a summary.
 */
export function buildProductionManifest(xml: string, base: string, devOrigin: string = DEV_ORIGIN): BuildResult {
  const origin = new URL(base).origin;
  const replacements: Replacement[] = [];
  // Exact dev origin followed by a path, closing quote or "<" (so https://localhost:30001 never matches).
  const attrRe = new RegExp(`<([\\w:]+)\\b([^>]*?)DefaultValue="${escapeRe(devOrigin)}(?=[/"])([^"]*)"`, 'g');
  let out = xml.replace(attrRe, (_all, tag: string, mid: string, path: string) => {
    const to = `${base}${path}`;
    replacements.push({ tag, from: `${devOrigin}${path}`, to });
    return `<${tag}${mid}DefaultValue="${to}"`;
  });

  // <AppDomains>: drop dev-origin entries, keep others, ensure the production origin is present once.
  let appDomains: string[] = [];
  const domainsRe = /<AppDomains>([\s\S]*?)<\/AppDomains>/;
  const block = domainsRe.exec(out);
  const existing = block ? [...block[1].matchAll(/<AppDomain>\s*([^<]*?)\s*<\/AppDomain>/g)].map((m) => m[1]) : [];
  for (const d of existing) if (d === devOrigin || d.startsWith(`${devOrigin}/`)) replacements.push({ tag: 'AppDomain', from: d, to: origin });
  appDomains = [...new Set([...existing.filter((d) => d !== devOrigin && !d.startsWith(`${devOrigin}/`)), origin])];
  const indent = block ? (/\n([ \t]*)<AppDomain>/.exec(block[1])?.[1] ?? '    ') : '    ';
  const outer = block ? (/\n([ \t]*)<\/AppDomains>/.exec(block[0])?.[1] ?? '  ') : '  ';
  const rendered = `<AppDomains>\n${appDomains.map((d) => `${indent}<AppDomain>${d}</AppDomain>`).join('\n')}\n${outer}</AppDomains>`;
  if (block) out = out.replace(domainsRe, rendered);
  else if (/\n([ \t]*)<Hosts>/.test(out)) out = out.replace(/\n([ \t]*)<Hosts>/, (_m, ws: string) => `\n${ws}${rendered}\n${ws}<Hosts>`);

  // The header comment still mentions the dev URL: describe the build instead.
  out = out.replace(/(<!--[\s\S]*?-->)/, (c) => (c.includes(devOrigin) ? `<!-- Production manifest generated by scripts/build-manifest.ts for ${base} . Do not edit by hand. -->` : c));

  return { xml: out, replacements, appDomains, issues: verifyProductionManifest(out, base, devOrigin) };
}

/** Checks the generated manifest must pass before it is written. */
export function verifyProductionManifest(xml: string, base: string, devOrigin: string = DEV_ORIGIN): string[] {
  const issues = checkWellFormed(xml);
  const info = parseManifest(xml);
  const origin = new URL(base).origin;
  if (!/<OfficeApp\b/.test(xml)) issues.push('缺少 <OfficeApp> 根元素');
  if (!info.id || !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(info.id)) issues.push(`<Id> 不是合法 GUID：${info.id ?? '(缺失)'}`);
  if (!info.version || !/^\d+(\.\d+){1,3}$/.test(info.version)) issues.push(`<Version> 格式无效：${info.version ?? '(缺失)'}`);
  if (!info.sourceLocations.length) issues.push('缺少 <SourceLocation>');
  if (stripComments(xml).includes(devOrigin)) issues.push(`仍有未替换的开发地址 ${devOrigin}`);
  for (const url of info.urls) {
    if (!url.startsWith('https://')) issues.push(`非 HTTPS 地址：${url}`);
    else if (new URL(url).origin !== origin) issues.push(`地址不在生产源 ${origin} 上：${url}`);
  }
  if (!new RegExp(`<AppDomain>${escapeRe(origin)}</AppDomain>`).test(xml)) issues.push(`<AppDomains> 未包含 ${origin}`);
  return issues;
}

export function parseArgs(argv: string[]) {
  const out: { url?: string; out?: string; manifest?: string; dryRun: boolean; help: boolean; unknown: string[] } = { dryRun: false, help: false, unknown: [] };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--url') out.url = argv[++i];
    else if (a.startsWith('--url=')) out.url = a.slice('--url='.length);
    else if (a === '--out') out.out = argv[++i];
    else if (a.startsWith('--out=')) out.out = a.slice('--out='.length);
    else if (a === '--manifest') out.manifest = argv[++i];
    else if (a.startsWith('--manifest=')) out.manifest = a.slice('--manifest='.length);
    else if (a === '--dry-run') out.dryRun = true;
    else if (a === '-h' || a === '--help') out.help = true;
    else out.unknown.push(a);
  }
  return out;
}

export interface RunResult {
  ok: boolean;
  lines: string[];
  outPath?: string;
  written?: boolean;
}

/** CLI logic without process side effects other than writing `--out` (skipped with --dry-run). */
export function run(argv: string[], cwd: string = process.cwd()): RunResult {
  const args = parseArgs(argv);
  if (args.help) return { ok: true, lines: ['用法: npm run build:manifest -- --url https://addin.example.com [--out dist/manifest.prod.xml] [--manifest manifest.xml] [--dry-run]'] };
  if (args.unknown.length) return { ok: false, lines: [`✗ 未知参数：${args.unknown.join(' ')}`] };
  const url = validateProductionUrl(args.url);
  if (!url.ok) return { ok: false, lines: [`✗ ${url.error}`] };
  const manifestPath = resolve(cwd, args.manifest ?? 'manifest.xml');
  if (!existsSync(manifestPath)) return { ok: false, lines: [`✗ 找不到清单：${manifestPath}`] };
  const outPath = resolve(cwd, args.out ?? DEFAULT_OUT);
  if (outPath === manifestPath) return { ok: false, lines: ['✗ --out 不能覆盖源 manifest.xml'] };

  const src = readFileSync(manifestPath, 'utf8');
  const built = buildProductionManifest(src, url.base);
  const lines = [
    `生产清单：${manifestPath} → ${outPath}${args.dryRun ? '（dry-run，未写入）' : ''}`,
    `目标地址：${url.base}（AppDomain：${url.origin}）`,
    `替换 ${built.replacements.length} 处 ${DEV_ORIGIN}：`,
  ];
  const byTag = new Map<string, number>();
  for (const r of built.replacements) byTag.set(r.tag, (byTag.get(r.tag) ?? 0) + 1);
  lines.push(`  按元素：${[...byTag].map(([t, n]) => `${t}×${n}`).join('，') || '(无)'}`);
  const distinct = [...new Map(built.replacements.map((r) => [`${r.from}→${r.to}`, r])).values()];
  for (const r of distinct) lines.push(`  ${r.from} → ${r.to}`);
  lines.push(`  <AppDomains>：${built.appDomains.join('，')}`);
  if (!built.replacements.length) built.issues.push(`未在清单中找到 ${DEV_ORIGIN}，无可替换内容`);
  if (built.issues.length) return { ok: false, lines: [...lines, ...built.issues.map((i) => `✗ ${i}`)], outPath };
  lines.push('✓ 结构校验通过（XML 闭合、Id/Version、全部 HTTPS 且同源、无残留开发地址）');
  if (args.dryRun) return { ok: true, lines, outPath, written: false };

  mkdirSync(dirname(outPath), { recursive: true });
  const tmp = `${outPath}.${process.pid}.tmp`;
  writeFileSync(tmp, built.xml);
  renameSync(tmp, outPath);
  lines.push(`✓ 已写入 ${outPath}`, `建议：npx --yes office-addin-manifest validate ${args.out ?? DEFAULT_OUT}`);
  return { ok: true, lines, outPath, written: true };
}

function main() {
  const r = run(process.argv.slice(2));
  for (const l of r.lines) (r.ok ? console.log : console.error)(l);
  if (!r.ok) process.exitCode = 1;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) main();
