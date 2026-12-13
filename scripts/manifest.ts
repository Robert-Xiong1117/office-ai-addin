/**
 * Lightweight, offline checks of manifest.xml for local sideloading (no XML schema validation:
 * `npm run validate:manifest` does that). Node built-ins + erasable TypeScript only.
 */
import { existsSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';

export const DEV_ORIGIN = 'https://localhost:3000';

export interface ManifestResourceRef {
  tag: string;
  url: string;
  resid?: string;
}

export interface ManifestInfo {
  id?: string;
  version?: string;
  displayName?: string;
  /** Every distinct DefaultValue / AppDomain URL found in the manifest. */
  urls: string[];
  /** Every <SourceLocation> (direct DefaultValue or resolved via resid → <bt:Url>). */
  sourceLocations: ManifestResourceRef[];
  /** Unresolved <SourceLocation resid="..."/> references. */
  unresolvedSourceResids: string[];
  /** Icon URLs with the size the manifest declares for them (from the resid or file name). */
  icons: { url: string; size?: number; tag?: string }[];
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function attr(tagBody: string, name: string): string | undefined {
  return new RegExp(`\\b${name}="([^"]*)"`).exec(tagBody)?.[1];
}

export function parseManifest(xml: string): ManifestInfo {
  const id = /<Id>\s*([^<\s]+)\s*<\/Id>/.exec(xml)?.[1];
  const version = /<Version>\s*([^<\s]+)\s*<\/Version>/.exec(xml)?.[1];
  const displayName = /<DisplayName\s+DefaultValue="([^"]*)"/.exec(xml)?.[1];
  const urls = new Set<string>();
  for (const m of xml.matchAll(/(?:DefaultValue="|<AppDomain>)(https?:\/\/[^"<\s]+)/g)) urls.add(m[1]);

  // Index <bt:Url id="..." DefaultValue="..."/> so <SourceLocation resid="..."/> can be resolved.
  const btUrls = new Map<string, string>();
  for (const m of xml.matchAll(/<bt:Url\b([^>]*)>/g)) {
    const rid = attr(m[1], 'id');
    const val = attr(m[1], 'DefaultValue');
    if (rid && val) btUrls.set(rid, val);
  }

  const sourceLocations: ManifestResourceRef[] = [];
  const unresolvedSourceResids: string[] = [];
  const seenSource = new Set<string>();
  for (const m of xml.matchAll(/<SourceLocation\b([^>]*)>/g)) {
    const direct = attr(m[1], 'DefaultValue');
    const resid = attr(m[1], 'resid');
    if (direct !== undefined) {
      const key = `direct:${direct}`;
      if (!seenSource.has(key)) {
        seenSource.add(key);
        sourceLocations.push({ tag: 'SourceLocation', url: direct });
      }
      if (direct) urls.add(direct);
    } else if (resid) {
      const resolved = btUrls.get(resid);
      if (resolved !== undefined) {
        const key = `resid:${resid}:${resolved}`;
        if (!seenSource.has(key)) {
          seenSource.add(key);
          sourceLocations.push({ tag: 'SourceLocation', url: resolved, resid });
        }
        if (resolved) urls.add(resolved);
      } else {
        unresolvedSourceResids.push(resid);
      }
    }
  }

  const icons = new Map<string, { size?: number; tag: string }>();
  for (const m of xml.matchAll(/<(IconUrl|HighResolutionIconUrl|bt:Image)\b([^>]*)>/g)) {
    const tag = m[1];
    const url = attr(m[2], 'DefaultValue');
    if (url === undefined) continue;
    const size = Number(/(\d+)x\d+/.exec(m[0])?.[1] ?? /icon-(\d+)\.png/i.exec(url)?.[1]) || undefined;
    icons.set(url, { size: size ?? icons.get(url)?.size, tag });
    if (url) urls.add(url);
  }

  return {
    id,
    version,
    displayName,
    urls: [...urls],
    sourceLocations,
    unresolvedSourceResids,
    icons: [...icons].map(([url, meta]) => ({ url, size: meta.size, tag: meta.tag })),
  };
}

/** Width/height of a PNG file, or undefined if it is not a PNG. */
export function pngSize(buf: Buffer): { width: number; height: number } | undefined {
  const sig = '89504e470d0a1a0a';
  if (buf.length < 24 || buf.subarray(0, 8).toString('hex') !== sig || buf.subarray(12, 16).toString('ascii') !== 'IHDR') return undefined;
  return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
}

export interface ManifestIssue {
  level: 'error' | 'warn';
  message: string;
}

export interface ManifestCheck {
  info: ManifestInfo;
  issues: ManifestIssue[];
  /** Dev-origin URLs mapped to files under each served root (public/ for vite, dist/ when built). */
  files: { url: string; path: string; root: string; exists: boolean; png?: { width: number; height: number } }[];
}

/**
 * Check the manifest against the repo: valid Id, every URL on the dev origin, and every icon /
 * page served by the dev server present on disk (public/ or project root for index.html).
 * `roots` lists the folders Vite serves at "/" (default: project root for index.html, public/).
 */
export function checkManifest(projectDir: string, manifestFile = 'manifest.xml', origin = DEV_ORIGIN): ManifestCheck {
  const issues: ManifestIssue[] = [];
  const path = resolve(projectDir, manifestFile);
  if (!existsSync(path)) {
    return {
      info: { urls: [], sourceLocations: [], unresolvedSourceResids: [], icons: [] },
      issues: [{ level: 'error', message: `${manifestFile} 不存在` }],
      files: [],
    };
  }
  const xml = readFileSync(path, 'utf8');
  const info = parseManifest(xml);
  if (!/<OfficeApp\b/.test(xml)) issues.push({ level: 'error', message: '缺少 <OfficeApp> 根元素' });
  if (!info.id || !GUID.test(info.id)) issues.push({ level: 'error', message: `<Id> 不是合法 GUID：${info.id ?? '(缺失)'}` });
  if (!info.version || !/^\d+(\.\d+){1,3}$/.test(info.version)) issues.push({ level: 'error', message: `<Version> 格式无效：${info.version ?? '(缺失)'}` });

  if (!info.sourceLocations.length && !info.unresolvedSourceResids.length) {
    issues.push({ level: 'error', message: '缺少 <SourceLocation> 任务窗格入口地址' });
  }
  for (const resid of info.unresolvedSourceResids) {
    issues.push({ level: 'error', message: `<SourceLocation resid="${resid}"/> 未在 <bt:Urls> 中找到对应定义` });
  }
  if (!info.icons.length) issues.push({ level: 'error', message: '未声明任何图标' });

  const seenUrls = new Set<string>();
  const protocols = new Set<string>();
  const origins = new Set<string>();
  for (const url of info.urls) {
    if (seenUrls.has(url)) continue;
    seenUrls.add(url);
    let parsed: URL | undefined;
    try {
      parsed = new URL(url);
    } catch {
      issues.push({ level: 'error', message: `清单中包含非法 URL（需为完整 HTTPS 地址）：${url || '(空)'}` });
      continue;
    }
    protocols.add(parsed.protocol);
    origins.add(parsed.origin);
    if (parsed.protocol !== 'https:') {
      issues.push({ level: 'error', message: `Office 要求 HTTPS：${url}` });
    } else if (parsed.origin !== origin) {
      issues.push({ level: 'warn', message: `URL 不在开发源 ${origin} 上：${url}` });
    }
  }
  if (protocols.size > 1) {
    issues.push({ level: 'error', message: `清单存在混用协议（${[...protocols].join(' / ')}），请统一使用 https://` });
  }
  if (origins.size > 1) {
    issues.push({ level: 'warn', message: `清单中存在多个不同源（${[...origins].join('、')}），请确认 HTTPS 源一致` });
  }

  for (const src of info.sourceLocations) {
    if (!src.url.trim()) {
      issues.push({ level: 'error', message: `<SourceLocation${src.resid ? ` resid="${src.resid}"` : ''}> 地址为空` });
    }
  }
  for (const icon of info.icons) {
    if (!icon.url.trim()) {
      issues.push({ level: 'error', message: `<${icon.tag ?? 'IconUrl'}> 图标地址为空` });
    }
  }

  const files: ManifestCheck['files'] = [];
  for (const url of info.urls.filter((u) => u.startsWith(origin + '/'))) {
    const rel = decodeURIComponent(new URL(url).pathname).replace(/^\/+/, '') || 'index.html';
    // Vite serves index.html from the project root and static assets from public/.
    const root = rel === 'index.html' ? '.' : 'public';
    const file = join(projectDir, root, rel);
    const exists = existsSync(file);
    const entry: ManifestCheck['files'][number] = { url, path: file, root, exists };
    if (!exists) issues.push({ level: 'error', message: `清单引用的文件不存在：${url} → ${join(root, rel)}` });
    else if (rel.endsWith('.png')) {
      entry.png = pngSize(readFileSync(file));
      const want = info.icons.find((i) => i.url === url)?.size;
      if (!entry.png) issues.push({ level: 'error', message: `不是有效的 PNG：${join(root, rel)}` });
      else if (want && (entry.png.width !== want || entry.png.height !== want)) {
        issues.push({ level: 'error', message: `图标尺寸不符：${join(root, rel)} 为 ${entry.png.width}x${entry.png.height}，清单要求 ${want}x${want}` });
      }
    }
    files.push(entry);
  }
  return { info, issues, files };
}
