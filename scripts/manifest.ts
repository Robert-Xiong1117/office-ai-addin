/**
 * Lightweight, offline checks of manifest.xml for local sideloading (no XML schema validation:
 * `npm run validate:manifest` does that). Node built-ins + erasable TypeScript only.
 */
import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

export const DEV_ORIGIN = 'https://localhost:3000';

export interface ManifestInfo {
  id?: string;
  version?: string;
  displayName?: string;
  /** Every distinct DefaultValue / AppDomain URL found in the manifest. */
  urls: string[];
  /** Icon URLs with the size the manifest declares for them (from the resid or file name). */
  icons: { url: string; size?: number }[];
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export function parseManifest(xml: string): ManifestInfo {
  const id = /<Id>\s*([^<\s]+)\s*<\/Id>/.exec(xml)?.[1];
  const version = /<Version>\s*([^<\s]+)\s*<\/Version>/.exec(xml)?.[1];
  const displayName = /<DisplayName\s+DefaultValue="([^"]*)"/.exec(xml)?.[1];
  const urls = new Set<string>();
  for (const m of xml.matchAll(/(?:DefaultValue="|<AppDomain>)(https?:\/\/[^"<\s]+)/g)) urls.add(m[1]);
  const icons = new Map<string, number | undefined>();
  for (const m of xml.matchAll(/<(IconUrl|HighResolutionIconUrl|bt:Image)\b[^>]*DefaultValue="([^"]+)"[^>]*>/g)) {
    const url = m[2];
    const size = Number(/(\d+)x\d+/.exec(m[0])?.[1] ?? /icon-(\d+)\.png/i.exec(url)?.[1]) || undefined;
    icons.set(url, size);
  }
  return { id, version, displayName, urls: [...urls], icons: [...icons].map(([url, size]) => ({ url, size })) };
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
  const path = join(projectDir, manifestFile);
  if (!existsSync(path)) return { info: { urls: [], icons: [] }, issues: [{ level: 'error', message: `${manifestFile} 不存在` }], files: [] };
  const xml = readFileSync(path, 'utf8');
  const info = parseManifest(xml);
  if (!/<OfficeApp\b/.test(xml)) issues.push({ level: 'error', message: '缺少 <OfficeApp> 根元素' });
  if (!info.id || !GUID.test(info.id)) issues.push({ level: 'error', message: `<Id> 不是合法 GUID：${info.id ?? '(缺失)'}` });
  if (!info.version || !/^\d+(\.\d+){1,3}$/.test(info.version)) issues.push({ level: 'error', message: `<Version> 格式无效：${info.version ?? '(缺失)'}` });
  for (const url of info.urls) {
    if (!url.startsWith('https://')) issues.push({ level: 'error', message: `Office 要求 HTTPS：${url}` });
    else if (!url.startsWith(origin)) issues.push({ level: 'warn', message: `URL 不在开发源 ${origin} 上：${url}` });
  }
  if (!info.icons.length) issues.push({ level: 'error', message: '未声明任何图标' });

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
