/**
 * `npm run doctor`: read-only health check of the local Word-for-Mac sideload / HTTPS setup.
 *
 * Checks Node, the office-addin dev certificates, Microsoft Word, Word's `wef` sideload folder,
 * manifest.xml (+ the icons/pages it references) and ports 3000 / 8787, then prints next steps.
 * It never installs certificates, never asks for a password, never writes files and never
 * launches or focuses Word. Exit code 1 only on hard failures (Node too old, broken manifest).
 */
import { execFileSync } from 'node:child_process';
import { X509Certificate } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import http from 'node:http';
import https from 'node:https';
import net from 'node:net';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { devCertsDir, devCertsUsable, inspectDevCerts, type DevCertReport } from '../server/devCerts.ts';
import { checkManifest, DEV_ORIGIN, type ManifestCheck } from './manifest.ts';
import { resolveWefDir, sideloadStatus, listWefManifests, SIDELOAD_FILE_NAME } from './sideload-mac.ts';

export type Level = 'ok' | 'warn' | 'fail' | 'info';
export interface Check {
  name: string;
  level: Level;
  detail: string;
  /** Extra indented lines. */
  notes?: string[];
  /** A command or action that fixes / continues from this check. */
  next?: string;
  /** Single copy-pasteable shell command to remediate this check. */
  fixCommand?: string;
}

export interface CertValidityInfo {
  validFrom: Date;
  validTo: Date;
  daysLeft: number;
  expired: boolean;
  notYetValid: boolean;
  coversLocalhost: boolean;
  subject: string;
  issuer: string;
}

/** Parse X.509 certificate validity window and localhost SAN coverage without touching Keychain. */
export function parseCertificateValidity(pemOrDer: Buffer | string, now: Date = new Date()): CertValidityInfo {
  const x = new X509Certificate(pemOrDer);
  const validFrom = new Date(x.validFrom);
  const validTo = new Date(x.validTo);
  const daysLeft = Math.floor((validTo.getTime() - now.getTime()) / 86_400_000);
  return {
    validFrom,
    validTo,
    daysLeft,
    expired: validTo.getTime() < now.getTime(),
    notYetValid: validFrom.getTime() > now.getTime(),
    coversLocalhost: x.checkHost('localhost') !== undefined,
    subject: x.subject,
    issuer: x.issuer,
  };
}

export const WORD_APP = '/Applications/Microsoft Word.app';
export const CERT_COMMAND = 'npx office-addin-dev-certs install';

/** "v22.18.0" >= "22.18" ? */
export function versionAtLeast(version: string, min: string): boolean {
  const a = version.replace(/^v/, '').split('.').map(Number);
  const b = min.replace(/^[^\d]*/, '').split('.').map(Number);
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    const x = a[i] || 0;
    const y = b[i] || 0;
    if (x !== y) return x > y;
  }
  return true;
}

export function checkNode(version: string, engines = '>=22.18'): Check {
  const ok = versionAtLeast(version, engines);
  return {
    name: 'Node.js',
    level: ok ? 'ok' : 'fail',
    detail: `${version}（要求 ${engines}，用于直接运行 server/*.ts）`,
    next: ok ? undefined : '升级 Node 到 22.18 或更高版本（nvm install 22 / brew upgrade node）',
    fixCommand: ok ? undefined : 'brew upgrade node',
  };
}

export function checkCerts(r: DevCertReport, opts: { trustedCa?: boolean } = {}): Check {
  const name = 'HTTPS 开发证书';
  if (!r.keyExists || !r.certExists) {
    const missing = [!r.certExists && 'localhost.crt', !r.keyExists && 'localhost.key'].filter(Boolean).join('、');
    return {
      name,
      level: 'warn',
      detail: `${r.dir} 中缺少 ${missing} → dev server 将回退为 HTTP（仅浏览器模拟可用，Word 无法加载）`,
      next: `在终端手动运行一次：${CERT_COMMAND}（会弹出 macOS 钥匙串/管理员授权，需本人确认）`,
      fixCommand: CERT_COMMAND,
    };
  }
  const renewCmd = `npx office-addin-dev-certs uninstall && ${CERT_COMMAND}`;
  if (r.error) return { name, level: 'warn', detail: r.error, next: `重新生成：${renewCmd}`, fixCommand: renewCmd };
  const from = r.validFrom ? r.validFrom.toISOString().slice(0, 10) : '?';
  const until = r.validTo ? r.validTo.toISOString().slice(0, 10) : '?';
  const notes: string[] = [`有效期窗口：${from} ~ ${until}`];
  if (opts.trustedCa === false) notes.push('钥匙串中未找到「Developer CA for Microsoft Office Add-ins」，Word 可能不信任该证书');
  if (opts.trustedCa === true) notes.push('钥匙串中已有「Developer CA for Microsoft Office Add-ins」');
  if (!r.caExists) notes.push('未找到 ca.crt');
  if (r.coversLocalhost === false) return { name, level: 'warn', detail: `证书不包含 localhost（有效期至 ${until}）`, notes, next: `重新生成：${CERT_COMMAND}`, fixCommand: renewCmd };
  if (r.expired) {
    const overdue = r.daysLeft !== undefined ? Math.abs(r.daysLeft) : '?';
    return { name, level: 'warn', detail: `证书已过期（${until}，已超期 ${overdue} 天）`, notes, next: `续期：${renewCmd}`, fixCommand: renewCmd };
  }
  if (r.notYetValid) return { name, level: 'warn', detail: `证书尚未生效（生效日 ${from}，请检查系统时间）`, notes };
  const soon = (r.daysLeft ?? 0) < 14;
  return {
    name,
    level: soon || opts.trustedCa === false ? 'warn' : 'ok',
    detail: `${r.dir}，有效期至 ${until}（剩余 ${r.daysLeft} 天）`,
    notes,
    next: soon ? `证书即将过期（剩余 ${r.daysLeft} 天），建议续期：${CERT_COMMAND}` : opts.trustedCa === false ? `重新信任：${CERT_COMMAND}` : undefined,
    fixCommand: soon ? renewCmd : opts.trustedCa === false ? CERT_COMMAND : undefined,
  };
}

export interface WordInfo {
  installed: boolean;
  version?: string;
  path: string;
}

export function detectWord(appPath = WORD_APP): WordInfo {
  if (!existsSync(appPath)) return { installed: false, path: appPath };
  let version: string | undefined;
  try {
    version = execFileSync('/usr/bin/plutil', ['-extract', 'CFBundleShortVersionString', 'raw', '-o', '-', join(appPath, 'Contents', 'Info.plist')], {
      encoding: 'utf8',
      timeout: 5000,
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
  } catch {
    /* version is optional */
  }
  return { installed: true, version, path: appPath };
}

export function checkWord(w: WordInfo, platform: string = process.platform): Check {
  if (platform !== 'darwin') return { name: 'Microsoft Word', level: 'info', detail: `非 macOS（${platform}），跳过 Word for Mac 检查` };
  if (!w.installed) return { name: 'Microsoft Word', level: 'warn', detail: `未在 ${w.path} 找到 Word`, next: '安装 Microsoft Word for Mac（Microsoft 365）后再侧载' };
  return { name: 'Microsoft Word', level: 'ok', detail: `已安装${w.version ? ` ${w.version}` : ''}（${w.path}）` };
}

export function checkWef(wefDir: string, manifestXml: string | undefined, platform: string = process.platform): Check {
  const name = 'Word wef 侧载目录';
  if (platform !== 'darwin' && !process.env.OFFICE_ADDIN_WEF_DIR) return { name, level: 'info', detail: '非 macOS，跳过' };
  const containerDocs = dirname(wefDir);
  if (!existsSync(wefDir)) {
    const canCreate = existsSync(containerDocs);
    return {
      name,
      level: 'info',
      detail: `${wefDir} 尚不存在${canCreate ? '（Word 沙盒目录已就绪，sideload:mac 会创建它）' : '（未找到 Word 沙盒目录：请先启动一次 Word）'}`,
      next: canCreate ? 'npm run sideload:mac' : undefined,
      fixCommand: canCreate ? 'npm run sideload:mac' : undefined,
    };
  }
  const others = listWefManifests(wefDir).filter((m) => m.file !== SIDELOAD_FILE_NAME);
  const notes = others.length ? [`目录中另有 ${others.length} 个加载项清单（不会被改动）：${others.map((m) => m.file).join(', ')}`] : [];
  if (!manifestXml) return { name, level: 'info', detail: `${wefDir} 存在`, notes };
  const s = sideloadStatus(manifestXml, wefDir);
  if (s.duplicates.length) notes.push(`同 <Id> 的其他清单：${s.duplicates.join(', ')}（可能导致 Word 中出现重复条目）`);
  switch (s.state) {
    case 'up-to-date':
      return { name, level: 'ok', detail: `已侧载 ${SIDELOAD_FILE_NAME}（与 manifest.xml 一致）`, notes };
    case 'outdated':
      return { name, level: 'warn', detail: `已侧载但与当前 manifest.xml 不一致`, notes, next: 'npm run sideload:mac（更新后重启 Word）', fixCommand: 'npm run sideload:mac' };
    case 'foreign':
      return { name, level: 'warn', detail: `${SIDELOAD_FILE_NAME} 属于另一个加载项（<Id> 不同），脚本不会覆盖`, notes };
    default:
      return { name, level: 'info', detail: `目录存在，尚未侧载本加载项`, notes, next: 'npm run sideload:mac', fixCommand: 'npm run sideload:mac' };
  }
}

export function checkManifestResult(m: ManifestCheck, projectDir: string): Check {
  const errors = m.issues.filter((i) => i.level === 'error');
  const warns = m.issues.filter((i) => i.level === 'warn');
  const icons = m.files.filter((f) => f.png).map((f) => `${relative(projectDir, f.path)} ${f.png!.width}x${f.png!.height}`);
  const srcUrls = [...new Set(m.info.sourceLocations.map((s) => s.url))];
  const allHttps = m.info.urls.length > 0 && m.info.urls.every((u) => u.startsWith('https://'));
  const notes = [
    ...m.issues.map((i) => `${i.level === 'error' ? '✗' : '!'} ${i.message}`),
    ...(srcUrls.length ? [`入口 <SourceLocation>（${m.info.sourceLocations.length} 处）：${srcUrls.join('，')}（${allHttps ? '全部 HTTPS 一致' : '存在非 HTTPS 地址'}）`] : []),
    ...(icons.length ? [`图标（${m.info.icons.length} 处）：${icons.join('，')}`] : []),
  ];
  return {
    name: 'manifest.xml',
    level: errors.length ? 'fail' : warns.length ? 'warn' : 'ok',
    detail: `Id ${m.info.id ?? '?'} · v${m.info.version ?? '?'} · 引用 ${m.files.length} 个本地资源${errors.length ? `，${errors.length} 个错误` : '，全部存在'}`,
    notes,
    next: errors.length ? '修复上面的错误后运行 npm run validate:manifest' : undefined,
    fixCommand: errors.length ? 'npm run validate:manifest' : undefined,
  };
}

/** Is something accepting TCP connections on localhost:port (IPv4 or IPv6)? */
export async function portInUse(port: number, hosts = ['127.0.0.1', '::1'], timeoutMs = 800): Promise<boolean> {
  const probe = (host: string) =>
    new Promise<boolean>((done) => {
      const s = net.connect({ host, port });
      const end = (v: boolean) => {
        s.destroy();
        done(v);
      };
      s.setTimeout(timeoutMs, () => end(false));
      s.once('connect', () => end(true));
      s.once('error', () => end(false));
    });
  for (const h of hosts) if (await probe(h)) return true;
  return false;
}

/** GET a URL (self-signed certs accepted: this only checks reachability), resolving to the status or an error. */
export function probeUrl(url: string, timeoutMs = 3000): Promise<{ status?: number; error?: string }> {
  return new Promise((done) => {
    const mod = url.startsWith('https:') ? https : http;
    const req = mod.get(url, { rejectUnauthorized: false, timeout: timeoutMs }, (res) => {
      res.resume();
      done({ status: res.statusCode });
    });
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.on('error', (e) => done({ error: (e as NodeJS.ErrnoException).code ?? e.message }));
  });
}

export async function checkDevServer(m: ManifestCheck, port = 3000): Promise<Check> {
  const name = `端口 ${port}（dev server）`;
  if (!(await portInUse(port))) {
    return {
      name,
      level: 'info',
      detail: '空闲：dev server 未运行',
      next: 'npm run word:start（或 npm run dev，有证书时自动 HTTPS）',
      fixCommand: 'npm run word:start',
    };
  }
  const urls = [...new Set(m.files.map((f) => f.url))];
  const results = await Promise.all(urls.map(async (u) => ({ u, r: await probeUrl(u) })));
  const bad = results.filter((x) => x.r.status !== 200);
  if (bad.length === results.length && results.length) {
    const httpOk = (await probeUrl(`http://localhost:${port}/index.html`)).status === 200;
    return {
      name,
      level: 'warn',
      detail: httpOk ? '占用中：dev server 以 HTTP 运行，Word 需要 HTTPS' : '占用中，但清单 URL 不可达（可能是其他程序）',
      next: httpOk ? `安装证书（${CERT_COMMAND}）后改用 npm run word:start 启动` : `释放端口：lsof -nP -iTCP:${port} -sTCP:LISTEN`,
      fixCommand: httpOk ? CERT_COMMAND : `lsof -nP -iTCP:${port} -sTCP:LISTEN`,
    };
  }
  return {
    name,
    level: bad.length ? 'warn' : 'ok',
    detail: bad.length ? `HTTPS 运行中，但 ${bad.length} 个清单 URL 非 200` : `HTTPS 运行中，清单引用的 ${results.length} 个 URL 均返回 200`,
    notes: bad.map((x) => `${x.u} → ${x.r.status ?? x.r.error}`),
  };
}

export async function checkProxyPort(port = 8787): Promise<Check> {
  const name = `端口 ${port}（本地代理）`;
  const used = await portInUse(port);
  if (!used) {
    return {
      name,
      level: 'info',
      detail: '空闲：需要时运行 PROXY_HTTPS=1 npm run proxy（或直接 npm run word:start）',
    };
  }
  const httpsRes = await probeUrl(`https://127.0.0.1:${port}/health`);
  if (httpsRes.status === 200) {
    return { name, level: 'ok', detail: `HTTPS 本地代理运行中（https://localhost:${port}/health 返回 200）` };
  }
  const httpsLocal = await probeUrl(`https://localhost:${port}/health`);
  if (httpsLocal.status === 200) {
    return { name, level: 'ok', detail: `HTTPS 本地代理运行中（https://localhost:${port}/health 返回 200）` };
  }
  const httpRes = await probeUrl(`http://127.0.0.1:${port}/health`);
  if (httpRes.status === 200) {
    return {
      name,
      level: 'warn',
      detail: `HTTP 代理运行中（Word HTTPS 页面会触发混合内容拦截）`,
      next: '改用 HTTPS 启动代理：PROXY_HTTPS=1 npm run proxy',
      fixCommand: 'PROXY_HTTPS=1 npm run proxy',
    };
  }
  return {
    name,
    level: 'warn',
    detail: `端口 ${port} 已被其他进程占用`,
    next: `查看占用进程：lsof -nP -iTCP:${port} -sTCP:LISTEN`,
    fixCommand: `lsof -nP -iTCP:${port} -sTCP:LISTEN`,
  };
}

/** Read-only: is the Office dev CA in a keychain? undefined if it cannot be determined. */
export function keychainHasDevCa(platform: string = process.platform): boolean | undefined {
  if (platform !== 'darwin') return undefined;
  try {
    // find-certificate only reads public certificates: no password / authorization prompt.
    execFileSync('/usr/bin/security', ['find-certificate', '-c', 'Developer CA for Microsoft Office Add-ins'], { timeout: 5000, stdio: 'ignore' });
    return true;
  } catch (e) {
    return (e as { status?: number }).status === 44 ? false : undefined;
  }
}

export interface DoctorOptions {
  projectDir: string;
  certsDir?: string;
  wefDir?: string;
  wordApp?: string;
  nodeVersion?: string;
  platform?: string;
  /** Skip the network/port probes (tests). */
  skipPorts?: boolean;
  /** Skip `security find-certificate` (tests). */
  skipKeychain?: boolean;
}

export async function runDoctor(o: DoctorOptions): Promise<Check[]> {
  const platform = o.platform ?? process.platform;
  const certs = inspectDevCerts(o.certsDir ?? devCertsDir());
  const manifestPath = join(o.projectDir, 'manifest.xml');
  const manifestXml = existsSync(manifestPath) ? readFileSync(manifestPath, 'utf8') : undefined;
  const manifest = checkManifest(o.projectDir);
  const trustedCa = o.skipKeychain || !certs.certExists ? undefined : keychainHasDevCa(platform);
  const checks: Check[] = [
    checkNode(o.nodeVersion ?? process.version),
    checkCerts(certs, { trustedCa }),
    checkWord(detectWord(o.wordApp), platform),
    checkWef(o.wefDir ?? resolveWefDir({ env: process.env }), manifestXml, platform),
    checkManifestResult(manifest, o.projectDir),
  ];
  if (!o.skipPorts) checks.push(await checkDevServer(manifest), await checkProxyPort());
  return checks;
}

const ICON: Record<Level, string> = { ok: '✓', warn: '!', fail: '✗', info: '·' };

export function formatReport(checks: Check[], certsReady: boolean): string {
  const lines = ['Office AI Addin · 环境体检（只读）', ''];
  for (const c of checks) {
    lines.push(`${ICON[c.level]} ${c.name}: ${c.detail}`);
    for (const n of c.notes ?? []) lines.push(`    ${n}`);
  }
  const next = checks.filter((c) => c.next && c.level !== 'ok').map((c) => c.next!);
  lines.push('', '下一步：');
  if (next.length) next.forEach((n, i) => lines.push(`  ${i + 1}. ${n}`));
  else lines.push('  环境就绪。');

  const fixCommands = [...new Set(checks.filter((c) => c.fixCommand && c.level !== 'ok').map((c) => c.fixCommand!))];
  if (fixCommands.length) {
    lines.push('', '一键可复制修复命令：');
    for (const cmd of fixCommands) lines.push(`  ${cmd}`);
  }

  lines.push(
    '',
    'Word for Mac 联调流程：',
    `  1) ${certsReady ? '（证书已就绪）' : `${CERT_COMMAND}   # 仅首次，需在系统弹窗中授权`}`,
    '  2) npm run word:start          # 一键：校验清单 → sideload:mac → HTTPS 前端 + HTTPS 代理',
    '     （也可分步：npm run dev + npm run sideload:mac + PROXY_HTTPS=1 npm run proxy）',
    '  3) 重启 Word → 开始 › 加载项 › 「AI 文档助手」',
    `  卸载：npm run unsideload:mac；清单 URL 均指向 ${DEV_ORIGIN}`,
  );
  return lines.join('\n');
}

async function main() {
  const projectDir = resolve(dirname(fileURLToPath(import.meta.url)), '..');
  const checks = await runDoctor({ projectDir });
  console.log(formatReport(checks, devCertsUsable(inspectDevCerts())));
  if (checks.some((c) => c.level === 'fail')) process.exitCode = 1;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) void main();
