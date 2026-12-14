/**
 * `npm run word:start`: one-command Word-for-Mac local HTTPS dev launcher.
 *
 * Ordered workflow (default HTTPS mode):
 *   1. Verify Office dev TLS certificates (fail fast with `npx office-addin-dev-certs install` —
 *      never silently downgrade to HTTP that Word desktop refuses to load).
 *   2. Offline-check manifest.xml (GUID, HTTPS consistency, SourceLocation & icon files).
 *   3. Sideload manifest into Word for Mac `wef` folder (`sideload:mac`, skipped with `--no-sideload`).
 *   4. Start Vite HTTPS dev server and `PROXY_HTTPS=1` local CORS proxy in parallel.
 *   5. Poll `https://localhost:3000` and `https://127.0.0.1:8787/health` until ready.
 *   6. Print concise Word-for-Mac opening instructions; handle SIGINT/SIGTERM gracefully.
 *
 * Flags:
 *   --dry-run            Preview execution plan without starting processes or touching `wef`.
 *   --no-sideload        Skip writing manifest to Word's `wef` folder.
 *   --http-only          Explicitly run plain HTTP (browser-mock only; skips Word sideload).
 *   --no-proxy           Skip starting the local CORS proxy.
 *   --certs-dir <dir>    Override certificate folder (default: ~/.office-addin-dev-certs).
 *   --wef-dir <dir>      Override Word `wef` folder.
 *   --manifest <file>    Override manifest file path (default: manifest.xml).
 *   --dev-port <port>    Vite port (default: 3000).
 *   --proxy-port <port>  Proxy port (default: 8787).
 *   --timeout <ms>       Readiness polling timeout in ms (default: 20000).
 *   -h, --help           Show usage.
 */
import { spawn, type ChildProcess } from 'node:child_process';
import http from 'node:http';
import https from 'node:https';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import {
  DEV_CERTS_DIR_ENV,
  devCertsDir,
  devCertsUsable,
  inspectDevCerts,
  type DevCertReport,
} from '../server/devCerts.ts';
import { CERT_COMMAND, keychainHasDevCa, portInUse } from './doctor.ts';
import { checkManifest, DEV_ORIGIN, type ManifestCheck } from './manifest.ts';
import { resolveWefDir, sideload, WEF_DIR_ENV } from './sideload-mac.ts';

export const EXIT_OK = 0;
export const EXIT_ARGS = 1;
export const EXIT_CERT_MISSING = 2;
export const EXIT_MANIFEST_INVALID = 3;
export const EXIT_SIDELOAD_FAILED = 4;
export const EXIT_PORT_BUSY = 5;
export const EXIT_START_FAILED = 6;

export interface WordLaunchArgs {
  dryRun: boolean;
  noSideload: boolean;
  httpOnly: boolean;
  noProxy: boolean;
  certsDir?: string;
  wefDir?: string;
  manifest: string;
  devPort: number;
  proxyPort: number;
  timeoutMs: number;
  help: boolean;
  unknown: string[];
}

function parsePort(raw: string | undefined, fallback: number): number {
  const n = Number(raw);
  return Number.isInteger(n) && n > 0 && n <= 65535 ? n : fallback;
}

function parsePositiveInt(raw: string | undefined, fallback: number): number {
  const n = Number(raw);
  return Number.isInteger(n) && n > 0 ? n : fallback;
}

export function parseWordLaunchArgs(argv: string[]): WordLaunchArgs {
  const out: WordLaunchArgs = {
    dryRun: false,
    noSideload: false,
    httpOnly: false,
    noProxy: false,
    manifest: 'manifest.xml',
    devPort: 3000,
    proxyPort: 8787,
    timeoutMs: 20_000,
    help: false,
    unknown: [],
  };

  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--dry-run') out.dryRun = true;
    else if (a === '--no-sideload') out.noSideload = true;
    else if (a === '--http-only') out.httpOnly = true;
    else if (a === '--no-proxy') out.noProxy = true;
    else if (a === '-h' || a === '--help') out.help = true;
    else if (a === '--certs-dir') out.certsDir = argv[++i];
    else if (a.startsWith('--certs-dir=')) out.certsDir = a.slice('--certs-dir='.length);
    else if (a === '--wef-dir') out.wefDir = argv[++i];
    else if (a.startsWith('--wef-dir=')) out.wefDir = a.slice('--wef-dir='.length);
    else if (a === '--manifest') out.manifest = argv[++i] ?? out.manifest;
    else if (a.startsWith('--manifest=')) out.manifest = a.slice('--manifest='.length) || out.manifest;
    else if (a === '--dev-port') out.devPort = parsePort(argv[++i], out.devPort);
    else if (a.startsWith('--dev-port=')) out.devPort = parsePort(a.slice('--dev-port='.length), out.devPort);
    else if (a === '--proxy-port') out.proxyPort = parsePort(argv[++i], out.proxyPort);
    else if (a.startsWith('--proxy-port=')) out.proxyPort = parsePort(a.slice('--proxy-port='.length), out.proxyPort);
    else if (a === '--timeout') out.timeoutMs = parsePositiveInt(argv[++i], out.timeoutMs);
    else if (a.startsWith('--timeout=')) out.timeoutMs = parsePositiveInt(a.slice('--timeout='.length), out.timeoutMs);
    else if (a === '--') continue;
    else out.unknown.push(a);
  }
  return out;
}

export interface LaunchPlanStep {
  id: string;
  label: string;
  status: 'run' | 'skip' | 'block';
  detail: string;
}

export interface LaunchPlan {
  mode: 'https' | 'http-only';
  projectDir: string;
  certsDir: string;
  certReport: DevCertReport;
  certsReady: boolean;
  certFixCommand?: string;
  manifestPath: string;
  manifestCheck: ManifestCheck;
  manifestOk: boolean;
  willSideload: boolean;
  wefDir: string;
  devUrl: string;
  devProbeUrl: string;
  proxyEnabled: boolean;
  proxyDisplayUrl: string;
  proxyHealthUrl: string;
  blockedReason?: string;
  blockedExitCode?: number;
  steps: LaunchPlanStep[];
}

export interface BuildPlanOptions {
  args: WordLaunchArgs;
  projectDir: string;
  env?: Record<string, string | undefined>;
  platform?: string;
  now?: Date;
}

export function buildLaunchPlan(opts: BuildPlanOptions): LaunchPlan {
  const { args, projectDir } = opts;
  const env = opts.env ?? process.env;
  const platform = opts.platform ?? process.platform;
  const mode: 'https' | 'http-only' = args.httpOnly ? 'http-only' : 'https';
  const certsDir = resolve(args.certsDir ?? devCertsDir(env));
  const certReport = inspectDevCerts(certsDir, opts.now);
  const certsReady = devCertsUsable(certReport);
  const manifestPath = resolve(projectDir, args.manifest);
  const expectedOrigin = args.devPort === 3000 ? DEV_ORIGIN : `https://localhost:${args.devPort}`;
  const manifestCheck = checkManifest(projectDir, args.manifest, expectedOrigin);
  const manifestErrors = manifestCheck.issues.filter((i) => i.level === 'error');
  const manifestOk = manifestErrors.length === 0;
  const wefDir = resolveWefDir({ wefDir: args.wefDir, env });
  const canSideload = platform === 'darwin' || Boolean(args.wefDir || env[WEF_DIR_ENV]);
  const willSideload = mode === 'https' && !args.noSideload && canSideload;

  const proto = mode === 'https' ? 'https' : 'http';
  const devUrl = `${proto}://localhost:${args.devPort}`;
  const devProbeUrl = `${devUrl}/index.html`;
  const proxyDisplayUrl = `${proto}://${mode === 'https' ? 'localhost' : '127.0.0.1'}:${args.proxyPort}`;
  const proxyHealthUrl = `${proto}://127.0.0.1:${args.proxyPort}/health`;

  let certFixCommand: string | undefined;
  let certBlockDetail = '';
  if (!certsReady) {
    if (!certReport.certExists || !certReport.keyExists) {
      const missing = [!certReport.certExists && 'localhost.crt', !certReport.keyExists && 'localhost.key']
        .filter(Boolean)
        .join('、');
      certBlockDetail = `${certsDir} 缺少 ${missing}，Word 桌面版无法加载 HTTP，已拒绝降级`;
      certFixCommand = CERT_COMMAND;
    } else if (certReport.error) {
      certBlockDetail = certReport.error;
      certFixCommand = `npx office-addin-dev-certs uninstall && ${CERT_COMMAND}`;
    } else if (certReport.expired) {
      const until = certReport.validTo?.toISOString().slice(0, 10) ?? '?';
      certBlockDetail = `开发证书已过期（${until}），Word 将拒绝加载`;
      certFixCommand = `npx office-addin-dev-certs uninstall && ${CERT_COMMAND}`;
    } else if (certReport.notYetValid) {
      certBlockDetail = '开发证书尚未生效，请检查本机系统时间';
      certFixCommand = CERT_COMMAND;
    } else if (certReport.coversLocalhost === false) {
      certBlockDetail = '开发证书 SAN 不包含 localhost';
      certFixCommand = `npx office-addin-dev-certs uninstall && ${CERT_COMMAND}`;
    }
  }

  let blockedReason: string | undefined;
  let blockedExitCode: number | undefined;
  if (mode === 'https' && !certsReady) {
    blockedReason = `${certBlockDetail}。请先手动执行：${certFixCommand ?? CERT_COMMAND}`;
    blockedExitCode = EXIT_CERT_MISSING;
  } else if (!manifestOk) {
    blockedReason = `manifest.xml 存在 ${manifestErrors.length} 个错误：${manifestErrors.map((e) => e.message).join('；')}`;
    blockedExitCode = EXIT_MANIFEST_INVALID;
  }

  const steps: LaunchPlanStep[] = [
    {
      id: 'certs',
      label: '检查 HTTPS 开发证书',
      status: mode === 'http-only' ? 'skip' : certsReady ? 'run' : 'block',
      detail:
        mode === 'http-only'
          ? '已指定 --http-only（仅浏览器模拟，Word 桌面版无法加载）'
          : certsReady
            ? `${certsDir} 有效（剩余 ${certReport.daysLeft ?? '?'} 天）`
            : `${certBlockDetail} → 请先运行：${certFixCommand ?? CERT_COMMAND}`,
    },
    {
      id: 'manifest',
      label: '校验 manifest.xml',
      status: manifestOk ? 'run' : 'block',
      detail: manifestOk
        ? `${args.manifest} 通过（Id ${manifestCheck.info.id}，${manifestCheck.files.length} 个本地资源完整）`
        : `${manifestErrors.length} 个错误：${manifestErrors.map((e) => e.message).join('；')}`,
    },
    {
      id: 'sideload',
      label: '写入 Word wef 侧载清单',
      status: willSideload ? 'run' : 'skip',
      detail: willSideload
        ? `执行 sideload:mac → ${wefDir}`
        : mode === 'http-only'
          ? 'HTTP 模式仅用于浏览器模拟，跳过 Word 侧载'
          : args.noSideload
            ? '已指定 --no-sideload，跳过'
            : `当前平台（${platform}）未指定 --wef-dir，跳过 macOS wef 侧载`,
    },
    {
      id: 'services',
      label: '并行启动前端与本地代理',
      status: 'run',
      detail: args.noProxy
        ? `仅启动 Vite (${devUrl})，已跳过本地代理 (--no-proxy)`
        : `Vite (${devUrl}) + 本地代理 (${mode === 'https' ? 'PROXY_HTTPS=1 → ' : ''}${proxyDisplayUrl})`,
    },
    {
      id: 'probe',
      label: '轮询探测服务就绪',
      status: 'run',
      detail: args.noProxy ? `探测 ${devProbeUrl}` : `探测 ${devProbeUrl} 与 ${proxyHealthUrl}`,
    },
  ];

  return {
    mode,
    projectDir,
    certsDir,
    certReport,
    certsReady,
    certFixCommand,
    manifestPath,
    manifestCheck,
    manifestOk,
    willSideload,
    wefDir,
    devUrl,
    devProbeUrl,
    proxyEnabled: !args.noProxy,
    proxyDisplayUrl,
    proxyHealthUrl,
    blockedReason,
    blockedExitCode,
    steps,
  };
}

const STEP_TAG: Record<LaunchPlanStep['status'], string> = {
  run: '[执行]',
  skip: '[跳过]',
  block: '[阻塞]',
};

export function formatLaunchPlan(plan: LaunchPlan, opts: { dryRun?: boolean } = {}): string {
  const lines = [
    `Office AI Addin · 一键联调${opts.dryRun ? '（--dry-run 预览，不启动进程、不改动 wef）' : ''}`,
    `模式：${plan.mode === 'https' ? 'HTTPS（Word 宿主实测）' : 'HTTP-Only（仅浏览器模拟，Word 无法加载）'}`,
    '',
    '执行计划：',
  ];
  plan.steps.forEach((s, i) => {
    lines.push(`  ${i + 1}. ${STEP_TAG[s.status]} ${s.label} — ${s.detail}`);
  });
  lines.push(
    '',
    '目标地址：',
    `  前端任务窗格：${plan.devUrl}`,
    `  本地代理：    ${plan.proxyEnabled ? `${plan.proxyDisplayUrl}（健康检查 ${plan.proxyHealthUrl}）` : '未启用 (--no-proxy)'}`,
  );
  if (plan.blockedReason) {
    lines.push('', `⚠ 正式运行将在此拦截（退出码 ${plan.blockedExitCode}）：${plan.blockedReason}`);
    if (plan.certFixCommand) {
      lines.push(`  修复命令：${plan.certFixCommand}`);
    }
  }
  return lines.join('\n');
}

export function formatWordOpenGuide(plan: LaunchPlan): string {
  if (plan.mode === 'http-only') {
    return [
      '',
      '============================================================',
      '✓ 浏览器模拟联调环境已就绪（HTTP-Only 模式）',
      `  前端地址：${plan.devUrl}`,
      ...(plan.proxyEnabled ? [`  本地代理：${plan.proxyDisplayUrl}（/health 已就绪）`] : []),
      '  提示：HTTP 仅用于浏览器模拟调试，Word 桌面版需要受信任 HTTPS。',
      '  按 Ctrl+C 优雅停止全部子进程。',
      '============================================================',
    ].join('\n');
  }
  return [
    '',
    '============================================================',
    '✓ Word 宿主 HTTPS 联调环境已就绪',
    `  任务窗格：${plan.devUrl}`,
    ...(plan.proxyEnabled ? [`  本地代理：${plan.proxyDisplayUrl}（健康检查 ${plan.proxyHealthUrl} ✓）`] : []),
    '',
    '在 Word for Mac 中打开加载项：',
    '  1. 完全退出并重新打开 Microsoft Word（Command+Q 后重启，确保读取最新 wef 清单）',
    '  2. 新建或打开任意文档',
    '  3. 点击顶部功能区「开始」→「加载项」（或「插入」→「加载项」→「我的加载项」）→ 选择「AI 文档助手」',
    '  4. 首次进入建议点击顶栏「宿主诊断」确认 HTTPS、WordApi 1.3~1.5 与本地代理连通状态',
    ...(plan.proxyEnabled ? [`  5. 使用「经本地代理」连接器时，请在连接器面板将代理地址设为 ${plan.proxyDisplayUrl}`] : []),
    '',
    '按 Ctrl+C 停止服务（自动优雅关闭 Vite 与代理进程）。',
    '============================================================',
  ].join('\n');
}

export interface ProbeResult {
  ok: boolean;
  status?: number;
  body?: string;
  error?: string;
}

/** Single HTTP(S) GET probe (accepts self-signed localhost certs for readiness polling). */
export function probeEndpoint(url: string, opts: { timeoutMs?: number; expectJsonOk?: boolean } = {}): Promise<ProbeResult> {
  const timeoutMs = opts.timeoutMs ?? 2000;
  return new Promise((done) => {
    const mod = url.startsWith('https:') ? https : http;
    const req = mod.get(url, { rejectUnauthorized: false, timeout: timeoutMs }, (res) => {
      const chunks: Buffer[] = [];
      res.on('data', (c: Buffer) => chunks.push(c));
      res.on('end', () => {
        const body = Buffer.concat(chunks).toString('utf8');
        const status = res.statusCode ?? 0;
        if (status < 200 || status >= 300) {
          done({ ok: false, status, body, error: `HTTP ${status}` });
          return;
        }
        if (opts.expectJsonOk) {
          try {
            const json = JSON.parse(body) as { ok?: boolean };
            if (!json?.ok) {
              done({ ok: false, status, body, error: 'health payload missing ok:true' });
              return;
            }
          } catch {
            done({ ok: false, status, body, error: 'invalid JSON health response' });
            return;
          }
        }
        done({ ok: true, status, body });
      });
    });
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.on('error', (e) => done({ ok: false, error: (e as NodeJS.ErrnoException).code ?? e.message }));
  });
}

export interface WaitEndpointOptions {
  timeoutMs?: number;
  intervalMs?: number;
  expectJsonOk?: boolean;
  probe?: (url: string) => Promise<ProbeResult>;
  shouldAbort?: () => string | undefined;
}

export async function waitForEndpoint(url: string, opts: WaitEndpointOptions = {}): Promise<{ ok: boolean; lastError?: string }> {
  const timeoutMs = opts.timeoutMs ?? 20_000;
  const intervalMs = opts.intervalMs ?? 250;
  const probe = opts.probe ?? ((u: string) => probeEndpoint(u, { expectJsonOk: opts.expectJsonOk }));
  const deadline = Date.now() + timeoutMs;
  let lastError: string | undefined;

  while (Date.now() < deadline) {
    const abortReason = opts.shouldAbort?.();
    if (abortReason) return { ok: false, lastError: abortReason };
    const r = await probe(url);
    if (r.ok) return { ok: true };
    lastError = r.error ?? (r.status ? `HTTP ${r.status}` : 'unreachable');
    const remain = deadline - Date.now();
    if (remain <= 0) break;
    await new Promise((r) => setTimeout(r, Math.min(intervalMs, remain)));
  }
  return { ok: false, lastError: lastError ?? 'timeout' };
}

/** Gracefully stop child processes (SIGTERM, then SIGKILL after graceMs) without leaving zombies. */
export async function stopChildren(children: ChildProcess[], graceMs = 3000): Promise<void> {
  const alive = children.filter((c) => c.pid !== undefined && c.exitCode === null && c.signalCode === null);
  if (!alive.length) return;

  await Promise.all(
    alive.map(
      (child) =>
        new Promise<void>((done) => {
          let settled = false;
          let killTimer: ReturnType<typeof setTimeout> | undefined;
          const finish = () => {
            if (settled) return;
            settled = true;
            clearTimeout(killTimer);
            child.off('exit', finish);
            child.off('close', finish);
            done();
          };
          child.once('exit', finish);
          child.once('close', finish);
          try {
            child.kill('SIGTERM');
          } catch {
            finish();
            return;
          }
          if (settled) return;
          killTimer = setTimeout(() => {
            if (!settled && child.exitCode === null && child.signalCode === null) {
              try {
                child.kill('SIGKILL');
              } catch {
                /* already exited */
              }
            }
            // Wait for exit/close so callers do not report cleanup before the
            // process has actually released its listening sockets.
          }, graceMs);
        }),
    ),
  );
}

export function usageText(): string {
  return [
    '用法: npm run word:start -- [选项]',
    '',
    '选项：',
    '  --dry-run            预览执行计划，不启动进程、不改动 wef 目录',
    '  --no-sideload        跳过写入 Word wef 侧载目录',
    '  --http-only          以纯 HTTP 启动（仅浏览器模拟调试，Word 无法加载）',
    '  --no-proxy           仅启动 Vite 前端，不启动本地 CORS 代理',
    '  --certs-dir <dir>    指定 HTTPS 开发证书目录（默认 ~/.office-addin-dev-certs）',
    '  --wef-dir <dir>      指定 Word wef 目录',
    '  --manifest <file>    指定清单文件（默认 manifest.xml）',
    '  --dev-port <port>    Vite 端口（默认 3000）',
    '  --proxy-port <port>  本地代理端口（默认 8787）',
    '  --timeout <ms>       服务就绪探测超时毫秒数（默认 20000）',
    '  -h, --help           显示帮助',
  ].join('\n');
}

function prefixStream(stream: NodeJS.ReadableStream | null, prefix: string, write: (line: string) => void) {
  if (!stream) return;
  let buf = '';
  stream.on('data', (chunk: Buffer | string) => {
    buf += chunk.toString();
    const lines = buf.split(/\r?\n/);
    buf = lines.pop() ?? '';
    for (const line of lines) {
      if (line.trim()) write(`${prefix} ${line}`);
    }
  });
  stream.on('end', () => {
    if (buf.trim()) write(`${prefix} ${buf}`);
  });
}

export async function runWordLaunch(
  argv: string[],
  opts: { projectDir?: string; env?: Record<string, string | undefined>; log?: (msg: string) => void; error?: (msg: string) => void } = {},
): Promise<number> {
  const log = opts.log ?? ((m: string) => console.log(m));
  const err = opts.error ?? ((m: string) => console.error(m));
  const env = opts.env ?? process.env;
  const projectDir = opts.projectDir ?? resolve(dirname(fileURLToPath(import.meta.url)), '..');

  const args = parseWordLaunchArgs(argv);
  if (args.help) {
    log(usageText());
    return EXIT_OK;
  }
  if (args.unknown.length) {
    err(`✗ 未知参数：${args.unknown.join(', ')}\n\n${usageText()}`);
    return EXIT_ARGS;
  }

  const plan = buildLaunchPlan({ args, projectDir, env });

  if (args.dryRun) {
    log(formatLaunchPlan(plan, { dryRun: true }));
    return EXIT_OK;
  }

  // Step 1: Certificate check (strict in HTTPS mode — NEVER downgrade silently to HTTP).
  if (plan.mode === 'https' && !plan.certsReady) {
    err(`✗ 无法以 HTTPS 启动：${plan.blockedReason}`);
    err(`  请先在终端手动安装受信任的开发证书：`);
    err(`    ${plan.certFixCommand ?? CERT_COMMAND}`);
    err(`  （若仅做浏览器 Mock 调试，可显式传 --http-only；Word 桌面版必须使用 HTTPS。）`);
    return EXIT_CERT_MISSING;
  }
  if (plan.mode === 'https') {
    log(`✓ 开发证书就绪（${plan.certsDir}，有效期剩余 ${plan.certReport.daysLeft ?? '?'} 天）`);
    const trustedCa = keychainHasDevCa(process.platform);
    if (trustedCa === false) {
      log(`! 警告：macOS 钥匙串未检测到「Developer CA for Microsoft Office Add-ins」，Word 可能拦截自签名证书。`);
      log(`  如遇空白页，请手动执行：${CERT_COMMAND}`);
    }
  } else {
    log('! HTTP-Only 模式：仅适用于浏览器模拟调试，Word 桌面版不会加载 HTTP 页面。');
  }

  // Step 2: Manifest validation.
  if (!plan.manifestOk) {
    err(`✗ ${plan.blockedReason}`);
    err('  修复后可运行 npm run validate:manifest 进行完整 XSD 校验。');
    return EXIT_MANIFEST_INVALID;
  }
  log(`✓ manifest.xml 校验通过（Id ${plan.manifestCheck.info.id}，${plan.manifestCheck.files.length} 个资源完整）`);

  // Step 3: Sideload manifest into Word for Mac `wef` folder.
  if (plan.willSideload) {
    const res = sideload({
      manifestPath: plan.manifestPath,
      wefDir: plan.wefDir,
      allowMissingContainer: Boolean(args.wefDir || env[WEF_DIR_ENV]),
    });
    if (!res.ok) {
      err(`✗ 侧载失败：${res.message}`);
      return EXIT_SIDELOAD_FAILED;
    }
    log(`✓ 侧载完成：${res.message}`);
    if (res.duplicates?.length) {
      log(`! 提示：wef 中另有同 <Id> 清单：${res.duplicates.join(', ')}，Word 可能显示重复条目。`);
    }
  } else {
    log(`· 已跳过侧载（${plan.steps.find((s) => s.id === 'sideload')?.detail ?? ''}）`);
  }

  // Step 4: Check port availability before spawning.
  if (await portInUse(args.devPort)) {
    err(`✗ 端口 ${args.devPort} 已被占用，无法启动 Vite。请先停止占用进程：lsof -nP -iTCP:${args.devPort} -sTCP:LISTEN`);
    return EXIT_PORT_BUSY;
  }
  if (plan.proxyEnabled && (await portInUse(args.proxyPort))) {
    err(`✗ 端口 ${args.proxyPort} 已被占用，无法启动本地代理。请先停止占用进程：lsof -nP -iTCP:${args.proxyPort} -sTCP:LISTEN`);
    return EXIT_PORT_BUSY;
  }

  // Step 5: Spawn Vite & local proxy in parallel.
  const children: ChildProcess[] = [];
  let earlyExitReason: string | undefined;
  let shuttingDown = false;

  const viteBin = join(projectDir, 'node_modules', 'vite', 'bin', 'vite.js');
  const viteEnv: NodeJS.ProcessEnv = {
    ...env,
    [DEV_CERTS_DIR_ENV]: plan.certsDir,
    ...(plan.mode === 'http-only' ? { OFFICE_ADDIN_HTTP_ONLY: '1' } : { OFFICE_ADDIN_HTTP_ONLY: '' }),
  };
  const viteProc = spawn(process.execPath, [viteBin, '--port', String(args.devPort), '--strictPort'], {
    cwd: projectDir,
    env: viteEnv,
    stdio: ['ignore', 'pipe', 'pipe'],
  });
  children.push(viteProc);
  viteProc.once('error', (e) => { earlyExitReason = `Vite 启动失败：${e.message}`; });
  prefixStream(viteProc.stdout, '[vite]', log);
  prefixStream(viteProc.stderr, '[vite]', err);
  viteProc.once('exit', (code, sig) => {
    if (!shuttingDown && !earlyExitReason) {
      earlyExitReason = `Vite 进程意外退出（code=${code ?? 'null'}, signal=${sig ?? 'none'}）`;
    }
  });

  let proxyProc: ChildProcess | undefined;
  if (plan.proxyEnabled) {
    const proxyScript = join(projectDir, 'server', 'proxy.ts');
    const proxyEnv: NodeJS.ProcessEnv = {
      ...env,
      PROXY_PORT: String(args.proxyPort),
      PROXY_HOST: env.PROXY_HOST || '127.0.0.1',
      PROXY_HTTPS: plan.mode === 'https' ? '1' : '0',
      [DEV_CERTS_DIR_ENV]: plan.certsDir,
    };
    proxyProc = spawn(process.execPath, [proxyScript], {
      cwd: projectDir,
      env: proxyEnv,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    children.push(proxyProc);
    proxyProc.once('error', (e) => { earlyExitReason = `本地代理启动失败：${e.message}`; });
    prefixStream(proxyProc.stdout, '[proxy]', log);
    prefixStream(proxyProc.stderr, '[proxy]', err);
    proxyProc.once('exit', (code, sig) => {
      if (!shuttingDown && !earlyExitReason) {
        earlyExitReason = `本地代理进程意外退出（code=${code ?? 'null'}, signal=${sig ?? 'none'}）`;
      }
    });
  }

  let shutdownPromise: Promise<void> | undefined;
  const shutdown = async (signal?: string) => {
    if (shutdownPromise) return shutdownPromise;
    shuttingDown = true;
    if (signal) log(`\n收到 ${signal}，正在优雅关闭子进程…`);
    shutdownPromise = stopChildren(children);
    await shutdownPromise;
  };

  const onSigInt = () => {
    void shutdown('SIGINT').then(() => process.exit(0));
  };
  const onSigTerm = () => {
    void shutdown('SIGTERM').then(() => process.exit(0));
  };
  process.once('SIGINT', onSigInt);
  process.once('SIGTERM', onSigTerm);

  const cleanupSignalListeners = () => {
    process.off('SIGINT', onSigInt);
    process.off('SIGTERM', onSigTerm);
  };

  // Step 6: Poll readiness for Vite & proxy in parallel.
  log(`· 正在等待服务就绪（超时 ${args.timeoutMs} ms）…`);
  const shouldAbort = () => (shuttingDown ? '收到停止信号' : earlyExitReason);
  const probes: Array<Promise<{ name: string; ok: boolean; lastError?: string }>> = [
    waitForEndpoint(plan.devProbeUrl, { timeoutMs: args.timeoutMs, shouldAbort }).then((r) => ({
      name: `Vite (${plan.devProbeUrl})`,
      ...r,
    })),
  ];
  if (plan.proxyEnabled) {
    probes.push(
      waitForEndpoint(plan.proxyHealthUrl, { timeoutMs: args.timeoutMs, expectJsonOk: true, shouldAbort }).then((r) => ({
        name: `本地代理 (${plan.proxyHealthUrl})`,
        ...r,
      })),
    );
  }
  const results = await Promise.all(probes);
  const failed = results.filter((r) => !r.ok);
  if (failed.length || earlyExitReason) {
    if (earlyExitReason) err(`✗ ${earlyExitReason}`);
    for (const f of failed) err(`✗ ${f.name} 未就绪：${f.lastError ?? 'unknown error'}`);
    cleanupSignalListeners();
    await shutdown();
    return EXIT_START_FAILED;
  }

  log(formatWordOpenGuide(plan));

  // Keep running until a child crashes or user stops with Ctrl+C / SIGTERM.
  await new Promise<void>((done) => {
    const onUnexpectedExit = (name: string) => (code: number | null, sig: NodeJS.Signals | null) => {
      if (shuttingDown) {
        done();
        return;
      }
      err(`\n✗ ${name} 已退出（code=${code ?? 'null'}, signal=${sig ?? 'none'}），正在停止其余子进程…`);
      void shutdown().then(() => {
        process.exitCode = EXIT_START_FAILED;
        done();
      });
    };
    viteProc.once('exit', onUnexpectedExit('Vite'));
    proxyProc?.once('exit', onUnexpectedExit('本地代理'));
  });

  cleanupSignalListeners();
  return typeof process.exitCode === 'number' ? process.exitCode : EXIT_OK;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  runWordLaunch(process.argv.slice(2)).then((code) => {
    if (code !== EXIT_OK) process.exit(code);
  });
}
