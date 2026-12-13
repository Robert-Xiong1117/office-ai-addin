import { execFileSync, spawn } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import http from 'node:http';
import https from 'node:https';
import net, { type AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import React from 'react';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { checkCerts, checkManifestResult, formatReport, parseCertificateValidity } from '../scripts/doctor.ts';
import { checkManifest, parseManifest } from '../scripts/manifest.ts';
import {
  buildLaunchPlan,
  EXIT_CERT_MISSING,
  EXIT_OK,
  formatLaunchPlan,
  parseWordLaunchArgs,
  runWordLaunch,
  waitForEndpoint,
} from '../scripts/word-launch.ts';
import { devCertsUsable, inspectDevCerts } from '../server/devCerts.ts';
import { ERROR_HEADER, startProxy, TARGET_HEADER, type RunningProxy } from '../server/proxy.ts';
import { ConversationStore } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import type { OfficeDocumentAdapter } from '../src/office/types';
import { WordDocumentAdapter } from '../src/office/word';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import type { FetchLike } from '../src/providers/types';
import { App } from '../src/ui/App';
import {
  buildDiagnosticsSnapshot,
  diagnoseProxyConnectivity,
  formatDiagnosticsReport,
  HostDiagnostics,
  isMixedContent,
  sanitizeUrlForDiagnostics,
} from '../src/ui/components/HostDiagnostics';
import { openAIStream } from './helpers';

const ROOT = resolve(__dirname, '..');
const SECRET_API_KEY = 'sk-e2e-SUPERSECRET-DO-NOT-LEAK-987654';
const SECRET_DOC_TEXT = '绝密商业合同正文-ABSOLUTE-SECRET-BODY-2026';

/** Generate a temporary self-signed TLS key/cert pair for localhost/127.0.0.1 in a temp dir. */
function generateTempSelfSignedCert(dir: string, days = 30): { keyPath: string; certPath: string; key: Buffer; cert: Buffer } {
  const keyPath = join(dir, 'localhost.key');
  const certPath = join(dir, 'localhost.crt');
  const extPath = join(dir, 'san.cnf');
  writeFileSync(
    extPath,
    [
      '[req]',
      'distinguished_name = dn',
      'x509_extensions = v3_req',
      'prompt = no',
      '[dn]',
      'CN = localhost',
      '[v3_req]',
      'subjectAltName = DNS:localhost,IP:127.0.0.1',
    ].join('\n'),
  );
  execFileSync(
    'openssl',
    [
      'req',
      '-x509',
      '-newkey',
      'rsa:2048',
      '-nodes',
      '-sha256',
      '-days',
      String(days),
      '-keyout',
      keyPath,
      '-out',
      certPath,
      '-config',
      extPath,
    ],
    { stdio: 'ignore' },
  );
  return { keyPath, certPath, key: readFileSync(keyPath), cert: readFileSync(certPath) };
}

interface HttpsResponse {
  status: number;
  headers: http.IncomingHttpHeaders;
  body: string;
  chunks: string[];
}

function httpsRequest(
  url: string,
  opts: {
    method?: string;
    headers?: Record<string, string>;
    body?: string;
    ca: Buffer;
  },
): Promise<HttpsResponse> {
  return new Promise((resolveReq, rejectReq) => {
    const u = new URL(url);
    const req = https.request(
      {
        hostname: u.hostname,
        port: u.port,
        path: `${u.pathname}${u.search}`,
        method: opts.method ?? 'GET',
        headers: opts.headers,
        ca: opts.ca,
        rejectUnauthorized: true,
      },
      (res) => {
        const chunks: string[] = [];
        res.setEncoding('utf8');
        res.on('data', (chunk: string) => chunks.push(chunk));
        res.on('end', () => {
          resolveReq({
            status: res.statusCode ?? 0,
            headers: res.headers,
            body: chunks.join(''),
            chunks,
          });
        });
      },
    );
    req.on('error', rejectReq);
    if (opts.body) req.write(opts.body);
    req.end();
  });
}

let sharedTmp: string;
let tempCertDir: string;
let tempTls: { keyPath: string; certPath: string; key: Buffer; cert: Buffer };

beforeAll(() => {
  sharedTmp = mkdtempSync(join(tmpdir(), 'office-ai-https-e2e-'));
  tempCertDir = join(sharedTmp, 'certs');
  mkdirSync(tempCertDir, { recursive: true });
  tempTls = generateTempSelfSignedCert(tempCertDir, 30);
});

afterAll(() => {
  if (sharedTmp) rmSync(sharedTmp, { recursive: true, force: true });
});

afterEach(() => {
  cleanup();
});

describe('HTTPS proxy E2E (temporary self-signed cert)', () => {
  const cleanups: Array<() => Promise<void>> = [];

  afterEach(async () => {
    while (cleanups.length) await cleanups.pop()!();
  });

  async function startHttpsStack() {
    const upstreamRequests: Array<{ method?: string; url?: string; headers: http.IncomingHttpHeaders; body: string }> = [];
    const upstreamServer = http.createServer(async (req, res) => {
      let body = '';
      for await (const c of req) body += c;
      upstreamRequests.push({ method: req.method, url: req.url, headers: req.headers, body });
      if (req.url?.startsWith('/v1/chat/completions')) {
        res.writeHead(200, {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Set-Cookie': 'upstream-session=should-be-stripped',
        });
        const frames = openAIStream(['HTTPS', '端到端', '流式转发']);
        for (const line of frames.split('\n\n').filter(Boolean)) {
          res.write(`${line}\n\n`);
          await new Promise((r) => setTimeout(r, 15));
        }
        res.end();
        return;
      }
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ ok: true }));
    });
    await new Promise<void>((r) => upstreamServer.listen(0, '127.0.0.1', r));
    const upstreamPort = (upstreamServer.address() as AddressInfo).port;
    const upstreamUrl = `http://127.0.0.1:${upstreamPort}`;

    const logs: string[] = [];
    const proxy: RunningProxy = await startProxy({
      host: '127.0.0.1',
      port: 0,
      tls: { key: tempTls.key, cert: tempTls.cert },
      allowedOrigins: ['https://localhost:3000'],
      logger: (line) => logs.push(line),
    });

    cleanups.push(
      proxy.close,
      () =>
        new Promise<void>((r) => {
          upstreamServer.closeAllConnections();
          upstreamServer.close(() => r());
        }),
    );

    return { proxy, upstreamUrl, upstreamRequests, logs };
  }

  it('serves /health, CORS PNA preflight, and real SSE streaming over HTTPS without leaking secrets', async () => {
    const { proxy, upstreamUrl, upstreamRequests, logs } = await startHttpsStack();
    expect(proxy.url.startsWith('https://127.0.0.1:')).toBe(true);

    // 1. Real TLS /health verification (rejectUnauthorized: true against temp CA cert)
    const health = await httpsRequest(`${proxy.url}/health`, {
      ca: tempTls.cert,
      headers: { Origin: 'https://localhost:3000' },
    });
    expect(health.status).toBe(200);
    expect(JSON.parse(health.body)).toMatchObject({ ok: true, name: 'office-ai-proxy' });
    expect(health.headers['access-control-allow-origin']).toBe('https://localhost:3000');

    // 2. OPTIONS preflight with Private Network Access
    const preflight = await httpsRequest(`${proxy.url}/proxy`, {
      method: 'OPTIONS',
      ca: tempTls.cert,
      headers: {
        Origin: 'https://localhost:3000',
        'Access-Control-Request-Headers': 'authorization, content-type, x-target-url',
        'Access-Control-Request-Private-Network': 'true',
      },
    });
    expect(preflight.status).toBe(204);
    expect(preflight.headers['access-control-allow-private-network']).toBe('true');

    // 3. SSE streaming over HTTPS proxy
    const sseRes = await httpsRequest(`${proxy.url}/proxy`, {
      method: 'POST',
      ca: tempTls.cert,
      headers: {
        Origin: 'https://localhost:3000',
        'Content-Type': 'application/json',
        Authorization: `Bearer ${SECRET_API_KEY}`,
        [TARGET_HEADER]: `${upstreamUrl}/v1/chat/completions?api_key=${SECRET_API_KEY}`,
      },
      body: JSON.stringify({ model: 'gpt-4o-mini', stream: true, messages: [{ role: 'user', content: 'hi' }] }),
    });
    expect(sseRes.status).toBe(200);
    expect(sseRes.headers['content-type']).toContain('text/event-stream');
    expect(sseRes.headers['set-cookie']).toBeUndefined();
    expect(sseRes.chunks.length).toBeGreaterThanOrEqual(2);
    expect(sseRes.body).toContain('HTTPS');
    expect(sseRes.body).toContain('端到端');
    expect(sseRes.body).toContain('流式转发');
    expect(sseRes.body).toContain('[DONE]');

    // Upstream received the authorization header; proxy logs never leaked the API key or query string
    expect(upstreamRequests[0].headers.authorization).toBe(`Bearer ${SECRET_API_KEY}`);
    const joinedLogs = logs.join('\n');
    expect(joinedLogs).not.toContain(SECRET_API_KEY);
    expect(joinedLogs).toContain('/v1/chat/completions?…');
  });

  it('enforces origin, protocol, metadata SSRF, and self-loop security rules over HTTPS', async () => {
    const { proxy } = await startHttpsStack();

    // Disallowed browser origin → 403
    const badOrigin = await httpsRequest(`${proxy.url}/health`, {
      ca: tempTls.cert,
      headers: { Origin: 'https://evil.example' },
    });
    expect(badOrigin.status).toBe(403);
    expect(badOrigin.headers[ERROR_HEADER]).toBe('origin_not_allowed');

    // Non-http(s) protocol → 400
    const badProto = await httpsRequest(`${proxy.url}/proxy`, {
      method: 'GET',
      ca: tempTls.cert,
      headers: { Origin: 'https://localhost:3000', [TARGET_HEADER]: 'file:///etc/passwd' },
    });
    expect(badProto.status).toBe(400);
    expect(badProto.headers[ERROR_HEADER]).toBe('invalid_target');

    // Cloud metadata IP → 403
    const metadata = await httpsRequest(`${proxy.url}/proxy`, {
      method: 'GET',
      ca: tempTls.cert,
      headers: { Origin: 'https://localhost:3000', [TARGET_HEADER]: 'http://169.254.169.254/latest/meta-data/' },
    });
    expect(metadata.status).toBe(403);
    expect(metadata.headers[ERROR_HEADER]).toBe('host_not_allowed');

    // Self-loop targeting the HTTPS proxy itself → 400
    const loop = await httpsRequest(`${proxy.url}/proxy`, {
      method: 'GET',
      ca: tempTls.cert,
      headers: { Origin: 'https://localhost:3000', [TARGET_HEADER]: `${proxy.url}/health` },
    });
    expect(loop.status).toBe(400);
    expect(loop.headers[ERROR_HEADER]).toBe('invalid_target');
  });
});

describe('word-launch CLI & doctor enhancements', () => {
  it('parses word-launch CLI arguments accurately', () => {
    const parsed = parseWordLaunchArgs([
      '--dry-run',
      '--no-sideload',
      '--http-only',
      '--no-proxy',
      '--certs-dir',
      '/tmp/c',
      '--wef-dir=/tmp/w',
      '--manifest=custom.xml',
      '--dev-port',
      '3443',
      '--proxy-port=8888',
      '--timeout=5000',
    ]);
    expect(parsed).toMatchObject({
      dryRun: true,
      noSideload: true,
      httpOnly: true,
      noProxy: true,
      certsDir: '/tmp/c',
      wefDir: '/tmp/w',
      manifest: 'custom.xml',
      devPort: 3443,
      proxyPort: 8888,
      timeoutMs: 5000,
      help: false,
      unknown: [],
    });
    expect(parseWordLaunchArgs(['--bogus']).unknown).toEqual(['--bogus']);
  });

  it('fails fast with EXIT_CERT_MISSING when certs are absent and never downgrades silently to HTTP', async () => {
    const emptyCerts = mkdtempSync(join(sharedTmp, 'no-certs-'));
    const stdout: string[] = [];
    const stderr: string[] = [];
    const code = await runWordLaunch(['--certs-dir', emptyCerts, '--no-sideload'], {
      projectDir: ROOT,
      log: (m) => stdout.push(m),
      error: (m) => stderr.push(m),
    });
    expect(code).toBe(EXIT_CERT_MISSING);
    const errText = stderr.join('\n');
    expect(errText).toContain('npx office-addin-dev-certs install');
    expect(errText).toContain('拒绝降级');

    // Also verify real subprocess exit code
    let procStatus = 0;
    let procStderr = '';
    try {
      execFileSync(process.execPath, [join(ROOT, 'scripts/word-launch.ts'), '--certs-dir', emptyCerts, '--no-sideload'], {
        encoding: 'utf8',
        stdio: ['ignore', 'pipe', 'pipe'],
      });
    } catch (e) {
      const err = e as { status?: number; stderr?: string };
      procStatus = err.status ?? 0;
      procStderr = err.stderr ?? '';
    }
    expect(procStatus).toBe(EXIT_CERT_MISSING);
    expect(procStderr).toContain('npx office-addin-dev-certs install');
  });

  it('previews execution plan on --dry-run without modifying wef or launching processes', async () => {
    const tempWef = join(sharedTmp, 'dry-run-wef');
    const stdout: string[] = [];
    const code = await runWordLaunch(['--dry-run', '--certs-dir', tempCertDir, '--wef-dir', tempWef], {
      projectDir: ROOT,
      log: (m) => stdout.push(m),
      error: () => {},
    });
    expect(code).toBe(EXIT_OK);
    const output = stdout.join('\n');
    expect(output).toContain('--dry-run 预览');
    expect(output).toContain('https://localhost:3000');
    expect(output).toContain('https://127.0.0.1:8787/health');
    expect(output).toContain('PROXY_HTTPS=1');
    expect(existsSync(tempWef)).toBe(false);

    // Expired cert plan should mark blocker cleanly
    const expiredPlan = buildLaunchPlan({
      args: parseWordLaunchArgs(['--dry-run', '--certs-dir', tempCertDir]),
      projectDir: ROOT,
      now: new Date(Date.now() + 90 * 86_400_000),
    });
    expect(expiredPlan.certsReady).toBe(false);
    expect(expiredPlan.blockedExitCode).toBe(EXIT_CERT_MISSING);
    expect(formatLaunchPlan(expiredPlan, { dryRun: true })).toContain('已过期');
  });

  it('polls endpoints with waitForEndpoint until ready or aborted', async () => {
    let attempts = 0;
    const okRes = await waitForEndpoint('https://127.0.0.1:8787/health', {
      intervalMs: 10,
      timeoutMs: 1000,
      probe: async () => {
        attempts += 1;
        return attempts >= 3 ? { ok: true, status: 200 } : { ok: false, error: 'ECONNREFUSED' };
      },
    });
    expect(okRes.ok).toBe(true);
    expect(attempts).toBe(3);

    const aborted = await waitForEndpoint('https://127.0.0.1:8787/health', {
      intervalMs: 10,
      timeoutMs: 1000,
      shouldAbort: () => 'child exited early',
      probe: async () => ({ ok: false }),
    });
    expect(aborted).toEqual({ ok: false, lastError: 'child exited early' });
  });

  it('launches Vite HTTPS + PROXY_HTTPS=1 via word-launch, verifies readiness, and shuts down cleanly on SIGTERM', async () => {
    const getFreePort = () =>
      new Promise<number>((resolvePort, rejectPort) => {
        const s = net.createServer();
        s.once('error', rejectPort);
        s.listen(0, '127.0.0.1', () => {
          const port = (s.address() as AddressInfo).port;
          s.close(() => resolvePort(port));
        });
      });

    const devPort = await getFreePort();
    const proxyPort = await getFreePort();
    const tempWef = join(sharedTmp, 'live-launch-wef');
    mkdirSync(tempWef, { recursive: true });

    // Create a temp manifest pointing at the ephemeral HTTPS devPort so manifest check passes
    const tempManifest = join(sharedTmp, 'launch-manifest.xml');
    writeFileSync(
      tempManifest,
      readFileSync(join(ROOT, 'manifest.xml'), 'utf8').replaceAll('https://localhost:3000', `https://localhost:${devPort}`),
    );

    const child = spawn(
      process.execPath,
      [
        join(ROOT, 'scripts/word-launch.ts'),
        '--certs-dir',
        tempCertDir,
        '--wef-dir',
        tempWef,
        '--manifest',
        tempManifest,
        '--dev-port',
        String(devPort),
        '--proxy-port',
        String(proxyPort),
        '--timeout',
        '15000',
      ],
      { cwd: ROOT, stdio: ['ignore', 'pipe', 'pipe'] },
    );

    let out = '';
    let errOut = '';
    child.stdout?.on('data', (c: Buffer) => {
      out += c.toString();
    });
    child.stderr?.on('data', (c: Buffer) => {
      errOut += c.toString();
    });

    try {
      await waitFor(
        () => {
          if (child.exitCode !== null) {
            throw new Error(`word-launch exited prematurely (${child.exitCode}): ${errOut}\n${out}`);
          }
          expect(out).toContain('Word 宿主 HTTPS 联调环境已就绪');
        },
        { timeout: 15000, interval: 100 },
      );

      // Verify manifest was sideloaded into temp wef dir
      expect(existsSync(join(tempWef, 'office-ai-addin.manifest.xml'))).toBe(true);

      // Verify real HTTPS endpoints respond with our temp CA cert
      const devRes = await httpsRequest(`https://localhost:${devPort}/index.html`, { ca: tempTls.cert });
      expect(devRes.status).toBe(200);
      expect(devRes.body).toContain('<div id="root">');

      const healthRes = await httpsRequest(`https://127.0.0.1:${proxyPort}/health`, { ca: tempTls.cert });
      expect(healthRes.status).toBe(200);
      expect(JSON.parse(healthRes.body)).toMatchObject({ ok: true, name: 'office-ai-proxy' });
    } finally {
      if (child.exitCode === null) {
        child.kill('SIGTERM');
      }
      await new Promise<void>((done) => {
        if (child.exitCode !== null) return done();
        const t = setTimeout(() => {
          try {
            child.kill('SIGKILL');
          } catch {
            /* ignore */
          }
          done();
        }, 5000);
        child.once('exit', () => {
          clearTimeout(t);
          done();
        });
      });
    }

    // Both ports should be released after graceful shutdown
    await waitFor(
      async () => {
        const probeClosed = async (p: number) =>
          new Promise<boolean>((r) => {
            const s = net.connect({ host: '127.0.0.1', port: p });
            s.once('connect', () => {
              s.destroy();
              r(false);
            });
            s.once('error', () => {
              s.destroy();
              r(true);
            });
          });
        expect(await probeClosed(proxyPort)).toBe(true);
      },
      { timeout: 3000, interval: 100 },
    );
  }, 20000);

  it('parses X.509 certificate validity window & remaining days and checks manifest HTTPS consistency', () => {
    const certInfo = parseCertificateValidity(tempTls.cert);
    expect(certInfo.coversLocalhost).toBe(true);
    expect(certInfo.expired).toBe(false);
    expect(certInfo.notYetValid).toBe(false);
    expect(certInfo.daysLeft).toBeGreaterThanOrEqual(28);
    expect(certInfo.daysLeft).toBeLessThanOrEqual(30);
    expect(certInfo.validTo.getTime()).toBeGreaterThan(certInfo.validFrom.getTime());

    const inspected = inspectDevCerts(tempCertDir);
    expect(devCertsUsable(inspected)).toBe(true);
    const certCheck = checkCerts(inspected, { trustedCa: true });
    expect(certCheck.level).toBe('ok');
    expect(certCheck.detail).toContain(`剩余 ${inspected.daysLeft} 天`);
    expect(certCheck.notes?.some((n) => n.includes('有效期窗口'))).toBe(true);

    // Expiring soon (< 14 days) triggers warn + copyable repair command
    const nearExpiry = inspectDevCerts(tempCertDir, new Date(certInfo.validTo.getTime() - 5 * 86_400_000));
    const warnCheck = checkCerts(nearExpiry, { trustedCa: true });
    expect(warnCheck.level).toBe('warn');
    expect(warnCheck.fixCommand).toContain('npx office-addin-dev-certs install');
    const reportText = formatReport([warnCheck], false);
    expect(reportText).toContain('一键可复制修复命令');
    expect(reportText).toContain('npx office-addin-dev-certs install');

    // Manifest SourceLocation (both DefaultValue & resid) and IconUrl HTTPS consistency
    const realManifest = checkManifest(ROOT);
    expect(realManifest.issues).toEqual([]);
    expect(realManifest.info.sourceLocations.length).toBeGreaterThanOrEqual(2);
    const manifestCheck = checkManifestResult(realManifest, ROOT);
    expect(manifestCheck.notes?.some((n) => n.includes('<SourceLocation>') && n.includes('全部 HTTPS 一致'))).toBe(true);

    // Broken manifest: unresolved resid + mixed HTTP/HTTPS + missing icon
    const badProject = mkdtempSync(join(sharedTmp, 'bad-manifest-'));
    mkdirSync(join(badProject, 'public/assets'), { recursive: true });
    cpSync(join(ROOT, 'public/assets/icon-32.png'), join(badProject, 'public/assets/icon-32.png'));
    writeFileSync(
      join(badProject, 'manifest.xml'),
      [
        '<OfficeApp>',
        '  <Id>1a108865-e878-4fee-85c5-53ac9848121a</Id>',
        '  <Version>1.0.0.0</Version>',
        '  <IconUrl DefaultValue="https://localhost:3000/assets/icon-32.png"/>',
        '  <HighResolutionIconUrl DefaultValue="http://localhost:3000/assets/icon-64.png"/>',
        '  <SourceLocation DefaultValue="http://localhost:3000/index.html"/>',
        '  <SourceLocation resid="Missing.Url"/>',
        '</OfficeApp>',
      ].join('\n'),
    );
    const parsedBad = parseManifest(readFileSync(join(badProject, 'manifest.xml'), 'utf8'));
    expect(parsedBad.unresolvedSourceResids).toEqual(['Missing.Url']);
    const badCheck = checkManifest(badProject);
    const badMsgs = badCheck.issues.map((i) => i.message).join('\n');
    expect(badMsgs).toContain('Missing.Url');
    expect(badMsgs).toContain('混用协议');
    expect(badMsgs).toContain('Office 要求 HTTPS');
  });
});

describe('HostDiagnostics UI, Mixed Content detection & sanitized copy', () => {
  function makeStore(proxyUrl: string) {
    const store = new ProviderConfigStore(new MemoryStorage());
    store.setProxyUrl(proxyUrl);
    store.upsert({
      name: 'Secret Provider',
      kind: 'openai-compatible',
      baseUrl: 'https://api.example.com/v1',
      apiKey: SECRET_API_KEY,
      model: 'gpt-4o',
      connectionMode: 'proxy',
    });
    return store;
  }

  it('renders Word host info, WordApi 1.3/1.4/1.5 matrix, HTTPS status, and healthy proxy check', async () => {
    const store = makeStore('https://localhost:8787');
    const wordAdapter = new WordDocumentAdapter({
      run: async () => undefined as never,
      isSetSupported: (_name, ver) => ver === '1.3' || ver === '1.4',
    });
    const fetchImpl: FetchLike = async () =>
      new Response(JSON.stringify({ ok: true, name: 'office-ai-proxy', version: '1.0.0' }), {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
      });

    render(
      React.createElement(HostDiagnostics, {
        hostInfo: { host: 'word', platform: 'Mac' },
        adapter: wordAdapter,
        settings: store.getSettings(),
        fetchImpl,
        pageLocation: { protocol: 'https:', origin: 'https://localhost:3000' },
        isSetSupported: (_name, ver) => ver === '1.3' || ver === '1.4',
      }),
    );

    expect(screen.getByTestId('diag-protocol').textContent).toContain('HTTPS ✓');
    expect(screen.queryByTestId('diag-http-warning')).toBeNull();
    const matrixText = screen.getByTestId('wordapi-matrix').textContent ?? '';
    expect(matrixText).toContain('WordApi 1.3');
    expect(matrixText).toContain('WordApi 1.4');
    expect(matrixText).toContain('WordApi 1.5');
    expect(matrixText).toContain('✓ 支持');
    expect(matrixText).toContain('✗ 不支持');

    fireEvent.click(screen.getByRole('button', { name: /检测本地代理连通性/ }));
    await waitFor(() => {
      expect(screen.getByTestId('diag-proxy-result').textContent).toContain('本地代理连通正常');
    });
  });

  it('warns on HTTP page protocol and detects Mixed Content (HTTPS page → HTTP proxy)', async () => {
    expect(isMixedContent('https:', 'http://127.0.0.1:8787')).toBe(true);
    expect(isMixedContent('https:', 'https://localhost:8787')).toBe(false);

    // 1. HTTPS page + HTTP proxy triggers proactive banner & Mixed Content diagnosis on fetch block
    const store = makeStore('http://127.0.0.1:8787');
    const adapter = new MockDocumentAdapter(SECRET_DOC_TEXT);
    const failingFetch: FetchLike = async () => {
      throw new TypeError('Failed to fetch');
    };

    render(
      React.createElement(HostDiagnostics, {
        hostInfo: { host: 'mock', reason: 'Office.js not loaded' },
        adapter,
        settings: store.getSettings(),
        fetchImpl: failingFetch,
        pageLocation: { protocol: 'https:', origin: 'https://localhost:3000' },
      }),
    );

    expect(screen.getByTestId('diag-mixed-content-warning').textContent).toContain('PROXY_HTTPS=1');
    fireEvent.click(screen.getByRole('button', { name: /检测本地代理连通性/ }));
    await waitFor(() => {
      const res = screen.getByTestId('diag-proxy-result').textContent ?? '';
      expect(res).toContain('混合内容');
      expect(res).toContain('https://localhost:8787');
    });

    // 2. HTTPS proxy with untrusted cert error gives explicit cert installation advice
    const tlsDiag = await diagnoseProxyConnectivity({
      pageProtocol: 'https:',
      proxyUrl: 'https://localhost:8787',
      fetchImpl: async () => {
        throw new Error('net::ERR_CERT_AUTHORITY_INVALID');
      },
    });
    expect(tlsDiag.ok).toBe(false);
    expect(tlsDiag.kind).toBe('cert-untrusted');
    expect(tlsDiag.suggestion).toContain('npx office-addin-dev-certs install');
  });

  it('strictly sanitizes copied diagnostics report — zero API keys, credentials, or document body text', async () => {
    const store = makeStore(`https://alice:hunter2@localhost:8787/base?api_key=${SECRET_API_KEY}`);
    const adapter: OfficeDocumentAdapter = new MockDocumentAdapter(SECRET_DOC_TEXT);

    expect(sanitizeUrlForDiagnostics(`https://alice:hunter2@localhost:8787?api_key=${SECRET_API_KEY}`)).toBe(
      'https://localhost:8787',
    );

    const writeText = vi.fn().mockResolvedValue(undefined);
    Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true });

    render(
      React.createElement(HostDiagnostics, {
        hostInfo: { host: 'mock', reason: `fallback Bearer ${SECRET_API_KEY}` },
        adapter,
        settings: store.getSettings(),
        pageLocation: { protocol: 'http:', origin: 'http://localhost:3000' },
      }),
    );

    expect(screen.getByTestId('diag-http-warning').textContent).toContain('未使用 HTTPS');

    fireEvent.click(screen.getByRole('button', { name: '复制诊断信息' }));
    await waitFor(() => expect(writeText).toHaveBeenCalledTimes(1));

    const copied = String(writeText.mock.calls[0][0]);
    expect(copied).toContain('宿主诊断报告（已脱敏）');
    expect(copied).toContain('WordApi 1.3');
    expect(copied).toContain('WordApi 1.4');
    expect(copied).toContain('WordApi 1.5');
    expect(copied).not.toContain(SECRET_API_KEY);
    expect(copied).not.toContain('hunter2');
    expect(copied).not.toContain('alice');
    expect(copied).not.toContain(SECRET_DOC_TEXT);
    expect(copied).not.toContain('Secret Provider');

    // Direct snapshot formatter verification
    const snap = buildDiagnosticsSnapshot({
      hostInfo: { host: 'mock' },
      adapter,
      settings: store.getSettings(),
      pageLocation: { protocol: 'http:', origin: 'http://localhost:3000' },
    });
    const text = formatDiagnosticsReport(snap);
    expect(text).not.toContain(SECRET_API_KEY);
    expect(text).not.toContain(SECRET_DOC_TEXT);
  });

  it('toggles HostDiagnostics panel cleanly from the App topbar', () => {
    const adapter = new MockDocumentAdapter('示例文本');
    const store = makeStore('http://127.0.0.1:8787');
    const conversations = new ConversationStore(new MemoryStorage());

    render(
      React.createElement(App, {
        adapter,
        hostInfo: { host: 'mock', reason: 'test' },
        store,
        conversations,
      }),
    );

    expect(screen.queryByTestId('host-diagnostics')).toBeNull();
    fireEvent.click(screen.getByRole('button', { name: '宿主诊断' }));
    expect(screen.getByTestId('host-diagnostics')).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '返回' }));
    expect(screen.queryByTestId('host-diagnostics')).toBeNull();
  });
});
