/**
 * Office AI local CORS proxy.
 *
 * A tiny, dependency-free Node server that lets the Office taskpane (a browser WebView bound
 * by CORS) talk to model vendors that do not send CORS headers. It is designed to run on the
 * user's own machine only:
 *
 *  - binds to loopback (127.0.0.1 / localhost / ::1) and refuses anything else;
 *  - forwards only to http:/https: targets passed in the `x-target-url` header;
 *  - only answers browser requests from allowed origins (the add-in dev server by default);
 *  - never logs headers, bodies or query strings (API keys never reach the log);
 *  - streams responses through untouched (SSE / chunked) and aborts the upstream request
 *    as soon as the client disconnects or cancels.
 *
 * Run:  npm run proxy            (http://127.0.0.1:8787)
 * Env:  PROXY_PORT, PROXY_HOST, PROXY_ALLOWED_ORIGINS (comma list or *), PROXY_ALLOWED_HOSTS,
 *       PROXY_HTTPS=1 (reuse ~/.office-addin-dev-certs for https://localhost:8787)
 *
 * This file only uses Node built-ins and erasable TypeScript syntax, so Node >= 22.18 runs it
 * directly (`node server/proxy.ts`).
 */
import { existsSync, readFileSync } from 'node:fs';
import http from 'node:http';
import type { IncomingHttpHeaders, IncomingMessage, Server, ServerResponse } from 'node:http';
import https from 'node:https';
import type { AddressInfo } from 'node:net';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { pathToFileURL } from 'node:url';

export const PROXY_VERSION = '1.0.0';
export const TARGET_HEADER = 'x-target-url';
export const ERROR_HEADER = 'x-proxy-error';
export const DEFAULT_PORT = 8787;
export const DEFAULT_ALLOWED_ORIGINS = [
  'https://localhost:3000',
  'http://localhost:3000',
  'https://127.0.0.1:3000',
  'http://127.0.0.1:3000',
];

export type ProxyErrorType =
  | 'invalid_target'
  | 'origin_not_allowed'
  | 'host_not_allowed'
  | 'body_too_large'
  | 'upstream_unreachable'
  | 'upstream_timeout'
  | 'not_found';

export interface ProxyOptions {
  /** Browser origins allowed to use the proxy. `['*']` allows any origin. */
  allowedOrigins?: string[];
  /** Optional allow-list of upstream hostnames (exact or `*.suffix`). Empty = any host. */
  allowedHosts?: string[];
  /** Upstream fetch (injected in tests). */
  fetchImpl?: typeof fetch;
  /** Log sink; receives one sanitized line per request. Defaults to console.log. Pass null to silence. */
  logger?: ((line: string) => void) | null;
  /** Abort if the upstream sends no response headers within this time. Streaming bodies are not limited. */
  upstreamTimeoutMs?: number;
  /** Maximum request body accepted from the client. */
  maxBodyBytes?: number;
}

const HOP_BY_HOP = new Set([
  'connection',
  'keep-alive',
  'proxy-authenticate',
  'proxy-authorization',
  'proxy-connection',
  'te',
  'trailer',
  'transfer-encoding',
  'upgrade',
]);

/** Request headers never forwarded upstream (browser/proxy specific or would leak local context). */
const STRIP_REQUEST = new Set([
  ...HOP_BY_HOP,
  'host',
  'origin',
  'referer',
  'cookie',
  'content-length',
  'accept-encoding',
  TARGET_HEADER,
]);

/** Response headers never copied back (body is re-encoded by us; CORS is ours to decide). */
const STRIP_RESPONSE = new Set([...HOP_BY_HOP, 'content-encoding', 'content-length', 'set-cookie']);

export function isLoopbackHost(host: string): boolean {
  const h = host.replace(/^\[|\]$/g, '').toLowerCase();
  return h === 'localhost' || h === '::1' || /^127\.\d+\.\d+\.\d+$/.test(h);
}

export type TargetCheck = { ok: true; url: URL } | { ok: false; reason: string };

/** Only absolute http(s) URLs without embedded credentials are accepted. */
export function validateTarget(raw: string | undefined, allowedHosts: string[] = []): TargetCheck {
  if (!raw) return { ok: false, reason: `missing ${TARGET_HEADER} header` };
  let url: URL;
  try {
    url = new URL(raw);
  } catch {
    return { ok: false, reason: 'target is not a valid absolute URL' };
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    return { ok: false, reason: `protocol ${url.protocol} is not allowed (http/https only)` };
  }
  if (url.username || url.password) return { ok: false, reason: 'credentials in target URL are not allowed' };
  if (allowedHosts.length) {
    const host = url.hostname.toLowerCase();
    const allowed = allowedHosts.some((p) => {
      const pat = p.trim().toLowerCase();
      return pat.startsWith('*.') ? host === pat.slice(2) || host.endsWith(pat.slice(1)) : host === pat;
    });
    if (!allowed) return { ok: false, reason: `host ${host} is not in PROXY_ALLOWED_HOSTS` };
  }
  return { ok: true, url };
}

/** Log-safe form of a URL: origin + path only (query strings may carry `?key=`). */
export function redactUrl(url: URL | string): string {
  try {
    const u = typeof url === 'string' ? new URL(url) : url;
    return `${u.origin}${u.pathname}${u.search ? '?…' : ''}`;
  } catch {
    return '[invalid-url]';
  }
}

export function filterRequestHeaders(headers: IncomingHttpHeaders): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [name, value] of Object.entries(headers)) {
    const key = name.toLowerCase();
    if (value === undefined || STRIP_REQUEST.has(key) || key.startsWith('sec-') || key.startsWith('access-control-')) continue;
    out[key] = Array.isArray(value) ? value.join(', ') : value;
  }
  return out;
}

function originAllowed(origin: string | undefined, allowed: string[]): boolean {
  // Non-browser clients (curl, scripts on this machine) send no Origin.
  if (!origin) return true;
  return allowed.includes('*') || allowed.includes(origin);
}

function setCors(res: ServerResponse, origin: string | undefined) {
  if (!origin) return;
  res.setHeader('Access-Control-Allow-Origin', origin);
  res.setHeader('Vary', 'Origin');
  res.setHeader('Access-Control-Expose-Headers', `${ERROR_HEADER}, content-type, x-request-id, request-id, retry-after`);
}

function sendError(res: ServerResponse, status: number, type: ProxyErrorType, message: string) {
  if (res.headersSent) {
    res.destroy();
    return;
  }
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader(ERROR_HEADER, type);
  res.end(JSON.stringify({ error: { type, message } }));
}

class BodyTooLargeError extends Error {}

async function readBody(req: IncomingMessage, limit: number): Promise<Buffer> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of req) {
    size += (chunk as Buffer).length;
    if (size > limit) throw new BodyTooLargeError();
    chunks.push(chunk as Buffer);
  }
  return Buffer.concat(chunks);
}

function describeFetchError(e: unknown): string {
  const err = e as { message?: string; cause?: { code?: string; message?: string } };
  const code = err?.cause?.code;
  const msg = err?.cause?.message || err?.message || String(e);
  return code ? `${code}: ${msg}` : msg;
}

export function createProxyHandler(options: ProxyOptions = {}) {
  const allowedOrigins = options.allowedOrigins?.length ? options.allowedOrigins : DEFAULT_ALLOWED_ORIGINS;
  const allowedHosts = options.allowedHosts ?? [];
  const fetchImpl = options.fetchImpl ?? globalThis.fetch;
  const log = options.logger === undefined ? (line: string) => console.log(line) : options.logger;
  const timeoutMs = options.upstreamTimeoutMs ?? 60_000;
  const maxBody = options.maxBodyBytes ?? 20 * 1024 * 1024;

  return async function handle(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const started = Date.now();
    const origin = typeof req.headers.origin === 'string' ? req.headers.origin : undefined;
    const method = (req.method ?? 'GET').toUpperCase();
    const path = new URL(req.url ?? '/', 'http://proxy.local').pathname;

    if (!originAllowed(origin, allowedOrigins)) {
      log?.(`[proxy] ${method} ${path} → 403 origin not allowed (${origin})`);
      sendError(res, 403, 'origin_not_allowed', `Origin ${origin} is not allowed. Set PROXY_ALLOWED_ORIGINS to permit it.`);
      return;
    }
    setCors(res, origin);

    if (method === 'OPTIONS') {
      res.statusCode = 204;
      res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PUT, PATCH, DELETE, OPTIONS');
      const reqHeaders = req.headers['access-control-request-headers'];
      res.setHeader('Access-Control-Allow-Headers', typeof reqHeaders === 'string' && reqHeaders ? reqHeaders : '*');
      res.setHeader('Access-Control-Max-Age', '600');
      // Chrome/Edge Private Network Access: https page → loopback server.
      if (req.headers['access-control-request-private-network'] === 'true') {
        res.setHeader('Access-Control-Allow-Private-Network', 'true');
      }
      res.end();
      return;
    }

    if (path === '/health' || path === '/') {
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.end(JSON.stringify({ ok: true, name: 'office-ai-proxy', version: PROXY_VERSION }));
      return;
    }

    if (path !== '/proxy') {
      sendError(res, 404, 'not_found', `Unknown route ${path}. Use /proxy or /health.`);
      return;
    }

    const rawTarget = req.headers[TARGET_HEADER];
    const check = validateTarget(Array.isArray(rawTarget) ? rawTarget[0] : rawTarget, allowedHosts);
    if (!check.ok) {
      log?.(`[proxy] ${method} → 400 ${check.reason}`);
      sendError(res, 400, check.reason.includes('PROXY_ALLOWED_HOSTS') ? 'host_not_allowed' : 'invalid_target', check.reason);
      return;
    }
    const target = check.url;
    // Refuse to proxy to ourselves (request loops).
    if (req.headers.host && target.host === req.headers.host && isLoopbackHost(target.hostname)) {
      sendError(res, 400, 'invalid_target', 'target must not be the proxy itself');
      return;
    }

    let body: Buffer | undefined;
    if (method !== 'GET' && method !== 'HEAD') {
      try {
        body = await readBody(req, maxBody);
      } catch (e) {
        if (e instanceof BodyTooLargeError) sendError(res, 413, 'body_too_large', `request body exceeds ${maxBody} bytes`);
        else res.destroy();
        return;
      }
    }

    const ctrl = new AbortController();
    let clientGone = false;
    res.on('close', () => {
      if (!res.writableFinished) {
        clientGone = true;
        ctrl.abort();
      }
    });
    let timedOut = false;
    const timer = setTimeout(() => {
      timedOut = true;
      ctrl.abort();
    }, timeoutMs);

    let upstream: Response;
    try {
      upstream = await fetchImpl(target, {
        method,
        headers: filterRequestHeaders(req.headers),
        body: body && body.length ? new Uint8Array(body) : undefined,
        signal: ctrl.signal,
        redirect: 'follow',
      });
    } catch (e) {
      clearTimeout(timer);
      if (clientGone) {
        log?.(`[proxy] ${method} ${redactUrl(target)} → client aborted`);
        return;
      }
      if (timedOut) {
        log?.(`[proxy] ${method} ${redactUrl(target)} → 504 timeout`);
        sendError(res, 504, 'upstream_timeout', `upstream did not respond within ${timeoutMs} ms`);
        return;
      }
      const msg = describeFetchError(e);
      log?.(`[proxy] ${method} ${redactUrl(target)} → 502 ${msg}`);
      sendError(res, 502, 'upstream_unreachable', `cannot reach ${target.host}: ${msg}`);
      return;
    }
    clearTimeout(timer);

    res.statusCode = upstream.status;
    upstream.headers.forEach((value, name) => {
      const key = name.toLowerCase();
      if (STRIP_RESPONSE.has(key) || key.startsWith('access-control-')) return;
      res.setHeader(key, value);
    });
    // Disable buffering in any intermediary so SSE chunks arrive immediately.
    res.setHeader('Cache-Control', upstream.headers.get('cache-control') ?? 'no-cache');
    res.setHeader('X-Accel-Buffering', 'no');
    res.flushHeaders();

    let outcome = `${upstream.status}`;
    if (upstream.body && method !== 'HEAD') {
      try {
        await pipeline(Readable.fromWeb(upstream.body as import('node:stream/web').ReadableStream), res);
      } catch {
        outcome += clientGone ? ' (client aborted)' : ' (stream error)';
        ctrl.abort();
        if (!res.destroyed) res.destroy();
      }
    } else {
      res.end();
    }
    log?.(`[proxy] ${method} ${redactUrl(target)} → ${outcome} ${Date.now() - started}ms`);
  };
}

export interface StartOptions extends ProxyOptions {
  host?: string;
  port?: number;
  /** TLS key/cert: serve https (needed by Office on Mac, whose WebView blocks http from https pages). */
  tls?: { key: Buffer | string; cert: Buffer | string };
}

export function createProxyServer(options: StartOptions = {}): Server {
  const handler = createProxyHandler(options);
  const listener = (req: IncomingMessage, res: ServerResponse) => {
    handler(req, res).catch(() => {
      if (!res.headersSent) sendError(res, 500, 'upstream_unreachable', 'internal proxy error');
      else res.destroy();
    });
  };
  return options.tls ? https.createServer({ key: options.tls.key, cert: options.tls.cert }, listener) : http.createServer(listener);
}

export interface RunningProxy {
  server: Server;
  url: string;
  close(): Promise<void>;
}

/** Start listening. Throws if asked to bind anything but a loopback address. */
export async function startProxy(options: StartOptions = {}): Promise<RunningProxy> {
  const host = options.host ?? '127.0.0.1';
  if (!isLoopbackHost(host)) {
    throw new Error(`Refusing to bind proxy to non-loopback host "${host}". Only 127.0.0.1, localhost or ::1 are allowed.`);
  }
  const server = createProxyServer(options);
  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen(options.port ?? DEFAULT_PORT, host, () => {
      server.off('error', reject);
      resolve();
    });
  });
  const addr = server.address() as AddressInfo;
  const displayHost = addr.family === 'IPv6' ? `[${addr.address}]` : addr.address;
  const url = `${options.tls ? 'https' : 'http'}://${options.tls && host === 'localhost' ? 'localhost' : displayHost}:${addr.port}`;
  return {
    server,
    url,
    close: () =>
      new Promise<void>((resolve) => {
        server.closeAllConnections?.();
        server.close(() => resolve());
      }),
  };
}

function devCerts(): StartOptions['tls'] | undefined {
  const dir = join(homedir(), '.office-addin-dev-certs');
  const key = join(dir, 'localhost.key');
  const cert = join(dir, 'localhost.crt');
  return existsSync(key) && existsSync(cert) ? { key: readFileSync(key), cert: readFileSync(cert) } : undefined;
}

const splitList = (v: string | undefined) => (v ? v.split(',').map((s) => s.trim()).filter(Boolean) : undefined);

/** Options from environment variables (used by the CLI and the Vite dev plugin). */
export function optionsFromEnv(env: Record<string, string | undefined> = process.env): StartOptions {
  const wantsHttps = env.PROXY_HTTPS === '1' || env.PROXY_HTTPS === 'true';
  const tls = wantsHttps ? devCerts() : undefined;
  if (wantsHttps && !tls) console.warn('[proxy] PROXY_HTTPS=1 but no dev certs found; run `npm run certs`. Falling back to http.');
  return {
    host: env.PROXY_HOST || (tls ? 'localhost' : '127.0.0.1'),
    port: env.PROXY_PORT ? Number(env.PROXY_PORT) : DEFAULT_PORT,
    allowedOrigins: splitList(env.PROXY_ALLOWED_ORIGINS),
    allowedHosts: splitList(env.PROXY_ALLOWED_HOSTS),
    tls,
  };
}

const isMain = typeof process !== 'undefined' && !!process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href;

if (isMain) {
  const opts = optionsFromEnv();
  startProxy(opts)
    .then(({ url }) => {
      console.log(`[proxy] Office AI local proxy v${PROXY_VERSION} listening on ${url}`);
      console.log(`[proxy] allowed origins: ${(opts.allowedOrigins ?? DEFAULT_ALLOWED_ORIGINS).join(', ')}`);
      if (opts.allowedHosts?.length) console.log(`[proxy] allowed upstream hosts: ${opts.allowedHosts.join(', ')}`);
      console.log('[proxy] request headers, bodies and query strings are never logged.');
    })
    .catch((e: Error) => {
      console.error(`[proxy] failed to start: ${e.message}`);
      process.exit(1);
    });
}
