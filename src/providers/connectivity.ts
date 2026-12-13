import { ANTHROPIC_VERSION } from './anthropic';
import { formatHttpError, isAbortError, joinUrl } from './base';
import { PROXY_ERROR_HEADER, defaultFetch } from './proxy';
import type { ConnectionErrorKind, FetchLike, ProviderConfig, ProviderKind } from './types';

/**
 * Connector health checks and model discovery for every supported protocol.
 * All functions are pure w.r.t. I/O except through the injected `fetchImpl`,
 * so they are fully unit-testable.
 */

export interface ModelInfo {
  id: string;
  /** Human readable name when the vendor provides one. */
  label?: string;
}

export interface ProbeFailure {
  ok: false;
  kind: ConnectionErrorKind;
  status?: number;
  message: string;
  /** Actionable suggestion (e.g. switch to the local proxy). */
  hint?: string;
  latencyMs: number;
}

export type ListModelsResult = { ok: true; models: ModelInfo[]; latencyMs: number } | ProbeFailure;

export type TestConnectionResult =
  | { ok: true; latencyMs: number; message: string; modelCount?: number; warning?: string }
  | ProbeFailure;

export interface ProbeOptions {
  /** Fetch to use; pass a proxied fetch for connectors in proxy mode. */
  fetchImpl?: FetchLike;
  timeoutMs?: number;
  signal?: AbortSignal;
  /** Override environment detection (tests). Defaults to `typeof window !== 'undefined'`. */
  inBrowser?: boolean;
}

export const ERROR_KIND_LABELS: Record<ConnectionErrorKind, string> = {
  auth: '鉴权失败',
  not_found: '模型或路径不存在',
  rate_limit: '请求过于频繁',
  bad_request: '请求参数错误',
  server: '服务端错误',
  cors: '疑似 CORS 跨域拦截',
  network: '网络不可达',
  proxy_unavailable: '本地代理不可用',
  timeout: '请求超时',
  invalid_config: '配置无效',
  unknown: '未知错误',
};

const PROXY_HINT = '在连接器中将连接模式切换为「经本地代理」，并运行 npm run proxy。';

// ---------------------------------------------------------------------------
// Endpoints
// ---------------------------------------------------------------------------

function stripSlash(s: string) {
  return s.trim().replace(/\/+$/, '');
}

/** Anthropic API root accepts both `https://api.anthropic.com` and `.../v1`. */
export function anthropicV1(baseUrl: string): string {
  const root = stripSlash(baseUrl);
  return /\/v1$/.test(root) ? root : `${root}/v1`;
}

/** Ollama's native API lives at the server root, the OpenAI-compatible API under `/v1`. */
export function ollamaRoot(baseUrl: string): string {
  return stripSlash(baseUrl).replace(/\/(v1|api)$/, '');
}

export interface EndpointSpec {
  url: string;
  headers: Record<string, string>;
}

export function modelsEndpoint(config: ProviderConfig): EndpointSpec {
  const extra = config.extraHeaders ?? {};
  switch (config.kind) {
    case 'anthropic':
      return {
        url: `${anthropicV1(config.baseUrl)}/models?limit=1000`,
        headers: {
          'x-api-key': config.apiKey,
          'anthropic-version': ANTHROPIC_VERSION,
          'anthropic-dangerous-direct-browser-access': 'true',
          ...extra,
        },
      };
    case 'gemini':
      return { url: joinUrl(config.baseUrl, 'models?pageSize=1000'), headers: { 'x-goog-api-key': config.apiKey, ...extra } };
    case 'ollama':
      return { url: `${ollamaRoot(config.baseUrl)}/api/tags`, headers: { ...extra } };
    case 'openai-compatible':
    default: {
      const headers: Record<string, string> = { ...extra };
      if (config.apiKey) headers.Authorization = `Bearer ${config.apiKey}`;
      return { url: joinUrl(config.baseUrl, 'models'), headers };
    }
  }
}

/** Parse a vendor's model listing into a de-duplicated, sorted list. */
export function parseModelList(kind: ProviderKind, json: any): ModelInfo[] {
  const out: ModelInfo[] = [];
  const push = (id: unknown, label?: unknown) => {
    if (typeof id === 'string' && id.trim()) {
      out.push(typeof label === 'string' && label && label !== id ? { id, label } : { id });
    }
  };
  if (!json || typeof json !== 'object') return out;
  const list = kind === 'openai-compatible' && Array.isArray(json) ? json
    : kind === 'anthropic' ? json.data
    : kind === 'openai-compatible' ? (json.data ?? json.models) : json.models;
  if (!Array.isArray(list)) throw new Error('模型列表结构无效');
  switch (kind) {
    case 'anthropic':
      for (const m of json.data ?? []) push(m?.id, m?.display_name);
      break;
    case 'gemini':
      for (const m of json.models ?? []) {
        const methods: unknown = m?.supportedGenerationMethods;
        if (Array.isArray(methods) && !methods.includes('generateContent')) continue;
        push(typeof m?.name === 'string' ? m.name.replace(/^models\//, '') : undefined, m?.displayName);
      }
      break;
    case 'ollama':
      for (const m of json.models ?? []) push(m?.name ?? m?.model);
      break;
    case 'openai-compatible':
    default: {
      const list = Array.isArray(json) ? json : (json.data ?? json.models ?? []);
      for (const m of list) push(typeof m === 'string' ? m : (m?.id ?? m?.name), m?.name !== m?.id ? m?.name : undefined);
    }
  }
  const seen = new Set<string>();
  return out
    .filter((m) => (seen.has(m.id) ? false : (seen.add(m.id), true)))
    .sort((a, b) => a.id.localeCompare(b.id));
}

// ---------------------------------------------------------------------------
// Error classification
// ---------------------------------------------------------------------------

export function classifyHttpStatus(status: number): ConnectionErrorKind {
  if (status === 401 || status === 403) return 'auth';
  if (status === 404 || status === 405) return 'not_found';
  if (status === 408 || status === 504) return 'timeout';
  if (status === 429) return 'rate_limit';
  if (status >= 500) return 'server';
  if (status >= 400) return 'bad_request';
  return 'unknown';
}

export function isLocalUrl(url: string): boolean {
  try {
    const host = new URL(url).hostname.replace(/^\[|\]$/g, '');
    return host === 'localhost' || host === '::1' || /^127\./.test(host) || host.endsWith('.localhost');
  } catch {
    return false;
  }
}

function hintForStatus(kind: ConnectionErrorKind, config: ProviderConfig): string | undefined {
  switch (kind) {
    case 'auth':
      return config.apiKey ? '请检查 API Key 是否正确、是否有权限访问该模型。' : '该服务需要 API Key，请先填写。';
    case 'not_found':
      return '请检查 Base URL 路径（如是否需要 /v1）与模型 ID。';
    case 'rate_limit':
      return '已触发限流或额度不足，稍后再试。';
    default:
      return undefined;
  }
}

/** Build a failure from a non-2xx response, honouring errors generated by the local proxy itself. */
async function failureFromResponse(res: Response, config: ProviderConfig, latencyMs: number): Promise<ProbeFailure> {
  const body = await res.text().catch(() => '');
  const proxyError = res.headers.get(PROXY_ERROR_HEADER);
  if (proxyError) {
    const detail = formatHttpError(res.status, body).replace(/^HTTP \d+: ?/, '');
    const kind: ConnectionErrorKind =
      proxyError === 'upstream_timeout' ? 'timeout' : proxyError === 'upstream_unreachable' ? 'network' : proxyError === 'origin_not_allowed' ? 'proxy_unavailable' : 'invalid_config';
    return {
      ok: false,
      kind,
      status: res.status,
      latencyMs,
      message: `本地代理：${detail || proxyError}`,
      hint: kind === 'network' ? '代理无法访问上游服务，请检查网络或 Base URL。' : undefined,
    };
  }
  const kind = classifyHttpStatus(res.status);
  return { ok: false, kind, status: res.status, latencyMs, message: formatHttpError(res.status, body), hint: hintForStatus(kind, config) };
}

/** Classify a thrown fetch error (no HTTP response at all). */
export function classifyFetchFailure(
  error: unknown,
  config: ProviderConfig,
  opts: { timedOut?: boolean; inBrowser?: boolean; latencyMs?: number } = {},
): ProbeFailure {
  const latencyMs = opts.latencyMs ?? 0;
  const raw = error instanceof Error ? error.message : String(error);
  if (opts.timedOut) return { ok: false, kind: 'timeout', latencyMs, message: '请求超时，服务无响应', hint: '检查网络或稍后重试。' };
  if (config.connectionMode === 'proxy') {
    return { ok: false, kind: 'proxy_unavailable', latencyMs, message: `无法连接本地代理（${raw}）`, hint: '请先运行 npm run proxy，并确认代理地址正确。' };
  }
  if (isLocalUrl(config.baseUrl)) {
    return {
      ok: false,
      kind: 'network',
      latencyMs,
      message: `无法连接本地服务 ${config.baseUrl}（${raw}）`,
      hint:
        config.kind === 'ollama'
          ? '确认 Ollama 已启动；直连需设置 OLLAMA_ORIGINS=*，或切换为「经本地代理」。'
          : '确认本地服务已启动，或切换为「经本地代理」。',
    };
  }
  const inBrowser = opts.inBrowser ?? typeof window !== 'undefined';
  if (inBrowser) {
    // Browsers report CORS rejections and DNS/offline errors identically ("Failed to fetch").
    return { ok: false, kind: 'cors', latencyMs, message: `请求被浏览器拦截，疑似 CORS 跨域限制或网络不可达（${raw}）`, hint: PROXY_HINT };
  }
  return { ok: false, kind: 'network', latencyMs, message: `网络不可达（${raw}）` };
}

/**
 * Turn a streaming error string into a friendlier message for the chat window,
 * suggesting the proxy when a direct connection looks blocked.
 */
export function describeStreamError(error: string, config?: Pick<ProviderConfig, 'connectionMode'>): string {
  if (/^Network error/i.test(error) || /Failed to fetch|Load failed|NetworkError/i.test(error)) {
    if (config?.connectionMode === 'proxy') return `${error}\n无法连接本地代理，请确认已运行 npm run proxy。`;
    return `${error}\n直连失败（可能被 CORS 拦截或网络不可达）：可在「连接器」中切换为「经本地代理」。`;
  }
  const m = error.match(/^HTTP (\d{3})/);
  if (m) {
    const kind = classifyHttpStatus(Number(m[1]));
    if (kind !== 'unknown') return `${ERROR_KIND_LABELS[kind]} · ${error}`;
  }
  return error;
}

// ---------------------------------------------------------------------------
// Probes
// ---------------------------------------------------------------------------

function preflight(config: ProviderConfig): ProbeFailure | undefined {
  const url = config.baseUrl?.trim();
  if (!url) return { ok: false, kind: 'invalid_config', latencyMs: 0, message: 'Base URL 不能为空' };
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    return { ok: false, kind: 'invalid_config', latencyMs: 0, message: 'Base URL 格式不正确' };
  }
  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    return { ok: false, kind: 'invalid_config', latencyMs: 0, message: 'Base URL 仅支持 http:// 或 https://' };
  }
  if ((config.kind === 'anthropic' || config.kind === 'gemini') && !config.apiKey?.trim()) {
    return { ok: false, kind: 'auth', latencyMs: 0, message: '缺少 API Key', hint: '该服务需要 API Key，请先填写。' };
  }
  return undefined;
}

type RawResult = { ok: true; res: Response; latencyMs: number } | ProbeFailure;

async function timedFetch(config: ProviderConfig, url: string, init: RequestInit, opts: ProbeOptions): Promise<RawResult> {
  const fetchImpl = opts.fetchImpl ?? defaultFetch;
  const ctrl = new AbortController();
  let timedOut = false;
  const timer = setTimeout(() => {
    timedOut = true;
    ctrl.abort();
  }, opts.timeoutMs ?? 15000);
  const onAbort = () => ctrl.abort();
  opts.signal?.addEventListener('abort', onAbort, { once: true });
  if (opts.signal?.aborted) ctrl.abort();
  const started = Date.now();
  try {
    const res = await fetchImpl(url, { ...init, signal: ctrl.signal });
    // Probes include the response body in their deadline, not just headers.
    const text = await res.text();
    const buffered = new Response(res.status === 204 || res.status === 205 || res.status === 304 ? null : text, {
      status: res.status, statusText: res.statusText, headers: res.headers,
    });
    return { ok: true, res: buffered, latencyMs: Date.now() - started };
  } catch (e) {
    const latencyMs = Date.now() - started;
    if (!timedOut && opts.signal?.aborted && isAbortError(e)) {
      return { ok: false, kind: 'unknown', latencyMs, message: '已取消' };
    }
    return classifyFetchFailure(e, config, { timedOut, inBrowser: opts.inBrowser, latencyMs });
  } finally {
    clearTimeout(timer);
    opts.signal?.removeEventListener('abort', onAbort);
  }
}

/** Fetch the list of models the connector can use. */
export async function fetchModels(config: ProviderConfig, opts: ProbeOptions = {}): Promise<ListModelsResult> {
  const bad = preflight(config);
  if (bad) return bad;
  const { url, headers } = modelsEndpoint(config);
  const r = await timedFetch(config, url, { method: 'GET', headers }, opts);
  if (!r.ok) return r;
  if (!r.res.ok) return failureFromResponse(r.res, config, r.latencyMs);
  const json = await r.res.json().catch(() => undefined);
  if (!json || typeof json !== 'object') {
    return { ok: false, kind: 'bad_request', latencyMs: r.latencyMs, message: '模型列表不是有效的 JSON（Base URL 可能不正确）' };
  }
  try {
    return { ok: true, models: parseModelList(config.kind, json), latencyMs: r.latencyMs };
  } catch {
    return { ok: false, kind: 'bad_request', latencyMs: r.latencyMs, message: '模型列表结构无效（需要模型数组）' };
  }
}

/** Minimal 1-token chat call, used when a gateway does not implement `GET /models`. */
async function chatProbe(config: ProviderConfig, opts: ProbeOptions): Promise<TestConnectionResult> {
  const headers: Record<string, string> = { 'Content-Type': 'application/json', ...config.extraHeaders };
  if (config.apiKey) headers.Authorization = `Bearer ${config.apiKey}`;
  const body = { model: config.model, messages: [{ role: 'user', content: 'ping' }], max_tokens: 1, stream: false };
  const r = await timedFetch(config, joinUrl(config.baseUrl, 'chat/completions'), { method: 'POST', headers, body: JSON.stringify(body) }, opts);
  if (!r.ok) return r;
  if (!r.res.ok) return failureFromResponse(r.res, config, r.latencyMs);
  await r.res.text().catch(() => '');
  return { ok: true, latencyMs: r.latencyMs, message: `连接成功 · ${r.latencyMs} ms（对话接口）` };
}

/**
 * Real connectivity check: lists models (cheap, no tokens spent). OpenAI-compatible
 * gateways without `/models` fall back to a 1-token chat request.
 */
export async function testConnection(config: ProviderConfig, opts: ProbeOptions = {}): Promise<TestConnectionResult> {
  const list = await fetchModels(config, opts);
  if (list.ok) {
    const n = list.models.length;
    const warning =
      n > 0 && config.model && !list.models.some((m) => m.id === config.model || m.id === `${config.model}:latest`)
        ? `当前模型 ${config.model} 不在可用列表中`
        : undefined;
    return { ok: true, latencyMs: list.latencyMs, modelCount: n, message: `连接成功 · ${list.latencyMs} ms · ${n} 个模型`, warning };
  }
  if (list.kind === 'not_found' && config.kind === 'openai-compatible' && config.model?.trim()) {
    return chatProbe(config, opts);
  }
  return list;
}
