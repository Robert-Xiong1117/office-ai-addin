import { joinUrl } from './base';
import type { FetchLike, ProviderConfig } from './types';

/** Default address of `npm run proxy` (loopback only). */
export const DEFAULT_PROXY_URL = 'http://127.0.0.1:8787';
/** Header carrying the real upstream URL to the local proxy. */
export const PROXY_TARGET_HEADER = 'x-target-url';
/** Header the proxy sets on responses that it generated itself (not the upstream). */
export const PROXY_ERROR_HEADER = 'x-proxy-error';

export const defaultFetch: FetchLike = (input, init) => globalThis.fetch(input, init);

function headersToRecord(h: HeadersInit | undefined): Record<string, string> {
  if (!h) return {};
  if (typeof Headers !== 'undefined' && h instanceof Headers) return Object.fromEntries(h.entries());
  if (Array.isArray(h)) return Object.fromEntries(h);
  return { ...(h as Record<string, string>) };
}

/**
 * Wrap a fetch so every request goes to `{proxyUrl}/proxy` with the real target in
 * `x-target-url`. Method, headers, body and AbortSignal are passed through unchanged.
 */
export function createProxiedFetch(proxyUrl: string, baseFetch: FetchLike = defaultFetch): FetchLike {
  const endpoint = joinUrl(proxyUrl, 'proxy');
  return (input, init = {}) =>
    baseFetch(endpoint, {
      ...init,
      headers: { ...headersToRecord(init.headers), [PROXY_TARGET_HEADER]: input },
    });
}

/** Pick the fetch implementation for a connector based on its connection mode. */
export function fetchForConnector(config: Pick<ProviderConfig, 'connectionMode'>, proxyUrl: string, baseFetch: FetchLike = defaultFetch): FetchLike {
  return config.connectionMode === 'proxy' ? createProxiedFetch(proxyUrl || DEFAULT_PROXY_URL, baseFetch) : baseFetch;
}

export interface ProxyHealth {
  ok: boolean;
  latencyMs: number;
  message: string;
}

/** Ping the local proxy's `/health` endpoint. */
export async function checkProxyHealth(proxyUrl: string, fetchImpl: FetchLike = defaultFetch, timeoutMs = 3000): Promise<ProxyHealth> {
  const started = Date.now();
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetchImpl(joinUrl(proxyUrl, 'health'), { method: 'GET', signal: ctrl.signal });
    const latencyMs = Date.now() - started;
    if (!res.ok) return { ok: false, latencyMs, message: `代理返回 HTTP ${res.status}` };
    const json = await res.json().catch(() => undefined);
    if (!json?.ok) return { ok: false, latencyMs, message: '该地址不是 Office AI 本地代理' };
    return { ok: true, latencyMs, message: `本地代理运行中 · ${latencyMs} ms` };
  } catch {
    return {
      ok: false,
      latencyMs: Date.now() - started,
      message: ctrl.signal.aborted ? '连接本地代理超时' : '无法连接本地代理，请先运行 npm run proxy',
    };
  } finally {
    clearTimeout(timer);
  }
}
