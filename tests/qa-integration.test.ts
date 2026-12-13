// @vitest-environment node
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import http from 'node:http';
import { startProxy } from '../server/proxy';
import { startMockUpstream, MOCK_TEXT } from './mock-upstream';
import { createProxiedFetch } from '../src/providers/proxy';
import { defaultRegistry } from '../src/providers/registry';
import { fetchModels, testConnection } from '../src/providers/connectivity';
import type { ProviderConfig, ProviderKind } from '../src/providers/types';

const kinds: ProviderKind[] = ['openai-compatible', 'anthropic', 'gemini', 'ollama'];
const secret = 'qa-FAKE-KEY-never-log';
let upstream: Awaited<ReturnType<typeof startMockUpstream>>;
let proxy: Awaited<ReturnType<typeof startProxy>>;
const logs: string[] = [];
beforeAll(async () => { upstream = await startMockUpstream(); proxy = await startProxy({ port: 0, upstreamTimeoutMs: 100, logger: (s) => logs.push(s), allowedHosts: ['127.0.0.1'] }); });
afterAll(async () => { await proxy.close(); await upstream.close(); });
const config = (kind: ProviderKind, prefix = ''): ProviderConfig => ({ id: kind, name: kind, kind, apiKey: secret, model: 'mock-model', connectionMode: 'proxy', baseUrl: `${upstream.url}${prefix}/${kind === 'openai-compatible' ? 'openai' : kind}/v1` });

describe.each(kinds)('real HTTP %s through local proxy', (kind) => {
  it('probes, discovers models, streams incrementally and forwards protocol auth', async () => {
    const c = config(kind), f = createProxiedFetch(proxy.url);
    expect(await testConnection(c, { fetchImpl: f })).toMatchObject({ ok: true, modelCount: 1 });
    expect(await fetchModels(c, { fetchImpl: f })).toMatchObject({ ok: true, models: [{ id: 'mock-model' }] });
    const chunks: string[] = [], times: number[] = [];
    for await (const chunk of defaultRegistry.create(c, f).stream({ messages: [{ role: 'user', content: 'hi' }] })) {
      if (chunk.type === 'text') { chunks.push(chunk.text); times.push(Date.now()); }
      expect(chunk.type).not.toBe('error');
    }
    expect(chunks.join('')).toBe(MOCK_TEXT);
    expect(times.at(-1)! - times[0]).toBeGreaterThan(30);
    const request = upstream.requests.at(-1)!;
    expect(request.headers[kind === 'anthropic' ? 'x-api-key' : kind === 'gemini' ? 'x-goog-api-key' : 'authorization']).toBe(kind === 'anthropic' || kind === 'gemini' ? secret : `Bearer ${secret}`);
  });
  it.each([['/401', 'auth'], ['/404', 'not_found'], ['/slow-headers', 'timeout'], ['/slow-body', 'timeout']])('classifies %s as %s', async (prefix, error) => {
    expect(await testConnection(config(kind, prefix), { fetchImpl: createProxiedFetch(proxy.url), timeoutMs: 150 })).toMatchObject({ ok: false, kind: error });
  });
  it('classifies unreachable and cancels upstream mid-stream', async () => {
    const f = createProxiedFetch(proxy.url);
    expect(await testConnection({ ...config(kind), baseUrl: 'http://127.0.0.1:1/v1' }, { fetchImpl: f })).toMatchObject({ ok: false, kind: 'network' });
    const ctrl = new AbortController(); const before = upstream.aborted;
    for await (const chunk of defaultRegistry.create(config(kind), f).stream({ messages: [{ role: 'user', content: 'SLOW' }], signal: ctrl.signal })) {
      if (chunk.type === 'text') ctrl.abort();
    }
    await new Promise((r) => setTimeout(r, 40));
    expect(upstream.aborted).toBeGreaterThan(before);
  });
});

it('rejects invalid protocols, missing targets, foreign origins, rebinding Host and redirects without leaking keys', async () => {
  for (const target of ['', 'file:///etc/passwd', 'nonsense', 'http://user:pass@localhost/']) {
    expect((await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': target } })).status).toBe(400);
  }
  expect((await fetch(`${proxy.url}/proxy`, { headers: { Origin: 'https://evil.test', 'x-target-url': upstream.url } })).status).toBe(403);
  const rebound = await new Promise<number>((resolve) => {
    http.get(`${proxy.url}/health`, { headers: { Host: 'attacker.test' } }, (res) => { res.resume(); resolve(res.statusCode!); });
  });
  expect(rebound).toBe(403);
  const before = upstream.requests.length;
  expect((await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/redirect?key=${secret}`, 'x-api-key': secret } })).status).toBe(502);
  expect(upstream.requests.length - before).toBe(1);
  expect(logs.join('\n')).not.toContain(secret);
});

it('pipes a large response and terminates a broken upstream stream', async () => {
  const f = createProxiedFetch(proxy.url);
  const large = await f(`${upstream.url}/large`);
  expect((await large.text()).length).toBe(2 * 1024 * 1024);
  const broken = await f(`${upstream.url}/broken`);
  await expect(broken.text()).rejects.toThrow();
});

it('never exposes credentials contained in a fetch exception', async () => {
  const lines: string[] = [];
  const p = await startProxy({ port: 0, logger: (s) => lines.push(s), fetchImpl: async () => { throw new Error(`failed https://vendor/?key=${secret}`); } });
  try {
    const res = await fetch(`${p.url}/proxy`, { headers: { 'x-target-url': 'https://vendor/models' } });
    expect(res.status).toBe(502);
    expect(await res.text()).not.toContain(secret);
    expect(lines.join('\n')).not.toContain(secret);
  } finally { await p.close(); }
});
