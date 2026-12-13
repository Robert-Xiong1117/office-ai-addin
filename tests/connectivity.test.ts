// @vitest-environment node
import { describe, expect, it } from 'vitest';
import {
  anthropicV1,
  classifyFetchFailure,
  classifyHttpStatus,
  describeStreamError,
  fetchModels,
  modelsEndpoint,
  ollamaRoot,
  parseModelList,
  testConnection,
} from '../src/providers/connectivity';
import { OpenAICompatibleProvider } from '../src/providers/openai';
import { checkProxyHealth, createProxiedFetch, fetchForConnector, PROXY_TARGET_HEADER } from '../src/providers/proxy';
import type { FetchLike, ProviderConfig } from '../src/providers/types';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

const cfg = (over: Partial<ProviderConfig> = {}): ProviderConfig => ({
  id: 'c',
  name: 'n',
  kind: 'openai-compatible',
  baseUrl: 'https://api.example.com/v1',
  apiKey: 'sk-secret-123',
  model: 'gpt-x',
  ...over,
});

const json = (body: unknown, status = 200, headers: Record<string, string> = {}) =>
  new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json', ...headers } });

const throwing = (err: Error): FetchLike => async () => {
  throw err;
};

describe('model endpoints per protocol', () => {
  it('builds list-model requests with the right auth', () => {
    expect(modelsEndpoint(cfg())).toEqual({ url: 'https://api.example.com/v1/models', headers: { Authorization: 'Bearer sk-secret-123' } });
    expect(modelsEndpoint(cfg({ apiKey: '' })).headers.Authorization).toBeUndefined();
    const a = modelsEndpoint(cfg({ kind: 'anthropic', baseUrl: 'https://api.anthropic.com/' }));
    expect(a.url).toBe('https://api.anthropic.com/v1/models?limit=1000');
    expect(a.headers).toMatchObject({ 'x-api-key': 'sk-secret-123', 'anthropic-version': '2023-06-01' });
    expect(anthropicV1('https://proxy.example/v1')).toBe('https://proxy.example/v1');
    const g = modelsEndpoint(cfg({ kind: 'gemini', baseUrl: 'https://generativelanguage.googleapis.com/v1beta' }));
    expect(g.url).toBe('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000');
    expect(g.url).not.toContain('key=');
    expect(g.headers['x-goog-api-key']).toBe('sk-secret-123');
    expect(modelsEndpoint(cfg({ kind: 'ollama', baseUrl: 'http://localhost:11434/v1' })).url).toBe('http://localhost:11434/api/tags');
    expect(ollamaRoot('http://localhost:11434/')).toBe('http://localhost:11434');
  });

  it('parses each vendor listing format', () => {
    expect(parseModelList('openai-compatible', { data: [{ id: 'b' }, { id: 'a' }, { id: 'a' }] })).toEqual([{ id: 'a' }, { id: 'b' }]);
    expect(parseModelList('openai-compatible', { data: [{ id: 'x/y', name: 'Pretty Y' }] })).toEqual([{ id: 'x/y', label: 'Pretty Y' }]);
    expect(parseModelList('anthropic', { data: [{ id: 'claude-sonnet-4-5', display_name: 'Claude Sonnet 4.5' }], has_more: false })).toEqual([
      { id: 'claude-sonnet-4-5', label: 'Claude Sonnet 4.5' },
    ]);
    expect(
      parseModelList('gemini', {
        models: [
          { name: 'models/gemini-2.5-flash', displayName: 'Gemini 2.5 Flash', supportedGenerationMethods: ['generateContent', 'countTokens'] },
          { name: 'models/text-embedding-004', supportedGenerationMethods: ['embedContent'] },
        ],
      }),
    ).toEqual([{ id: 'gemini-2.5-flash', label: 'Gemini 2.5 Flash' }]);
    expect(parseModelList('ollama', { models: [{ name: 'qwen2.5:7b' }, { model: 'llama3.1:latest' }] })).toEqual([{ id: 'llama3.1:latest' }, { id: 'qwen2.5:7b' }]);
    expect(parseModelList('openai-compatible', null)).toEqual([]);
  });
});

describe('fetchModels / testConnection', () => {
  it('lists models and reports latency + count', async () => {
    const { fetchImpl, calls } = recordingFetch(() => json({ data: [{ id: 'gpt-x' }, { id: 'gpt-y' }] }));
    const models = await fetchModels(cfg(), { fetchImpl });
    expect(models.ok && models.models.map((m) => m.id)).toEqual(['gpt-x', 'gpt-y']);
    expect(calls[0].init.method).toBe('GET');
    const t = await testConnection(cfg(), { fetchImpl });
    expect(t).toMatchObject({ ok: true, modelCount: 2 });
    expect(t.ok && t.message).toMatch(/连接成功 · \d+ ms · 2 个模型/);
    expect(t.ok && t.warning).toBeUndefined();
    const t2 = await testConnection(cfg({ model: 'missing' }), { fetchImpl });
    expect(t2.ok && t2.warning).toContain('missing');
  });

  it.each([
    [401, 'auth'],
    [403, 'auth'],
    [404, 'not_found'],
    [429, 'rate_limit'],
    [400, 'bad_request'],
    [500, 'server'],
    [504, 'timeout'],
  ] as const)('classifies HTTP %i as %s', async (status, kind) => {
    const fetchImpl: FetchLike = async () => json({ error: { message: 'vendor says no' } }, status);
    const r = await fetchModels(cfg({ kind: 'anthropic' }), { fetchImpl });
    expect(r).toMatchObject({ ok: false, kind, status });
    expect(!r.ok && r.message).toContain('vendor says no');
    expect(classifyHttpStatus(status)).toBe(kind);
  });

  it('falls back to a 1-token chat probe when /models is missing', async () => {
    const { fetchImpl, calls } = recordingFetch((c) => (c.url.endsWith('/models') ? json({}, 404) : json({ choices: [] })));
    const r = await testConnection(cfg(), { fetchImpl });
    expect(r.ok).toBe(true);
    expect(calls[1].url).toBe('https://api.example.com/v1/chat/completions');
    expect(calls[1].body).toMatchObject({ model: 'gpt-x', max_tokens: 1, stream: false });
  });

  it('detects timeouts', async () => {
    const hang: FetchLike = (_u, init) =>
      new Promise((_r, reject) => init?.signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError'))));
    const r = await testConnection(cfg(), { fetchImpl: hang, timeoutMs: 20 });
    expect(r).toMatchObject({ ok: false, kind: 'timeout' });
  });

  it('classifies thrown fetch errors: CORS in browsers, network for local, proxy when proxied', async () => {
    const err = new TypeError('Failed to fetch');
    const browser = await testConnection(cfg(), { fetchImpl: throwing(err), inBrowser: true });
    expect(browser).toMatchObject({ ok: false, kind: 'cors' });
    expect(!browser.ok && browser.hint).toContain('经本地代理');
    expect(await testConnection(cfg(), { fetchImpl: throwing(err), inBrowser: false })).toMatchObject({ kind: 'network' });
    const local = await testConnection(cfg({ kind: 'ollama', baseUrl: 'http://localhost:11434/v1', apiKey: '' }), { fetchImpl: throwing(err), inBrowser: true });
    expect(local).toMatchObject({ kind: 'network' });
    expect(!local.ok && local.hint).toContain('OLLAMA_ORIGINS');
    expect(classifyFetchFailure(err, cfg({ connectionMode: 'proxy' }))).toMatchObject({ kind: 'proxy_unavailable' });
  });

  it('interprets errors generated by the local proxy', async () => {
    const fetchImpl: FetchLike = async () => json({ error: { type: 'upstream_unreachable', message: 'cannot reach x: ENOTFOUND' } }, 502, { 'x-proxy-error': 'upstream_unreachable' });
    const r = await fetchModels(cfg({ connectionMode: 'proxy' }), { fetchImpl });
    expect(r).toMatchObject({ ok: false, kind: 'network', status: 502 });
    expect(!r.ok && r.message).toContain('ENOTFOUND');
  });

  it('validates config before hitting the network', async () => {
    const never: FetchLike = async () => {
      throw new Error('should not be called');
    };
    expect(await testConnection(cfg({ baseUrl: 'ftp://x' }), { fetchImpl: never })).toMatchObject({ kind: 'invalid_config' });
    expect(await testConnection(cfg({ baseUrl: 'nope' }), { fetchImpl: never })).toMatchObject({ kind: 'invalid_config' });
    expect(await testConnection(cfg({ kind: 'gemini', apiKey: '' }), { fetchImpl: never })).toMatchObject({ kind: 'auth' });
    expect(await fetchModels(cfg(), { fetchImpl: async () => new Response('<html>', { status: 200 }) })).toMatchObject({ ok: false, kind: 'bad_request' });
  });

  it('describes streaming errors for the chat window', () => {
    expect(describeStreamError('Network error: Failed to fetch', { connectionMode: 'direct' })).toContain('切换为「经本地代理」');
    expect(describeStreamError('Network error: Failed to fetch', { connectionMode: 'proxy' })).toContain('npm run proxy');
    expect(describeStreamError('HTTP 401: bad key')).toBe('鉴权失败 · HTTP 401: bad key');
    expect(describeStreamError('weird')).toBe('weird');
  });
});

describe('proxy client', () => {
  it('routes requests through {proxy}/proxy with the target header, keeping method/body/signal', async () => {
    const { fetchImpl, calls } = recordingFetch(() => streamResponse([openAIStream(['你', '好'])]));
    const proxied = fetchForConnector({ connectionMode: 'proxy' }, 'http://127.0.0.1:8787/', fetchImpl);
    const provider = new OpenAICompatibleProvider(cfg({ connectionMode: 'proxy' }), proxied);
    expect(await provider.complete({ messages: [{ role: 'user', content: 'hi' }] })).toBe('你好');
    expect(calls[0].url).toBe('http://127.0.0.1:8787/proxy');
    const headers = calls[0].init.headers as Record<string, string>;
    expect(headers[PROXY_TARGET_HEADER]).toBe('https://api.example.com/v1/chat/completions');
    expect(headers.Authorization).toBe('Bearer sk-secret-123');
    expect(calls[0].body.model).toBe('gpt-x');
    expect(calls[0].init.signal).toBeUndefined();
    // direct mode leaves fetch untouched
    expect(fetchForConnector({ connectionMode: 'direct' }, 'http://p', fetchImpl)).toBe(fetchImpl);
    // Headers instances are converted too
    const p2 = createProxiedFetch('http://p', fetchImpl);
    await p2('https://t/x', { headers: new Headers({ 'X-A': '1' }) });
    expect((calls[1].init.headers as Record<string, string>)['x-a']).toBe('1');
  });

  it('checks proxy health', async () => {
    expect(await checkProxyHealth('http://p', async () => json({ ok: true, name: 'office-ai-proxy' }))).toMatchObject({ ok: true });
    expect(await checkProxyHealth('http://p', async () => json({ hello: 1 }))).toMatchObject({ ok: false, message: expect.stringContaining('不是') });
    expect(await checkProxyHealth('http://p', throwing(new TypeError('Failed to fetch')))).toMatchObject({ ok: false, message: expect.stringContaining('npm run proxy') });
  });
});
