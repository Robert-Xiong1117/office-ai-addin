// @vitest-environment node
import http from 'node:http';
import type { AddressInfo } from 'node:net';
import { afterEach, describe, expect, it } from 'vitest';
import {
  createProxyHandler,
  filterRequestHeaders,
  isLoopbackHost,
  optionsFromEnv,
  redactUrl,
  startProxy,
  validateTarget,
  type RunningProxy,
} from '../server/proxy';
import { OpenAICompatibleProvider } from '../src/providers/openai';
import { createProxiedFetch } from '../src/providers/proxy';
import { openAIStream } from './helpers';

const SECRET = 'sk-live-SUPERSECRET-123456';

interface Upstream {
  url: string;
  requests: Array<{ method?: string; url?: string; headers: http.IncomingHttpHeaders; body: string }>;
  aborted: Promise<void>;
  close(): Promise<void>;
}

/** Fake vendor API: /models (json), /stream (slow SSE), /hang (never ends), /redirect. */
async function startUpstream(): Promise<Upstream> {
  const requests: Upstream['requests'] = [];
  let markAborted!: () => void;
  const aborted = new Promise<void>((r) => (markAborted = r));
  const server = http.createServer(async (req, res) => {
    let body = '';
    for await (const c of req) body += c;
    requests.push({ method: req.method, url: req.url, headers: req.headers, body });
    if (req.url?.startsWith('/models')) {
      res.writeHead(200, { 'Content-Type': 'application/json', 'Set-Cookie': 'track=1', 'Access-Control-Allow-Origin': 'https://vendor' });
      res.end(JSON.stringify({ data: [{ id: 'm1' }] }));
    } else if (req.url === '/stream') {
      res.writeHead(200, { 'Content-Type': 'text/event-stream' });
      for (const t of ['a', 'b', 'c']) {
        res.write(`data: ${t}\n\n`);
        await new Promise((r) => setTimeout(r, 30));
      }
      res.end('data: [DONE]\n\n');
    } else if (req.url === '/v1/chat/completions') {
      res.writeHead(200, { 'Content-Type': 'text/event-stream' });
      res.end(openAIStream(['经', '代理', '流式']));
    } else if (req.url === '/hang') {
      res.writeHead(200, { 'Content-Type': 'text/event-stream' });
      res.write('data: first\n\n');
      res.on('close', () => markAborted());
    } else if (req.url === '/slow-headers') {
      setTimeout(() => res.end('late'), 500);
    } else {
      res.writeHead(401, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: { message: 'invalid key' } }));
    }
  });
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r));
  const { port } = server.address() as AddressInfo;
  return {
    url: `http://127.0.0.1:${port}`,
    requests,
    aborted,
    close: () =>
      new Promise((r) => {
        server.closeAllConnections();
        server.close(() => r());
      }),
  };
}

const cleanups: Array<() => Promise<void>> = [];
afterEach(async () => {
  while (cleanups.length) await cleanups.pop()!();
});

async function setup(opts: Parameters<typeof startProxy>[0] = {}) {
  const upstream = await startUpstream();
  const logs: string[] = [];
  const proxy: RunningProxy = await startProxy({ port: 0, logger: (l) => logs.push(l), ...opts });
  cleanups.push(upstream.close, proxy.close);
  return { upstream, proxy, logs };
}

describe('proxy helpers', () => {
  it('blocks metadata and link-local targets including normalized and mapped IPs', () => {
    for (const host of ['169.254.169.254', '169.254.0.1', '0xa9fea9fe', '[fe80::1]', '[febf::1]',
      '[::ffff:169.254.169.254]', '[::ffff:a9fe:a9fe]', '[fd00:ec2::254]', 'metadata.google.internal.', 'METADATA.GOOGLE.INTERNAL', 'metadata.goog']) {
      expect(validateTarget(`http://${host}/`)).toMatchObject({ ok: false, forbidden: true });
      expect(validateTarget(`http://${host}/`, [new URL(`http://${host}`).hostname]).ok).toBe(true);
      expect(validateTarget(`http://${host}/`, [host]).ok).toBe(true);
    }
    for (const host of ['localhost', '127.0.0.1', '[::1]', 'api.openai.com', '[2001:4860:4860::8888]']) {
      expect(validateTarget(`http://${host}/`).ok).toBe(true);
    }
  });

  it('parses response protection settings and rejects invalid limits', () => {
    expect(optionsFromEnv({ PROXY_MAX_RESPONSE_BYTES: '0', PROXY_STREAM_IDLE_TIMEOUT_MS: '250' }))
      .toMatchObject({ maxResponseBytes: 0, streamIdleTimeoutMs: 250 });
    for (const value of ['-1', 'NaN', 'Infinity', '0.5', '']) {
      expect(() => optionsFromEnv({ PROXY_MAX_RESPONSE_BYTES: value })).toThrow(/nonnegative/);
      expect(() => optionsFromEnv({ PROXY_STREAM_IDLE_TIMEOUT_MS: value })).toThrow(/nonnegative/);
    }
  });
  it('only accepts http(s) targets without credentials, optionally host-restricted', () => {
    expect(validateTarget('https://api.openai.com/v1/models').ok).toBe(true);
    for (const bad of ['file:///etc/passwd', 'ftp://x/y', 'javascript:alert(1)', 'data:,x', 'gopher://x', 'not a url', undefined]) {
      expect(validateTarget(bad as string).ok).toBe(false);
    }
    expect(validateTarget('https://user:pw@example.com').ok).toBe(false);
    expect(validateTarget('https://api.deepseek.com/x', ['*.deepseek.com']).ok).toBe(true);
    expect(validateTarget('https://deepseek.com/x', ['*.deepseek.com']).ok).toBe(true);
    expect(validateTarget('https://evil.com/x', ['*.deepseek.com'])).toMatchObject({ ok: false });
  });

  it('recognises loopback hosts and redacts URLs for logs', () => {
    for (const h of ['127.0.0.1', 'localhost', '::1', '[::1]', '127.1.2.3']) expect(isLoopbackHost(h)).toBe(true);
    for (const h of ['0.0.0.0', '192.168.1.2', 'example.com', '::']) expect(isLoopbackHost(h)).toBe(false);
    expect(redactUrl('https://g.example/v1/models?key=SECRET&x=1')).toBe('https://g.example/v1/models?…');
  });

  it('strips hop-by-hop, browser and target headers but keeps auth for the upstream', () => {
    const out = filterRequestHeaders({
      host: '127.0.0.1:8787',
      origin: 'https://localhost:3000',
      cookie: 'a=b',
      connection: 'keep-alive',
      'x-target-url': 'https://t',
      'sec-fetch-mode': 'cors',
      'content-length': '10',
      authorization: `Bearer ${SECRET}`,
      'content-type': 'application/json',
    });
    expect(out).toEqual({ authorization: `Bearer ${SECRET}`, 'content-type': 'application/json' });
  });
});

describe('proxy server', () => {
  it('returns 403 before fetching metadata unless explicitly allowed', async () => {
    let calls = 0;
    const fetchImpl: typeof fetch = async () => { calls++; return new Response('allowed'); };
    const { proxy } = await setup({ fetchImpl });
    for (const host of ['169.254.169.254', '[::ffff:169.254.169.254]', '[fe80::1]', 'metadata.google.internal']) {
      const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `http://${host}/` } });
      expect(res.status).toBe(403);
      expect(res.headers.get('x-proxy-error')).toBe('host_not_allowed');
    }
    expect(calls).toBe(0);
    const allowed = await setup({ fetchImpl, allowedHosts: ['169.254.169.254'] });
    const res = await fetch(`${allowed.proxy.url}/proxy`, { headers: { 'x-target-url': 'http://169.254.169.254/' } });
    expect(await res.text()).toBe('allowed');
    expect(calls).toBe(1);
  });

  it('aborts upstream and downstream when response exceeds the byte budget', async () => {
    const { proxy, upstream } = await setup({ maxResponseBytes: 5 });
    await expect((async () => {
      const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/hang` } });
      return res.text();
    })()).rejects.toThrow();
    await upstream.aborted;
  });

  it('aborts a stalled body and releases its upstream connection', async () => {
    const { proxy, upstream } = await setup({ streamIdleTimeoutMs: 50 });
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/hang` } });
    await expect(res.text()).rejects.toThrow();
    await upstream.aborted;
  });

  it('allows long active SSE streams and supports disabling the byte cap', async () => {
    const { proxy, upstream } = await setup({ maxResponseBytes: 0, streamIdleTimeoutMs: 70 });
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/stream` } });
    expect(await res.text()).toContain('data: [DONE]');
  });

  it('counts decoded bytes rather than characters and allows an exact-size response', async () => {
    for (const limit of [5, 6]) {
      const { proxy } = await setup({ maxResponseBytes: limit, fetchImpl: async () => new Response('中文') });
      const read = async () => (await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': 'https://example.com/' } })).text();
      if (limit === 6) expect(await read()).toBe('中文');
      else await expect(read()).rejects.toThrow();
    }
  });

  it('does not treat downstream backpressure as upstream idle time', async () => {
    const size = 8 * 1024 * 1024;
    let produced = 0;
    const { proxy } = await setup({ streamIdleTimeoutMs: 40, fetchImpl: async () => new Response(new ReadableStream({
      pull(controller) {
        if (produced === size) { controller.close(); return; }
        const chunk = new Uint8Array(64 * 1024).fill(120);
        produced += chunk.length;
        controller.enqueue(chunk);
      },
    })) });
    const received = await new Promise<number>((resolve, reject) => {
      const req = http.get(`${proxy.url}/proxy`, { headers: { 'x-target-url': 'https://example.com/' } }, (res) => {
        let bytes = 0;
        res.pause();
        const timer = setTimeout(() => res.resume(), 180);
        res.on('data', (chunk: Buffer) => { bytes += chunk.length; });
        res.on('error', reject);
        res.on('close', () => clearTimeout(timer));
        res.on('end', () => resolve(bytes));
      });
      req.on('error', reject);
    });
    expect(received).toBe(size);
  });

  it('cancels a body stalled before its first chunk and clears the idle timer on completion', async () => {
    let canceled = false;
    const stalled = await setup({ streamIdleTimeoutMs: 30, fetchImpl: async () => new Response(new ReadableStream({
      cancel() { canceled = true; },
    })) });
    const res = await fetch(`${stalled.proxy.url}/proxy`, { headers: { 'x-target-url': 'https://example.com/' } });
    await expect(res.text()).rejects.toThrow();
    expect(canceled).toBe(true);
    let signal: AbortSignal | undefined | null;
    const finished = await setup({ streamIdleTimeoutMs: 30, fetchImpl: async (_url, init) => {
      signal = init?.signal;
      return new Response('done');
    } });
    const done = await fetch(`${finished.proxy.url}/proxy`, { headers: { 'x-target-url': 'https://example.com/' } });
    expect(await done.text()).toBe('done');
    await new Promise((r) => setTimeout(r, 70));
    expect(signal?.aborted).toBe(false);
  });
  it('refuses to bind to non-loopback addresses', async () => {
    await expect(startProxy({ host: '0.0.0.0', port: 0, logger: null })).rejects.toThrow(/non-loopback/);
    expect(typeof createProxyHandler()).toBe('function');
  });

  it('answers health checks and CORS preflights (incl. Private Network Access)', async () => {
    const { proxy } = await setup();
    const health = await fetch(`${proxy.url}/health`);
    expect(await health.json()).toMatchObject({ ok: true, name: 'office-ai-proxy' });

    const pre = await fetch(`${proxy.url}/proxy`, {
      method: 'OPTIONS',
      headers: {
        Origin: 'https://localhost:3000',
        'Access-Control-Request-Method': 'POST',
        'Access-Control-Request-Headers': 'authorization,content-type,x-target-url',
        'Access-Control-Request-Private-Network': 'true',
      },
    });
    expect(pre.status).toBe(204);
    expect(pre.headers.get('access-control-allow-origin')).toBe('https://localhost:3000');
    expect(pre.headers.get('access-control-allow-headers')).toBe('authorization,content-type,x-target-url');
    expect(pre.headers.get('access-control-allow-private-network')).toBe('true');
  });

  it('forwards method, path, query, body and auth, and replaces upstream CORS/cookies', async () => {
    const { proxy, upstream, logs } = await setup();
    const res = await fetch(`${proxy.url}/proxy`, {
      method: 'POST',
      headers: {
        Origin: 'http://localhost:3000',
        'x-target-url': `${upstream.url}/models?key=${SECRET}`,
        Authorization: `Bearer ${SECRET}`,
        'x-api-key': SECRET,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ hello: 'world' }),
    });
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({ data: [{ id: 'm1' }] });
    expect(res.headers.get('access-control-allow-origin')).toBe('http://localhost:3000');
    expect(res.headers.get('set-cookie')).toBeNull();

    const seen = upstream.requests[0];
    expect(seen).toMatchObject({ method: 'POST', url: `/models?key=${SECRET}`, body: '{"hello":"world"}' });
    expect(seen.headers.authorization).toBe(`Bearer ${SECRET}`);
    expect(seen.headers['x-api-key']).toBe(SECRET);
    expect(seen.headers['x-target-url']).toBeUndefined();
    expect(seen.headers.origin).toBeUndefined();

    // the log line exists but never contains the key (header or query string)
    expect(logs.some((l) => l.includes('/models') && l.includes('200'))).toBe(true);
    expect(logs.join('\n')).not.toContain(SECRET);
  });

  it('passes upstream errors through untouched (status + body)', async () => {
    const { proxy, upstream } = await setup();
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/nope` } });
    expect(res.status).toBe(401);
    expect(res.headers.get('x-proxy-error')).toBeNull();
    expect(await res.json()).toEqual({ error: { message: 'invalid key' } });
  });

  it('streams SSE incrementally', async () => {
    const { proxy, upstream } = await setup();
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/stream` } });
    expect(res.headers.get('content-type')).toBe('text/event-stream');
    const reader = res.body!.getReader();
    const dec = new TextDecoder();
    const arrivals: Array<{ t: number; text: string }> = [];
    const t0 = Date.now();
    for (;;) {
      const { value, done } = await reader.read();
      if (done) break;
      arrivals.push({ t: Date.now() - t0, text: dec.decode(value) });
    }
    const all = arrivals.map((a) => a.text).join('');
    expect(all).toBe('data: a\n\ndata: b\n\ndata: c\n\ndata: [DONE]\n\n');
    // chunks arrived in several reads, not one buffered blob
    expect(arrivals.length).toBeGreaterThan(1);
    expect(arrivals[0].text).toContain('data: a');
    expect(arrivals[0].t).toBeLessThan(arrivals.at(-1)!.t);
  });

  it('aborts the upstream request when the client cancels', async () => {
    const { proxy, upstream, logs } = await setup();
    const ctrl = new AbortController();
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/hang` }, signal: ctrl.signal });
    const reader = res.body!.getReader();
    const first = await reader.read();
    expect(new TextDecoder().decode(first.value)).toContain('first');
    ctrl.abort();
    await expect(
      Promise.race([upstream.aborted.then(() => 'aborted'), new Promise((r) => setTimeout(() => r('timeout'), 2000))]),
    ).resolves.toBe('aborted');
    await new Promise((r) => setTimeout(r, 20));
    expect(logs.some((l) => l.includes('/hang') && l.includes('aborted'))).toBe(true);
  });

  it('rejects bad targets, foreign origins, oversized bodies and self-loops', async () => {
    const { proxy, upstream } = await setup({ maxBodyBytes: 10 });
    const bad = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': 'file:///etc/passwd' } });
    expect(bad.status).toBe(400);
    expect(bad.headers.get('x-proxy-error')).toBe('invalid_target');
    const missing = await fetch(`${proxy.url}/proxy`);
    expect(missing.status).toBe(400);

    const evil = await fetch(`${proxy.url}/proxy`, { headers: { Origin: 'https://evil.example', 'x-target-url': `${upstream.url}/models` } });
    expect(evil.status).toBe(403);
    expect(evil.headers.get('x-proxy-error')).toBe('origin_not_allowed');
    expect(evil.headers.get('access-control-allow-origin')).toBeNull();

    const big = await fetch(`${proxy.url}/proxy`, { method: 'POST', headers: { 'x-target-url': `${upstream.url}/models` }, body: 'x'.repeat(100) });
    expect(big.status).toBe(413);

    const loop = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${proxy.url}/proxy` } });
    expect(loop.status).toBe(400);

    const notFound = await fetch(`${proxy.url}/other`);
    expect(notFound.status).toBe(404);
    expect(upstream.requests).toHaveLength(0);
  });

  it('enforces the optional upstream host allow-list', async () => {
    const { proxy, upstream } = await setup({ allowedHosts: ['api.openai.com'] });
    const res = await fetch(`${proxy.url}/proxy`, { headers: { 'x-target-url': `${upstream.url}/models` } });
    expect(res.status).toBe(400);
    expect(res.headers.get('x-proxy-error')).toBe('host_not_allowed');
  });

  it('reports unreachable upstreams (502) and header timeouts (504) without leaking keys', async () => {
    const { proxy, logs } = await setup();
    const res = await fetch(`${proxy.url}/proxy`, {
      headers: { 'x-target-url': `http://127.0.0.1:1/v1/models?key=${SECRET}`, Authorization: `Bearer ${SECRET}` },
    });
    expect(res.status).toBe(502);
    expect(res.headers.get('x-proxy-error')).toBe('upstream_unreachable');
    const body = await res.text();
    expect(body).not.toContain(SECRET);
    expect(logs.join('\n')).not.toContain(SECRET);

    const slow = await setup({ upstreamTimeoutMs: 50 });
    const t = await fetch(`${slow.proxy.url}/proxy`, { headers: { 'x-target-url': `${slow.upstream.url}/slow-headers` } });
    expect(t.status).toBe(504);
    expect(t.headers.get('x-proxy-error')).toBe('upstream_timeout');
  });

  it('works end-to-end with a provider using the proxied fetch', async () => {
    const { proxy, upstream } = await setup();
    const provider = new OpenAICompatibleProvider(
      { id: 'x', name: 'x', kind: 'openai-compatible', baseUrl: `${upstream.url}/v1`, apiKey: SECRET, model: 'm1', connectionMode: 'proxy' },
      createProxiedFetch(proxy.url),
    );
    expect(await provider.complete({ messages: [{ role: 'user', content: 'hi' }] })).toBe('经代理流式');
    expect(upstream.requests[0].headers.authorization).toBe(`Bearer ${SECRET}`);
    expect(JSON.parse(upstream.requests[0].body)).toMatchObject({ model: 'm1', stream: true });
  });

  it('allows any origin only when configured with *', async () => {
    const { proxy, upstream } = await setup({ allowedOrigins: ['*'] });
    const res = await fetch(`${proxy.url}/proxy`, { headers: { Origin: 'https://word.office.com', 'x-target-url': `${upstream.url}/models` } });
    expect(res.status).toBe(200);
    expect(res.headers.get('access-control-allow-origin')).toBe('https://word.office.com');
  });
});
