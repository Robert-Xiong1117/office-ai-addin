import http from 'node:http';
import type { AddressInfo } from 'node:net';

export const MOCK_TEXT = '**模拟回复**\n\n<img src=x onerror=alert(1)>\n[x](javascript:alert(1))\n<svg onload=alert(1)>\n\n```html\n</code><script>alert(1)</script>\n```\n\n已完成文档建议。';

/** Local-only fixture shared by real HTTP integration tests and manual browser QA. */
export async function startMockUpstream(port = 0) {
  const requests: Array<{ url: string; headers: http.IncomingHttpHeaders; body: any }> = [];
  let aborted = 0;
  const server = http.createServer(async (req, res) => {
    let raw = '';
    for await (const chunk of req) raw += chunk;
    const url = req.url ?? '/';
    const body = raw ? JSON.parse(raw) : {};
    requests.push({ url, headers: req.headers, body });
    if (url.includes('/redirect')) { res.writeHead(302, { Location: `http://localhost:${(server.address() as AddressInfo).port}/openai/v1/models` }); res.end(); return; }
    if (url.includes('/401') || url.includes('/404')) {
      res.writeHead(url.includes('/401') ? 401 : 404, { 'Content-Type': 'application/json' });
      res.end(JSON.stringify({ error: { message: 'mock failure' } })); return;
    }
    if (url.includes('/slow-headers')) return;
    if (url.includes('/slow-body')) { res.writeHead(200, { 'Content-Type': 'application/json' }); res.flushHeaders(); return; }
    if (url.includes('/large')) { res.end('x'.repeat(2 * 1024 * 1024)); return; }
    if (url.includes('/broken')) { res.writeHead(200, { 'Content-Type': 'text/event-stream', 'Content-Length': '10000' }); res.write('data: first\n\n'); setTimeout(() => res.destroy(), 20); return; }
    if (req.method === 'GET') {
      const data = url.includes('gemini') ? { models: [{ name: 'models/mock-model', supportedGenerationMethods: ['generateContent'] }] }
        : url.includes('ollama') ? { models: [{ name: 'mock-model' }] } : { data: [{ id: 'mock-model' }] };
      res.writeHead(200, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(data)); return;
    }
    if (body.stream === false) { res.end(JSON.stringify({ choices: [{ message: { content: 'ok' } }] })); return; }
    res.writeHead(200, { 'Content-Type': 'text/event-stream' });
    const slow = JSON.stringify(body).includes('SLOW');
    const parts = MOCK_TEXT.match(/.{1,20}|\n/g) ?? [];
    let i = 0;
    const timer = setInterval(() => {
      if (i >= parts.length) {
        if (url.includes('anthropic')) res.write('data: {"type":"message_stop"}\n\n');
        else if (!url.includes('gemini')) res.write('data: [DONE]\n\n');
        clearInterval(timer); res.end(); return;
      }
      const text = parts[i++];
      const data = url.includes('anthropic') ? { type: 'content_block_delta', delta: { type: 'text_delta', text } }
        : url.includes('gemini') ? { candidates: [{ content: { parts: [{ text }] } }] }
        : { choices: [{ delta: { content: text } }] };
      res.write(`data: ${JSON.stringify(data)}\r\n\r\n`);
    }, slow ? 300 : 15);
    res.on('close', () => { clearInterval(timer); if (!res.writableFinished) aborted++; });
  });
  await new Promise<void>((resolve) => server.listen(port, '127.0.0.1', resolve));
  return {
    url: `http://127.0.0.1:${(server.address() as AddressInfo).port}`, requests,
    get aborted() { return aborted; },
    close: () => new Promise<void>((resolve) => { server.closeAllConnections(); server.close(() => resolve()); }),
  };
}
