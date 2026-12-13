// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { readSSE, SSEParser } from '../src/providers/sse';
import { chop, streamResponse } from './helpers';

describe('SSEParser', () => {
  it('parses events split across arbitrary chunk boundaries', () => {
    const p = new SSEParser();
    const raw = 'event: a\ndata: {"x":1}\n\n: keepalive\n\ndata: line1\ndata: line2\n\n';
    const events = chop(raw, 3).flatMap((c) => p.feed(c));
    expect(events).toEqual([
      { event: 'a', data: '{"x":1}' },
      { data: 'line1\nline2' },
    ]);
  });

  it('handles CRLF line endings and flushes on end()', () => {
    const p = new SSEParser();
    expect(p.feed('data: one\r\n\r\ndata: two')).toEqual([{ data: 'one' }]);
    expect(p.end()).toEqual([{ data: 'two' }]);
  });

  it('treats bare JSON lines as NDJSON events', () => {
    const p = new SSEParser();
    expect(p.feed('{"a":1}\n{"b":2}\n')).toEqual([{ data: '{"a":1}' }, { data: '{"b":2}' }]);
  });
});

describe('readSSE', () => {
  it('reads events from a fetch body stream', async () => {
    const res = streamResponse(chop('data: 你好\n\ndata: 世界\n\n', 5));
    const out: string[] = [];
    for await (const ev of readSSE(res.body!)) out.push(ev.data);
    expect(out).toEqual(['你好', '世界']);
  });
});

describe('readSSE abort', () => {
  it('cancels a pending read when aborted, even if the body never closes', async () => {
    let cancelled = false;
    const body = new ReadableStream<Uint8Array>({
      start(c) {
        c.enqueue(new TextEncoder().encode('data: one\n\n'));
      },
      cancel() {
        cancelled = true;
      },
    });
    const ctrl = new AbortController();
    const seen: string[] = [];
    const done = (async () => {
      for await (const ev of readSSE(body, ctrl.signal)) seen.push(ev.data);
    })();
    await new Promise((r) => setTimeout(r, 10));
    ctrl.abort();
    await done;
    expect(seen).toEqual(['one']);
    expect(cancelled).toBe(true);
  });
});
