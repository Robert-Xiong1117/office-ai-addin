// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { AnthropicProvider, ANTHROPIC_VERSION } from '../src/providers/anthropic';
import { GeminiProvider } from '../src/providers/gemini';
import { OpenAICompatibleProvider } from '../src/providers/openai';
import type { ProviderConfig, StreamChunk } from '../src/providers/types';
import { chop, openAIStream, recordingFetch, sse, streamResponse } from './helpers';

const base = (over: Partial<ProviderConfig>): ProviderConfig => ({
  id: 'p1',
  name: 'test',
  kind: 'openai-compatible',
  baseUrl: 'https://api.example.com/v1/',
  apiKey: 'sk-test',
  model: 'm1',
  ...over,
});

async function collect(it: AsyncIterable<StreamChunk>) {
  const out: StreamChunk[] = [];
  for await (const c of it) out.push(c);
  return out;
}

const textOf = (chunks: StreamChunk[]) =>
  chunks.filter((c): c is Extract<StreamChunk, { type: 'text' }> => c.type === 'text').map((c) => c.text).join('');

describe('OpenAICompatibleProvider', () => {
  it('builds a chat/completions streaming request', () => {
    const p = new OpenAICompatibleProvider(base({ systemPrompt: 'SYS', temperature: 0.3, maxTokens: 100, extraHeaders: { 'X-Title': 'addin' } }));
    const spec = p.buildRequest({ messages: [{ role: 'user', content: 'hi' }] });
    expect(spec.url).toBe('https://api.example.com/v1/chat/completions');
    expect(spec.headers.Authorization).toBe('Bearer sk-test');
    expect(spec.headers['X-Title']).toBe('addin');
    expect(spec.body).toEqual({
      model: 'm1',
      stream: true,
      temperature: 0.3,
      max_tokens: 100,
      messages: [
        { role: 'system', content: 'SYS' },
        { role: 'user', content: 'hi' },
      ],
    });
  });

  it('omits Authorization when no key (Ollama) and lets request override system/temperature', () => {
    const p = new OpenAICompatibleProvider(base({ apiKey: '', systemPrompt: 'A', temperature: 1 }));
    const spec = p.buildRequest({ messages: [], systemPrompt: 'B', temperature: 0 });
    expect(spec.headers.Authorization).toBeUndefined();
    expect((spec.body as any).messages[0]).toEqual({ role: 'system', content: 'B' });
    expect((spec.body as any).temperature).toBe(0);
  });

  it('streams deltas and reports finish reason + usage', async () => {
    const raw =
      openAIStream(['Hel', 'lo', ' 世界']).replace('data: [DONE]', `data: ${JSON.stringify({ choices: [], usage: { prompt_tokens: 5, completion_tokens: 3 } })}\n\ndata: [DONE]`);
    const { fetchImpl, calls } = recordingFetch(() => streamResponse(chop(raw, 11)));
    const p = new OpenAICompatibleProvider(base({}), fetchImpl);
    const chunks = await collect(p.stream({ messages: [{ role: 'user', content: 'x' }] }));
    expect(textOf(chunks)).toBe('Hello 世界');
    expect(chunks.at(-1)).toEqual({ type: 'done', finishReason: 'stop', usage: { inputTokens: 5, outputTokens: 3 } });
    expect(calls[0].init.method).toBe('POST');
  });

  it('turns HTTP errors into an error chunk with the vendor message', async () => {
    const { fetchImpl } = recordingFetch(
      () => new Response(JSON.stringify({ error: { message: 'Invalid API key' } }), { status: 401 }),
    );
    const chunks = await collect(new OpenAICompatibleProvider(base({}), fetchImpl).stream({ messages: [] }));
    expect(chunks).toEqual([{ type: 'error', error: 'HTTP 401: Invalid API key' }]);
  });

  it('complete() concatenates and throws on error', async () => {
    const ok = recordingFetch(() => streamResponse([openAIStream(['a', 'b'])]));
    expect(await new OpenAICompatibleProvider(base({}), ok.fetchImpl).complete({ messages: [] })).toBe('ab');
    const bad = recordingFetch(() => new Response('boom', { status: 500 }));
    await expect(new OpenAICompatibleProvider(base({}), bad.fetchImpl).complete({ messages: [] })).rejects.toThrow('HTTP 500: boom');
  });

  it('stops silently when aborted', async () => {
    const ctrl = new AbortController();
    const fetchImpl = async (_u: string, init?: RequestInit) => {
      const signal = init?.signal;
      return new Promise<Response>((_, reject) => {
        signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError')));
      });
    };
    const p = new OpenAICompatibleProvider(base({}), fetchImpl);
    const pending = collect(p.stream({ messages: [], signal: ctrl.signal }));
    ctrl.abort();
    expect(await pending).toEqual([]);
  });

  it('reports network failures', async () => {
    const p = new OpenAICompatibleProvider(base({}), async () => {
      throw new TypeError('Failed to fetch');
    });
    expect(await collect(p.stream({ messages: [] }))).toEqual([{ type: 'error', error: 'Network error: Failed to fetch' }]);
  });
});

describe('AnthropicProvider', () => {
  const cfg = base({ kind: 'anthropic', baseUrl: 'https://api.anthropic.com', model: 'claude-x', systemPrompt: 'SYS' });

  it('builds a Messages API request with top-level system and merged turns', () => {
    const spec = new AnthropicProvider(cfg).buildRequest({
      messages: [
        { role: 'system', content: 'EXTRA' },
        { role: 'user', content: 'a' },
        { role: 'user', content: 'b' },
        { role: 'assistant', content: 'c' },
      ],
      temperature: 0.2,
    });
    expect(spec.url).toBe('https://api.anthropic.com/v1/messages');
    expect(spec.headers['x-api-key']).toBe('sk-test');
    expect(spec.headers['anthropic-version']).toBe(ANTHROPIC_VERSION);
    expect(spec.headers['anthropic-dangerous-direct-browser-access']).toBe('true');
    expect(spec.body).toEqual({
      model: 'claude-x',
      max_tokens: 4096,
      stream: true,
      temperature: 0.2,
      system: 'SYS\n\nEXTRA',
      messages: [
        { role: 'user', content: 'a\n\nb' },
        { role: 'assistant', content: 'c' },
      ],
    });
  });

  it('accepts a base URL already ending in /v1', () => {
    expect(new AnthropicProvider({ ...cfg, baseUrl: 'https://proxy.local/v1/' }).buildRequest({ messages: [] }).url).toBe(
      'https://proxy.local/v1/messages',
    );
  });

  it('parses the event stream', async () => {
    const events = [
      { type: 'message_start', message: { usage: { input_tokens: 12 } } },
      { type: 'content_block_start', index: 0, content_block: { type: 'text', text: '' } },
      { type: 'ping' },
      { type: 'content_block_delta', index: 0, delta: { type: 'text_delta', text: '你好' } },
      { type: 'content_block_delta', index: 0, delta: { type: 'text_delta', text: '，Claude' } },
      { type: 'content_block_stop', index: 0 },
      { type: 'message_delta', delta: { stop_reason: 'end_turn' }, usage: { output_tokens: 4 } },
      { type: 'message_stop' },
    ];
    const raw = sse(events, events.map((e) => e.type));
    const { fetchImpl } = recordingFetch(() => streamResponse(chop(raw, 13)));
    const chunks = await collect(new AnthropicProvider(cfg, fetchImpl).stream({ messages: [{ role: 'user', content: 'x' }] }));
    expect(textOf(chunks)).toBe('你好，Claude');
    expect(chunks.at(-1)).toEqual({ type: 'done', finishReason: 'end_turn', usage: { inputTokens: 12, outputTokens: 4 } });
  });

  it('surfaces in-stream errors', async () => {
    const raw = sse([{ type: 'error', error: { type: 'overloaded_error', message: 'Overloaded' } }], ['error']);
    const { fetchImpl } = recordingFetch(() => streamResponse([raw]));
    const chunks = await collect(new AnthropicProvider(cfg, fetchImpl).stream({ messages: [] }));
    expect(chunks).toEqual([{ type: 'error', error: 'Overloaded' }]);
  });
});

describe('GeminiProvider', () => {
  const cfg = base({ kind: 'gemini', baseUrl: 'https://generativelanguage.googleapis.com/v1beta', model: 'models/gemini-2.5-flash', apiKey: 'g-key' });

  it('builds a streamGenerateContent request with systemInstruction and model role mapping', () => {
    const spec = new GeminiProvider({ ...cfg, systemPrompt: 'SYS', temperature: 0.5, maxTokens: 256 }).buildRequest({
      messages: [
        { role: 'user', content: 'q1' },
        { role: 'assistant', content: 'a1' },
        { role: 'user', content: 'q2' },
      ],
    });
    expect(spec.url).toBe(
      'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:streamGenerateContent?alt=sse',
    );
    expect(spec.url).not.toContain('g-key');
    expect(spec.headers['x-goog-api-key']).toBe('g-key');
    expect(spec.body).toEqual({
      contents: [
        { role: 'user', parts: [{ text: 'q1' }] },
        { role: 'model', parts: [{ text: 'a1' }] },
        { role: 'user', parts: [{ text: 'q2' }] },
      ],
      systemInstruction: { parts: [{ text: 'SYS' }] },
      generationConfig: { temperature: 0.5, maxOutputTokens: 256 },
    });
  });

  it('parses streamed candidates, skipping thought parts', async () => {
    const raw = sse([
      { candidates: [{ content: { role: 'model', parts: [{ text: 'thinking…', thought: true }] } }] },
      { candidates: [{ content: { role: 'model', parts: [{ text: 'Hello ' }] } }] },
      {
        candidates: [{ content: { role: 'model', parts: [{ text: 'Gemini' }] }, finishReason: 'STOP' }],
        usageMetadata: { promptTokenCount: 7, candidatesTokenCount: 2 },
      },
    ]);
    const { fetchImpl } = recordingFetch(() => streamResponse(chop(raw, 9)));
    const chunks = await collect(new GeminiProvider(cfg, fetchImpl).stream({ messages: [{ role: 'user', content: 'x' }] }));
    expect(textOf(chunks)).toBe('Hello Gemini');
    expect(chunks.at(-1)).toEqual({ type: 'done', finishReason: 'STOP', usage: { inputTokens: 7, outputTokens: 2 } });
  });

  it('reports blocked prompts', async () => {
    const raw = sse([{ promptFeedback: { blockReason: 'SAFETY' } }]);
    const { fetchImpl } = recordingFetch(() => streamResponse([raw]));
    const chunks = await collect(new GeminiProvider(cfg, fetchImpl).stream({ messages: [] }));
    expect(chunks).toEqual([{ type: 'error', error: 'Blocked by Gemini: SAFETY' }]);
  });
});
