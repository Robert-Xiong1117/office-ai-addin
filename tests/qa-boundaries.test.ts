// @vitest-environment node
import { expect, it } from 'vitest';
import { SSEParser, readSSE } from '../src/providers/sse';
import { ProviderConfigStore, MemoryStorage, STORAGE_KEY } from '../src/providers/configStore';
import { ConversationStore, CONVERSATIONS_KEY } from '../src/core/conversations';
import { fetchModels } from '../src/providers/connectivity';
import type { ProviderConfig } from '../src/providers/types';
import { MockDocumentAdapter } from '../src/office/mock';
import { renderMarkdownToHtml } from '../src/core/markdown';
import { WordDocumentAdapter, type WordRunner } from '../src/office/word';
import { FakeWordDoc } from './fakeWord';

const config: ProviderConfig = { id: 'x', name: 'x', kind: 'openai-compatible', baseUrl: 'http://localhost/v1', model: 'm', apiKey: '' };
it('renders pathological nested Markdown without stack exhaustion or HTML injection', () => {
  const html = renderMarkdownToHtml('> '.repeat(10000) + '<img src=x onerror=alert(1)>');
  expect(html).toContain('&lt;img'); expect(html).not.toContain('<img');
  expect((html.match(/<blockquote>/g) ?? []).length).toBe(64);
});
it('preserves multiline event and event name across every CRLF boundary', () => {
  const raw = 'event: delta\r\ndata: one\r\ndata: two\r\n\r\n';
  for (let i = 1; i < raw.length; i++) {
    const parser = new SSEParser();
    expect([...parser.feed(raw.slice(0, i)), ...parser.feed(raw.slice(i)), ...parser.end()]).toEqual([{ event: 'delta', data: 'one\ntwo' }]);
  }
});
it('cancels the body when a consumer stops at DONE', async () => {
  let cancelled = false;
  const body = new ReadableStream<Uint8Array>({ start(c) { c.enqueue(new TextEncoder().encode('data: [DONE]\n\n')); }, cancel() { cancelled = true; } });
  for await (const _ of readSSE(body)) break;
  expect(cancelled).toBe(true);
});
it('degrades unavailable and full storage to usable memory including notifications and clear', () => {
  const broken = { getItem() { throw new Error('denied'); }, setItem() { throw new Error('quota'); }, removeItem() { throw new Error('denied'); } };
  const providers = new ProviderConfigStore(broken); let notified = false;
  providers.subscribe(() => { notified = true; }); providers.upsert(config);
  expect(providers.getActive()?.id).toBe('x'); expect(notified).toBe(true); providers.clear();
  const conversations = new ConversationStore(broken); conversations.create('works'); expect(conversations.list()).toHaveLength(1); conversations.clearAll();
});
it('filters structurally corrupt persisted providers and messages before rendering', () => {
  const storage = new MemoryStorage();
  storage.setItem(STORAGE_KEY, JSON.stringify({ providers: [{ id: 'x', kind: 'gemini' }, { ...config, models: {} }] }));
  expect(new ProviderConfigStore(storage).list()).toEqual([]);
  storage.setItem(CONVERSATIONS_KEY, JSON.stringify({ conversations: [{ id: 'c', messages: [{ id: 'm', role: 'assistant', content: {} }] }] }));
  expect(new ConversationStore(storage).list()[0].messages).toEqual([]);
  storage.setItem(CONVERSATIONS_KEY, JSON.stringify({ conversations: [{ id: 'c', messages: [{ id: 'm', role: 'assistant', content: 'valid', connectorName: {} }, { id: 'u', role: 'user', content: 'text', attachments: {} }] }] }));
  expect(new ConversationStore(storage).list()[0].messages).toEqual([]);
  storage.setItem(STORAGE_KEY, JSON.stringify({ providers: [config], statuses: { x: { state: 'ok', message: {} } } }));
  expect(new ProviderConfigStore(storage).getStatus('x')).toEqual({ state: 'untested' });
});
it.each(['openai-compatible', 'anthropic', 'gemini', 'ollama'] as const)('returns a classified error for malformed %s model lists', async (kind) => {
  expect(await fetchModels({ ...config, kind, apiKey: 'fake' }, { fetchImpl: async () => new Response('{"data":{},"models":{}}') })).toMatchObject({ ok: false, kind: 'bad_request' });
});

it('honours an already aborted probe signal before issuing I/O', async () => {
  const ctrl = new AbortController(); ctrl.abort();
  expect(await fetchModels(config, { signal: ctrl.signal, fetchImpl: async (_url, init) => {
    expect(init?.signal?.aborted).toBe(true);
    throw new DOMException('cancelled', 'AbortError');
  } })).toMatchObject({ ok: false, message: '已取消' });
});

it.each(['null', '"invalid"', '123'])('rejects non-list JSON %s from a model endpoint', async (body) => {
  expect(await fetchModels(config, { fetchImpl: async () => new Response(body) })).toMatchObject({ ok: false, kind: 'bad_request' });
});

it('matches Word paragraph insertion for long text, special characters, CRLF and empty selections', async () => {
  const mock = new MockDocumentAdapter('A\nB');
  const fake = new FakeWordDoc('A\nB', 0, 0);
  const word = new WordDocumentAdapter({ run: fake.run as unknown as WordRunner });
  const text = '中文<&>\r\n' + 'x'.repeat(20000);
  await mock.insertAfterSelection(text); await word.insertAfterSelection(text);
  expect(await mock.getDocumentText()).toBe(await word.getDocumentText());
});

it('notifies selection observers after document writes and edits', async () => {
  const doc = new MockDocumentAdapter('first\nsecond');
  const selections: string[] = [];
  doc.onSelectionChanged(() => { void doc.getSelectedText().then((s) => selections.push(s)); });
  doc.select(0, 5);
  await doc.replaceSelection('中文<&>' + 'x'.repeat(20000));
  expect(await doc.getSelectedText()).toBe('');
  expect(selections.at(-1)).toBe('');
  doc.select(0, 2);
  await doc.insertAfterSelection('line1\nline2');
  expect(selections.at(-1)).toBe('');
  doc.select(0, 4); doc.setText('a'); await Promise.resolve();
  expect(selections.at(-1)).toBe('a');
  doc.select(0, 0);
  await expect(doc.addComment('x')).rejects.toThrow('选中');
});
