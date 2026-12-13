// @vitest-environment node
import { describe, expect, it, vi } from 'vitest';
import { CONVERSATIONS_KEY, ConversationStore, DEFAULT_TITLE, deriveTitle } from '../src/core/conversations';
import { MemoryStorage } from '../src/providers/configStore';

function clock(start = 1000) {
  let t = start;
  return () => (t += 10);
}

describe('ConversationStore', () => {
  it('creates, switches, renames, clears and deletes conversations', () => {
    const store = new ConversationStore(new MemoryStorage(), { now: clock() });
    expect(store.getActive()).toBeUndefined();
    const a = store.ensureActive();
    expect(a.title).toBe(DEFAULT_TITLE);
    const b = store.create();
    expect(store.getActive()?.id).toBe(b.id);

    store.setActive(a.id);
    expect(store.getActive()?.id).toBe(a.id);
    expect(() => store.setActive('nope')).toThrow();

    store.appendMessage(a.id, { role: 'user', content: '请帮我总结这份季度报告的主要结论和风险点' });
    expect(store.get(a.id)?.title).toBe(deriveTitle('请帮我总结这份季度报告的主要结论和风险点'));
    expect(store.list()[0].id).toBe(a.id); // most recently updated first

    store.rename(a.id, '  Q3 报告  ');
    expect(store.get(a.id)).toMatchObject({ title: 'Q3 报告', customTitle: true });
    store.rename(a.id, '   '); // ignored
    expect(store.get(a.id)?.title).toBe('Q3 报告');

    store.clearMessages(a.id);
    expect(store.get(a.id)?.messages).toEqual([]);
    expect(store.get(a.id)?.title).toBe('Q3 报告'); // custom title survives

    store.remove(a.id);
    expect(store.get(a.id)).toBeUndefined();
    expect(store.getActive()?.id).toBe(b.id);
  });

  it('persists messages and restores them, marking interrupted streams as aborted', () => {
    const storage = new MemoryStorage();
    const store = new ConversationStore(storage, { now: clock() });
    const c = store.create();
    store.appendMessage(c.id, { role: 'user', content: 'hi', attachments: [{ id: 'x', kind: 'selection', text: 'abc', chars: 3 }] });
    const ai = store.appendMessage(c.id, { role: 'assistant', content: '', status: 'streaming', connectorName: 'DS', model: 'm' });
    store.updateMessage(c.id, ai.id, { content: 'partial' });

    const reloaded = new ConversationStore(storage);
    const conv = reloaded.getActive()!;
    expect(conv.id).toBe(c.id);
    expect(conv.messages[0].attachments?.[0].text).toBe('abc');
    expect(conv.messages[1]).toMatchObject({ content: 'partial', status: 'aborted', connectorName: 'DS' });
  });

  it('skips persistence for streaming updates until flushed', () => {
    const storage = new MemoryStorage();
    const setItem = vi.spyOn(storage, 'setItem');
    const store = new ConversationStore(storage);
    const c = store.create();
    const m = store.appendMessage(c.id, { role: 'assistant', content: '', status: 'streaming' });
    const writes = setItem.mock.calls.length;
    const listener = vi.fn();
    store.subscribe(listener);
    for (let i = 0; i < 5; i++) store.updateMessage(c.id, m.id, { content: 'x'.repeat(i) }, { persist: false });
    expect(setItem.mock.calls.length).toBe(writes);
    expect(listener).toHaveBeenCalledTimes(5);
    // snapshot identity changes so React re-renders
    const s1 = store.getState();
    store.updateMessage(c.id, m.id, { status: 'done' });
    expect(store.getState()).not.toBe(s1);
    expect(setItem.mock.calls.length).toBe(writes + 1);
  });

  it('truncates from a message (regenerate) and caps the number of conversations', () => {
    const store = new ConversationStore(new MemoryStorage(), { maxConversations: 3, now: clock() });
    const c = store.create();
    const u = store.appendMessage(c.id, { role: 'user', content: 'q' });
    const a = store.appendMessage(c.id, { role: 'assistant', content: 'a', status: 'done' });
    store.truncateFrom(c.id, a.id);
    expect(store.get(c.id)?.messages.map((m) => m.id)).toEqual([u.id]);
    for (let i = 0; i < 4; i++) store.create(`c${i}`);
    expect(store.list().map((x) => x.title)).toEqual(['c3', 'c2', 'c1']);
  });

  it('recovers from corrupt storage and survives quota errors by dropping oldest conversations', () => {
    const storage = new MemoryStorage();
    storage.setItem(CONVERSATIONS_KEY, '{oops');
    expect(new ConversationStore(storage).list()).toEqual([]);
    storage.setItem(CONVERSATIONS_KEY, JSON.stringify({ conversations: [{ id: 1 }, { id: 'ok', title: '', messages: [{ id: 'm', role: 'evil', content: 'x' }] }], activeId: 'gone' }));
    const s = new ConversationStore(storage);
    expect(s.list().map((c) => c.id)).toEqual(['ok']);
    expect(s.getActive()?.title).toBe(DEFAULT_TITLE);
    expect(s.getActive()?.messages).toEqual([]);

    let quota = 2;
    const limited = new MemoryStorage();
    const real = limited.setItem.bind(limited);
    limited.setItem = (k, v) => {
      if (JSON.parse(v).conversations.length > quota) throw new DOMException('full', 'QuotaExceededError');
      real(k, v);
    };
    const store = new ConversationStore(limited, { now: clock() });
    store.create('old');
    store.create('mid');
    store.create('new');
    expect(store.list()).toHaveLength(3); // in memory intact
    const persisted = JSON.parse(limited.getItem(CONVERSATIONS_KEY)!);
    expect(persisted.conversations.map((c: { title: string }) => c.title)).toEqual(['new', 'mid']);
    quota = 10;
  });
});
