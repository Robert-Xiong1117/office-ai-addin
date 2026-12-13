// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { DocumentAssistant } from '../src/core/assistant';
import { buildChatMessages, ChatController, renderUserTurn, textForApply } from '../src/core/chat';
import { ConversationStore, type ChatTurn } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage } from '../src/providers/configStore';
import type { ChatRequest, ProviderConfig, StreamChunk } from '../src/providers/types';
import { FakeProvider } from './fakeProvider';

const DOC = '标题\n这是一段需要润色的文字。\n结尾段落。';

function setup(script?: (req: ChatRequest) => StreamChunk[] | Promise<StreamChunk[]>, configOver: Partial<ProviderConfig> = {}) {
  const doc = new MockDocumentAdapter(DOC);
  const config: ProviderConfig = { id: 'c1', name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'http://x', apiKey: '', model: 'deepseek-chat', ...configOver };
  const provider = new FakeProvider(script, config);
  const store = new ConversationStore(new MemoryStorage());
  let connected = true;
  const assistant = new DocumentAssistant(doc, () => provider);
  const chat = new ChatController({ store, assistant, resolveConnector: () => (connected ? { provider, config } : undefined) });
  return { doc, provider, store, chat, config, disconnect: () => (connected = false) };
}

const text = (t: string): StreamChunk => ({ type: 'text', text: t });

describe('ChatController', () => {
  it('runs a multi-turn conversation, recording connector/model and keeping history', async () => {
    let n = 0;
    const { chat, store, provider } = setup(() => [text(`回答${++n}`), { type: 'done', usage: { inputTokens: 3, outputTokens: 2 } }]);
    const first = await chat.send('你好');
    expect(first).toMatchObject({ role: 'assistant', content: '回答1', status: 'done', connectorName: 'DeepSeek', model: 'deepseek-chat', usage: { inputTokens: 3, outputTokens: 2 } });
    await chat.send('继续');
    const conv = store.getActive()!;
    expect(conv.title).toBe('你好');
    expect(conv.messages.map((m) => `${m.role}:${m.content}`)).toEqual(['user:你好', 'assistant:回答1', 'user:继续', 'assistant:回答2']);
    expect(provider.requests[1].messages).toEqual([
      { role: 'user', content: '你好' },
      { role: 'assistant', content: '回答1' },
      { role: 'user', content: '继续' },
    ]);
    expect(provider.requests[1].systemPrompt).toContain('多轮对话');
    expect(chat.isBusy()).toBe(false);
  });

  it('sends attachments as tagged context and stores them on the user turn', async () => {
    const { chat, doc, store, provider } = setup();
    doc.selectText('这是一段需要润色的文字。');
    const sel = await chat.captureAttachment('selection');
    const full = await chat.captureAttachment('document');
    expect(sel).toMatchObject({ kind: 'selection', chars: 12 });
    expect(full).toMatchObject({ kind: 'document', chars: DOC.length, truncated: false });
    await chat.send('这段话的问题是什么？', [sel, full]);
    const sent = provider.requests[0].messages[0].content;
    expect(sent).toContain('<selection>\n这是一段需要润色的文字。\n</selection>');
    expect(sent).toContain(`<document>\n${DOC}\n</document>`);
    expect(sent).toMatch(/【指令】\n这段话的问题是什么？$/);
    expect(store.getActive()!.messages[0].attachments).toHaveLength(2);

    doc.select(0, 0);
    await expect(chat.captureAttachment('selection')).rejects.toThrow('当前没有选中文本');
  });

  it('runs quick actions as chat turns with the action prompt and suggested apply mode', async () => {
    const { chat, doc, store, provider } = setup(() => [text('润色后的文字。')]);
    doc.selectText('这是一段需要润色的文字。');
    const reply = await chat.runAction('polish');
    const [user, ai] = store.getActive()!.messages;
    expect(user).toMatchObject({ role: 'user', content: '润色', actionId: 'polish' });
    expect(user.attachments?.[0]).toMatchObject({ kind: 'selection', before: '标题\n' });
    expect(provider.requests[0].messages[0].content).toContain('请润色【选中文本】');
    expect(provider.requests[0].systemPrompt).toContain('只输出可直接写回文档的结果');
    expect(ai).toMatchObject({ actionId: 'polish', suggestedApply: 'replace' });

    await chat.apply(reply!, 'replace');
    expect(doc.getState().text).toBe('标题\n润色后的文字。\n结尾段落。');

    doc.selectText('润色后的文字。');
    await chat.runAction('translate', { targetLanguage: '日文' });
    expect(store.getActive()!.messages.at(-2)?.content).toBe('翻译 → 日文');
    doc.select(0, 0);
    await expect(chat.runAction('review')).rejects.toThrow('请先在文档中选中文本');
    // summarize falls back to the whole document
    await chat.runAction('summarize');
    expect(store.getActive()!.messages.at(-2)?.attachments?.[0].kind).toBe('document');
  });

  it('stops generation keeping partial output, then regenerates', async () => {
    let release!: () => void;
    const gate = new Promise<void>((r) => (release = r));
    let call = 0;
    const { chat, store } = setup(async () => {
      call++;
      if (call === 1) {
        return [text('部分'), ...(await gate.then(() => [text('不应出现')]))];
      }
      return [text('新的回答')];
    });
    // FakeProvider awaits the whole script before yielding, so stop before release
    const p = chat.send('写一首诗');
    await Promise.resolve();
    expect(chat.isBusy()).toBe(true);
    await expect(chat.send('并发')).rejects.toThrow('正在生成中');
    chat.stop();
    release();
    const stopped = await p;
    expect(stopped?.status).toBe('aborted');
    expect(chat.isBusy()).toBe(false);

    const convId = store.getActive()!.id;
    const again = await chat.regenerate(convId, stopped!.id);
    expect(again).toMatchObject({ content: '新的回答', status: 'done' });
    expect(store.getActive()!.messages).toHaveLength(2);
  });

  it('records provider errors with a proxy hint, and retry works', async () => {
    let fail = true;
    const { chat, store } = setup(() => (fail ? [{ type: 'error', error: 'Network error: Failed to fetch' }] : [text('好了')]));
    const err = await chat.send('hi');
    expect(err?.status).toBe('error');
    expect(err?.error).toContain('经本地代理');
    fail = false;
    const ok = await chat.regenerate(store.getActive()!.id, err!.id);
    expect(ok?.content).toBe('好了');
  });

  it('requires an enabled connector and input', async () => {
    const { chat, disconnect, store } = setup();
    await expect(chat.send('   ')).rejects.toThrow('请输入内容');
    disconnect();
    await expect(chat.send('hi')).rejects.toThrow('连接器');
    expect(store.getActive()?.messages ?? []).toEqual([]);
  });
});

describe('chat message building', () => {
  const turn = (over: Partial<ChatTurn>): ChatTurn => ({ id: Math.random().toString(), role: 'user', content: '', createdAt: 0, ...over });

  it('skips failed turns, windows history and shortens old attachments', () => {
    const big = 'x'.repeat(5000);
    const turns = [
      turn({ content: 'q1', attachments: [{ id: 'a', kind: 'document', text: big, chars: big.length }] }),
      turn({ role: 'assistant', content: 'a1', status: 'done' }),
      turn({ content: 'q2' }),
      turn({ role: 'assistant', content: '', status: 'error', error: 'boom' }),
      turn({ content: 'q3', attachments: [{ id: 'b', kind: 'selection', text: big, chars: big.length }] }),
    ];
    const msgs = buildChatMessages(turns, { historyAttachmentChars: 100 });
    expect(msgs.map((m) => m.role)).toEqual(['user', 'assistant', 'user', 'user']);
    expect(msgs[0].content.length).toBeLessThan(300);
    expect(msgs[3].content).toContain(big); // latest attachment kept in full

    const windowed = buildChatMessages(turns, { maxHistoryMessages: 3 });
    expect(windowed[0].role).toBe('user');
    expect(windowed).toHaveLength(2);
  });

  it('renders prompt vs content and plain-text apply output', () => {
    expect(renderUserTurn(turn({ content: '润色', prompt: 'INSTR' }))).toBe('INSTR');
    expect(textForApply({ content: '```\n纯文本\n```', actionId: 'polish' })).toBe('纯文本');
    expect(textForApply({ content: '## 标题\n- **要点**' })).toBe('标题\n• 要点');
  });
});
