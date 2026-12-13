import { describe, expect, it } from 'vitest';
import { ActionRegistry, BUILTIN_ACTIONS } from '../src/core/actions';
import { AssistantError, DocumentAssistant } from '../src/core/assistant';
import { buildMessages, cleanModelOutput, renderContext } from '../src/core/prompt';
import { MockDocumentAdapter } from '../src/office/mock';
import { FakeProvider } from './fakeProvider';

const TEXT = '标题\n这是一段需要润色的文字，写的不太好。\n结尾段落。';

function setup(script?: ConstructorParameters<typeof FakeProvider>[0]) {
  const doc = new MockDocumentAdapter(TEXT);
  const provider = new FakeProvider(script);
  const assistant = new DocumentAssistant(doc, () => provider);
  return { doc, provider, assistant };
}

describe('prompt building', () => {
  it('renders selection with surroundings and document scope', () => {
    expect(renderContext({ scope: 'selection', selection: 'S', before: 'B', after: 'A' })).toBe(
      '<context_before>\nB\n</context_before>\n\n【选中文本】\n<selection>\nS\n</selection>\n\n<context_after>\nA\n</context_after>',
    );
    expect(renderContext({ scope: 'document', selection: '', document: 'D' })).toContain('<document>\nD\n</document>');
    expect(renderContext({ scope: 'none', selection: '' })).toBe('');
  });

  it('appends one user turn after history', () => {
    const msgs = buildMessages({
      instruction: 'do',
      context: { scope: 'none', selection: '' },
      history: [{ role: 'user', content: 'h' }, { role: 'assistant', content: 'r' }],
    });
    expect(msgs).toEqual([
      { role: 'user', content: 'h' },
      { role: 'assistant', content: 'r' },
      { role: 'user', content: 'do' },
    ]);
  });

  it('cleans fenced / quoted output', () => {
    expect(cleanModelOutput('```text\nHello\n```')).toBe('Hello');
    expect(cleanModelOutput('“你好”')).toBe('你好');
    expect(cleanModelOutput('He said "hi" ok')).toBe('He said "hi" ok');
  });

  it('every builtin action produces an instruction', () => {
    for (const a of BUILTIN_ACTIONS) expect(a.buildInstruction({ input: 'x', targetLanguage: '日文' }).length).toBeGreaterThan(5);
    expect(BUILTIN_ACTIONS.find((a) => a.id === 'translate')!.buildInstruction({ targetLanguage: '日文' })).toContain('日文');
  });

  it('action registry is extensible', () => {
    const r = new ActionRegistry([]);
    r.register({ ...BUILTIN_ACTIONS[0], id: 'mine' });
    expect(r.list().map((a) => a.id)).toEqual(['mine']);
    r.unregister('mine');
    expect(r.get('mine')).toBeUndefined();
  });
});

describe('DocumentAssistant', () => {
  it('runs polish on the selection with context and streams deltas', async () => {
    const { doc, provider, assistant } = setup(() => [
      { type: 'text', text: '这是一段' },
      { type: 'text', text: '经过润色的文字。' },
      { type: 'done', usage: { inputTokens: 10, outputTokens: 5 } },
    ]);
    doc.selectText('这是一段需要润色的文字，写的不太好。');
    const deltas: string[] = [];
    const r = await assistant.runAction('polish', {}, { onDelta: (_d, acc) => deltas.push(acc) });

    expect(r.status).toBe('done');
    expect(r.output).toBe('这是一段经过润色的文字。');
    expect(r.suggestedApply).toBe('replace');
    expect(r.usage).toEqual({ inputTokens: 10, outputTokens: 5 });
    expect(deltas).toEqual(['这是一段', '这是一段经过润色的文字。']);

    const req = provider.requests[0];
    expect(req.systemPrompt).toContain('Office');
    const user = req.messages.at(-1)!.content;
    expect(user).toContain('<selection>\n这是一段需要润色的文字，写的不太好。\n</selection>');
    expect(user).toContain('<context_before>\n标题\n</context_before>');
    expect(user).toContain('润色');

    // apply → replace in document
    await assistant.apply(r.output, r.suggestedApply);
    expect(doc.getState().text).toBe('标题\n这是一段经过润色的文字。\n结尾段落。');
  });

  it('requires a selection for selection-only actions', async () => {
    const { assistant } = setup();
    await expect(assistant.runAction('polish')).rejects.toThrow(AssistantError);
    await expect(assistant.runAction('custom', { input: '' })).rejects.toThrow('请输入指令');
    await expect(assistant.runAction('nope')).rejects.toThrow('未知动作');
  });

  it('summarize falls back to the whole document when nothing is selected', async () => {
    const { provider, assistant } = setup();
    const r = await assistant.runAction('summarize');
    expect(r.context.scope).toBe('document');
    expect(r.suggestedApply).toBe('insertAfter');
    expect(provider.requests[0].messages[0].content).toContain('<document>');
  });

  it('chat keeps compact history across turns', async () => {
    let n = 0;
    const { provider, assistant } = setup(() => [{ type: 'text', text: `answer${++n}` }, { type: 'done' }]);
    await assistant.chat('第一问', 'none');
    await assistant.chat('第二问', 'document');
    expect(assistant.getHistory()).toEqual([
      { role: 'user', content: '第一问' },
      { role: 'assistant', content: 'answer1' },
      { role: 'user', content: '第二问' },
      { role: 'assistant', content: 'answer2' },
    ]);
    const second = provider.requests[1].messages;
    expect(second).toHaveLength(3);
    expect(second[2].content).toContain('<document>');
    assistant.resetConversation();
    expect(assistant.getHistory()).toEqual([]);
  });

  it('reports provider errors without throwing and does not record history', async () => {
    const { assistant } = setup(() => [{ type: 'text', text: 'partial' }, { type: 'error', error: 'HTTP 429: rate limited' }]);
    const r = await assistant.chat('hi', 'none');
    expect(r).toMatchObject({ status: 'error', error: 'HTTP 429: rate limited', text: 'partial' });
    expect(assistant.getHistory()).toEqual([]);
  });

  it('supports cancellation', async () => {
    const ctrl = new AbortController();
    const { assistant } = setup(() => {
      ctrl.abort();
      return [{ type: 'text', text: 'never' }, { type: 'done' }];
    });
    const r = await assistant.chat('hi', 'none', { signal: ctrl.signal });
    expect(r.status).toBe('aborted');
    expect(r.text).toBe('');
  });

  it('applies insertAfter and comment modes, and validates', async () => {
    const { doc, assistant } = setup();
    doc.selectText('结尾段落。');
    await assistant.apply('批注内容', 'comment');
    expect(doc.getState().comments[0]).toMatchObject({ anchor: '结尾段落。', text: '批注内容' });
    await assistant.apply('追加段落', 'insertAfter');
    expect(doc.getState().text.endsWith('结尾段落。\n追加段落')).toBe(true);
    await expect(assistant.apply('  ', 'replace')).rejects.toThrow('没有可应用的内容');
  });

  it('errors clearly when no provider is configured', async () => {
    const assistant = new DocumentAssistant(new MockDocumentAdapter(), () => undefined);
    await expect(assistant.chat('hi', 'none')).rejects.toThrow('请先在设置中添加并选择一个模型');
  });
});
