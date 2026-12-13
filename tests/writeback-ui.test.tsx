import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { ConversationStore } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import type { DocumentCapabilities } from '../src/office/types';
import { MemoryStorage, ProviderConfigStore, type KeyValueStorage } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { PREF_KEYS, setPreferenceStorage } from '../src/ui/preferences';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

const DOC = '第一段。\n需要改进的句子。\n最后一段。';
let prefs: MemoryStorage;

beforeEach(() => {
  prefs = new MemoryStorage();
  setPreferenceStorage(prefs);
});
afterEach(() => {
  cleanup();
  setPreferenceStorage(undefined);
});

class NoTrackMock extends MockDocumentAdapter {
  override readonly capabilities: DocumentCapabilities = { ...new MockDocumentAdapter().capabilities, trackChanges: false };
}

function renderApp(opts: { adapter?: MockDocumentAdapter; answer?: string[] } = {}) {
  const adapter = opts.adapter ?? new MockDocumentAdapter(DOC);
  const store = new ProviderConfigStore(new MemoryStorage());
  store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test-123456', model: 'deepseek-chat' });
  const rec = recordingFetch(() => streamResponse([openAIStream(opts.answer ?? ['改进后', '的句子。'])]));
  render(<App adapter={adapter} hostInfo={{ host: 'mock', reason: 'test' }} store={store} conversations={new ConversationStore(new MemoryStorage())} fetchImpl={rec.fetchImpl} />);
  return { adapter, calls: rec.calls };
}

const trackSwitch = () => screen.getByRole('switch', { name: '修订模式写入' }) as HTMLInputElement;

async function polish(adapter: MockDocumentAdapter, needle = '需要改进的句子。') {
  await act(async () => {
    adapter.selectText(needle);
  });
  await waitFor(() => expect(screen.getByRole('button', { name: /\+ 选区（\d+ 字）/ })).toBeTruthy());
  fireEvent.click(screen.getByRole('button', { name: '润色' }));
  return waitFor(() => {
    const m = screen.getAllByTestId('message-assistant').at(-1)!;
    expect(within(m).getByRole('button', { name: '替换选区' })).toBeTruthy();
    return m;
  });
}

describe('track changes switch', () => {
  it('writes as tracked changes when on, persists the preference and lists revisions in the mock panel', async () => {
    const { adapter } = renderApp();
    expect(trackSwitch().checked).toBe(false);
    expect(trackSwitch().disabled).toBe(false);
    fireEvent.click(trackSwitch());
    expect(trackSwitch().checked).toBe(true);
    expect(prefs.getItem(PREF_KEYS.trackChanges)).toBe('true');

    const msg = await polish(adapter);
    fireEvent.click(within(msg).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(adapter.getState().text).toBe('第一段。\n改进后的句子。\n最后一段。'));
    expect(within(msg).getByRole('status').textContent).toContain('已以修订模式替换选区');
    expect(adapter.getState().revisions).toMatchObject([{ type: 'replace', deleted: '需要改进的句子。', inserted: '改进后的句子。' }]);

    const panel = await screen.findByTestId('mock-revisions');
    expect(panel.textContent).toContain('修订记录（1）');
    expect(panel.querySelector('del')?.textContent).toBe('需要改进的句子。');
    expect(panel.querySelector('ins')?.textContent).toBe('改进后的句子。');
    // clicking a revision selects its text
    fireEvent.click(within(panel).getByRole('button', { name: /替换/ }));
    expect(await adapter.getSelectedText()).toBe('改进后的句子。');
    fireEvent.click(within(panel).getByRole('button', { name: '清除记录' }));
    await waitFor(() => expect(screen.queryByTestId('mock-revisions')).toBeNull());
  });

  it('restores the saved preference and writes untracked when off', async () => {
    prefs.setItem(PREF_KEYS.trackChanges, 'true');
    const { adapter } = renderApp();
    expect(trackSwitch().checked).toBe(true);
    fireEvent.click(trackSwitch());
    const msg = await polish(adapter);
    fireEvent.click(within(msg).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(within(msg).getByRole('status').textContent).toBe('✓ 已替换选区'));
    expect(adapter.getState().revisions).toEqual([]);
  });

  it('is greyed out with a tooltip on hosts without track changes', () => {
    prefs.setItem(PREF_KEYS.trackChanges, 'true');
    renderApp({ adapter: new NoTrackMock(DOC) });
    expect(trackSwitch().disabled).toBe(true);
    expect(trackSwitch().checked).toBe(false);
    const label = trackSwitch().closest('label')!;
    expect(label.title).toMatch(/WordApi 1\.5/);
    expect(label.textContent).toContain('不支持');
  });

  it('keeps working when localStorage throws', () => {
    const broken: KeyValueStorage = {
      getItem: () => {
        throw new Error('SecurityError');
      },
      setItem: () => {
        throw new Error('QuotaExceeded');
      },
      removeItem: () => {},
    };
    setPreferenceStorage(broken);
    renderApp();
    expect(trackSwitch().checked).toBe(false);
    fireEvent.click(trackSwitch());
    expect(trackSwitch().checked).toBe(true);
  });
});

describe('diff preview', () => {
  it('compares the live selection with the answer and confirms a tracked replacement', async () => {
    const { adapter } = renderApp();
    const msg = await polish(adapter);
    fireEvent.click(within(msg).getByRole('button', { name: '对比差异' }));
    const preview = await within(msg).findByTestId('diff-preview');
    expect(within(preview).getByTestId('diff-stats').textContent).toBe('+1 / -2 字');
    expect([...preview.querySelectorAll('del')].map((d) => d.textContent).join('')).toBe('需要');
    expect([...preview.querySelectorAll('ins')].map((d) => d.textContent).join('')).toBe('后');
    expect(preview.textContent).not.toContain('快照');

    fireEvent.click(within(preview).getByRole('button', { name: '修订模式替换' }));
    await waitFor(() => expect(adapter.getState().text).toBe('第一段。\n改进后的句子。\n最后一段。'));
    expect(adapter.getState().revisions).toHaveLength(1);
    await waitFor(() => expect(within(msg).queryByTestId('diff-preview')).toBeNull());
    expect(within(msg).getByRole('status').textContent).toContain('已以修订模式替换选区');
  });

  it('falls back to the attached selection snapshot, supports direct replace and cancel', async () => {
    const { adapter } = renderApp();
    const msg = await polish(adapter);
    await act(async () => {
      adapter.select(0, 0); // no live selection any more
    });
    fireEvent.click(within(msg).getByRole('button', { name: '对比差异' }));
    const preview = await within(msg).findByTestId('diff-preview');
    expect(within(preview).getByRole('note').textContent).toContain('选区原文快照');
    expect(preview.querySelector('del')).toBeTruthy();

    // granularity switch keeps stats consistent
    fireEvent.click(within(preview).getByRole('button', { name: '字' }));
    expect(within(preview).getByTestId('diff-stats').textContent).toBe('+1 / -2 字');

    fireEvent.click(within(preview).getByRole('button', { name: '取消' }));
    expect(within(msg).queryByTestId('diff-preview')).toBeNull();

    await act(async () => {
      adapter.selectText('需要改进的句子。');
    });
    fireEvent.click(within(msg).getByRole('button', { name: '对比差异' }));
    fireEvent.click(within(await within(msg).findByTestId('diff-preview')).getByRole('button', { name: '直接替换' }));
    await waitFor(() => expect(adapter.getState().text).toBe('第一段。\n改进后的句子。\n最后一段。'));
    expect(adapter.getState().revisions).toEqual([]);
    expect(within(msg).getByRole('status').textContent).toBe('✓ 已替换选区');
  });

  it('warns about an empty selection without snapshot and renders model output strictly as text', async () => {
    const evil = '<img src=x onerror="window.__pwned=1"><script>window.__pwned=2</script>**加粗**';
    const { adapter } = renderApp({ answer: [evil] });
    fireEvent.change(screen.getByRole('textbox', { name: '消息输入' }), { target: { value: 'hi' } });
    fireEvent.click(screen.getByRole('button', { name: '发送' }));
    const msg = await waitFor(() => {
      const m = screen.getAllByTestId('message-assistant')[0];
      expect(within(m).getByRole('button', { name: '对比差异' })).toBeTruthy();
      return m;
    });
    expect(await adapter.getSelectedText()).toBe('');
    fireEvent.click(within(msg).getByRole('button', { name: '对比差异' }));
    const preview = await within(msg).findByTestId('diff-preview');
    expect(within(preview).getByRole('note').textContent).toContain('没有挂载选区快照');
    const body = within(preview).getByTestId('diff-body');
    expect(body.querySelector('img, script')).toBeNull();
    expect(body.textContent).toContain('<img src=x onerror=');
    expect((window as unknown as { __pwned?: number }).__pwned).toBeUndefined();
  });

  it('disables the tracked button where track changes are unsupported', async () => {
    const adapter = new NoTrackMock(DOC);
    renderApp({ adapter });
    const msg = await polish(adapter);
    fireEvent.click(within(msg).getByRole('button', { name: '对比差异' }));
    const preview = await within(msg).findByTestId('diff-preview');
    const tracked = within(preview).getByRole('button', { name: '修订模式替换' }) as HTMLButtonElement;
    expect(tracked.disabled).toBe(true);
    expect(tracked.title).toMatch(/WordApi 1\.5/);
    expect((within(preview).getByRole('button', { name: '直接替换' }) as HTMLButtonElement).disabled).toBe(false);
  });
});

describe('long document attachments', () => {
  const longDoc = Array.from({ length: 8 }, (_, s) =>
    [`第${s + 1}章 主题`, ...Array.from({ length: 10 }, (_, p) => `第${s + 1}章第${p + 1}段：${'长文档内容测试。'.repeat(25)}`)].join('\n'),
  ).join('\n');

  it('offers chunk / head-tail choices with size estimates and labels the attached range', async () => {
    const adapter = new MockDocumentAdapter(longDoc);
    const { calls } = renderApp({ adapter });
    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    const picker = await screen.findByTestId('long-picker');
    expect(picker.textContent).toContain(`共 ${longDoc.length.toLocaleString('en-US')} 字`);
    expect(picker.textContent).toMatch(/≈[\d,]+ tokens/);
    const budget = within(picker).getByRole('combobox', { name: '单次上下文预算' }) as HTMLSelectElement;
    expect(budget.value).toBe('12000');
    const chunkButtons = () => within(picker).getAllByRole('button', { name: /^第 \d+\/\d+ 段/ });
    const before = chunkButtons().length;
    expect(before).toBeGreaterThan(1);

    fireEvent.change(budget, { target: { value: '4000' } });
    expect(chunkButtons().length).toBeGreaterThan(before);
    expect(prefs.getItem(PREF_KEYS.contextBudget)).toBe('4000');
    const total = chunkButtons().length;

    fireEvent.click(chunkButtons()[1]);
    expect(screen.queryByTestId('long-picker')).toBeNull();
    const chip = screen.getByTestId('pending-attachment');
    expect(chip.textContent).toMatch(new RegExp(`^全文 · 第 2/${total} 段 · [\\d,]+ / ${longDoc.length.toLocaleString('en-US')} 字`));

    fireEvent.change(screen.getByRole('textbox', { name: '消息输入' }), { target: { value: '总结这一段' } });
    fireEvent.click(screen.getByRole('button', { name: '发送' }));
    await waitFor(() => expect(calls).toHaveLength(1));
    const sent = calls[0].body.messages.at(-1).content as string;
    expect(sent).toContain(`【挂载范围】文档第 2/${total} 段`);
    expect(sent.length).toBeLessThan(4000 + 400);
    const userMsg = screen.getByTestId('message-user');
    expect(userMsg.textContent).toContain(`第 2/${total} 段`);
  });

  it('attaches the head/tail window and can be cancelled', async () => {
    const adapter = new MockDocumentAdapter(longDoc);
    renderApp({ adapter });
    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    fireEvent.click(within(await screen.findByTestId('long-picker')).getByRole('button', { name: '取消' }));
    expect(screen.queryByTestId('long-picker')).toBeNull();
    expect(screen.queryByTestId('pending-attachment')).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    fireEvent.click(within(await screen.findByTestId('long-picker')).getByRole('button', { name: '首尾摘要窗口' }));
    expect(screen.getByTestId('pending-attachment').textContent).toContain('全文 · 首尾窗口');
  });

  it('also chunks an over-budget selection', async () => {
    const adapter = new MockDocumentAdapter(longDoc);
    renderApp({ adapter });
    await act(async () => {
      adapter.select(0, longDoc.length);
    });
    fireEvent.click(await screen.findByRole('button', { name: /\+ 选区（\d+ 字）/ }));
    const picker = await screen.findByTestId('long-picker');
    expect(picker.textContent).toContain('选区过长');
    fireEvent.click(within(picker).getAllByRole('button', { name: /^第 1\/\d+ 段/ })[0]);
    expect(screen.getByTestId('pending-attachment').textContent).toMatch(/^选区 · 第 1\/\d+ 段/);
  });

  it('attaches short documents directly', async () => {
    renderApp();
    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    await waitFor(() => expect(screen.getByTestId('pending-attachment').textContent).toContain(`全文 · ${DOC.length} 字`));
    expect(screen.queryByTestId('long-picker')).toBeNull();
  });
});
