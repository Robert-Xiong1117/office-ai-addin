import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { DocumentAssistant } from '../src/core/assistant';
import { ChatController, CHAT_SYSTEM_PROMPT } from '../src/core/chat';
import { CONVERSATIONS_KEY, ConversationStore, sanitizeSettings, searchConversations, type Conversation } from '../src/core/conversations';
import {
  defaultTemplateVariables,
  interpolateTemplate,
  PromptTemplateStore,
  TEMPLATE_VARIABLE_MAX_CHARS,
  templateVariablesIn,
} from '../src/core/promptTemplates';
import { createMockHost, initDocumentAdapter, mockHostOf, mockHostUrl, parseMockHost, syncMockHostUrl } from '../src/office/detect';
import { MockDocumentAdapter } from '../src/office/mock';
import { MockExcelDocumentAdapter } from '../src/office/mockExcel';
import { MockPowerPointDocumentAdapter, SAMPLE_SLIDES } from '../src/office/mockPowerPoint';
import { PowerPointDocumentAdapter } from '../src/office/powerpoint';
import { TrackChangesUnsupportedError } from '../src/office/types';
import { MemoryStorage, ProviderConfigStore, type KeyValueStorage } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { ConversationList } from '../src/ui/components/ConversationList';
import { MockPowerPointPanel } from '../src/ui/components/MockPowerPointPanel';
import { setPreferenceStorage } from '../src/ui/preferences';
import { FakeProvider } from './fakeProvider';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

beforeEach(() => setPreferenceStorage(new MemoryStorage()));
afterEach(() => {
  cleanup();
  setPreferenceStorage(undefined);
  vi.restoreAllMocks();
  history.replaceState(null, '', '/');
});

// ---------------------------------------------------------------- PowerPoint mock adapter
describe('MockPowerPointDocumentAdapter', () => {
  it('ships a 3+ slide sample deck read through the real PowerPoint adapter code', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    expect(doc).toBeInstanceOf(PowerPointDocumentAdapter);
    expect(doc.host).toBe('powerpoint');
    expect(doc.isLive).toBe(false);
    expect(doc.capabilities).toMatchObject({ readSelection: true, readDocument: true, replaceSelection: true, insertAfterSelection: true, addComment: false, trackChanges: false });
    const outline = await doc.getPresentationOutline();
    expect(outline.length).toBeGreaterThanOrEqual(3);
    expect(outline.map((s) => s.title)).toEqual(SAMPLE_SLIDES.map((s) => s.title));
    expect(outline[1]).toMatchObject({ page: 2, texts: ['核心能力', expect.stringContaining('• 润色、翻译、总结与续写')] });
    const overview = await doc.getDocumentText();
    expect(overview).toContain('## 第 1 页 · Office AI 助手产品介绍');
    expect(overview).toContain('## 第 3 页 · 下一步计划');
    expect(await doc.getDocumentText({ maxChars: 10 })).toMatch(/\[truncated\]$/);
  });

  it('switches the current slide and reads its outline and selection context', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    expect(await doc.getCurrentSlide()).toMatchObject({ page: 1 });
    doc.selectSlide(2);
    expect(await doc.getCurrentSlide()).toMatchObject({ page: 3, title: '下一步计划' });
    expect(doc.selectText('完善团队模板库')).toBe(true);
    expect(await doc.getSelectedText()).toBe('完善团队模板库');
    const ctx = await doc.getSelectionContext();
    expect(ctx.selection).toBe('完善团队模板库');
    expect(JSON.parse(ctx.before)).toMatchObject({ page: 3, title: '下一步计划' });
    expect(doc.selectText('不存在的文字')).toBe(false);
    expect(doc.selectText('')).toBe(false);
  });

  it('replaces only the highlighted text and refuses tracked or selection-less writes', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    await expect(doc.replaceSelection('x')).rejects.toThrow('请选中文本后重试');
    doc.selectText('核心');
    await expect(doc.replaceSelection('x', { trackChanges: true })).rejects.toBeInstanceOf(TrackChangesUnsupportedError);
    doc.selectSlide(1);
    doc.selectShape(0, 0, 2);
    await doc.replaceSelection('关键');
    expect((await doc.getCurrentSlide()).title).toBe('关键能力');
    expect(await doc.getSelectedText()).toBe(''); // caret after the inserted text
    expect(doc.getState().selection).toEqual({ shape: 0, start: 2, end: 2 });
  });

  it('appends a text box for plain text and creates slides for structured text', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    const seen: number[] = [];
    doc.subscribe((s) => seen.push(s.slides.length));
    await doc.insertAfterSelection('补充说明：支持本地模型');
    expect((await doc.getCurrentSlide()).texts.at(-1)).toBe('补充说明：支持本地模型');
    await doc.insertAfterSelection('# 第四页\n- 甲\n---\n# 第五页\n- 乙');
    const outline = await doc.getPresentationOutline();
    expect(outline).toHaveLength(5);
    expect(outline[3]).toMatchObject({ title: '第四页', texts: ['第四页', '• 甲'] });
    expect(seen.at(-1)).toBe(5);
    await doc.appendTextBox('# 不拆页的标题');
    expect((await doc.getPresentationOutline())).toHaveLength(5);
    await expect(doc.appendTextBox('  ')).rejects.toThrow('追加内容不能为空');
    await expect(doc.insertAfterSelection('')).rejects.toThrow('追加内容不能为空');
  });

  it('createSlides accepts JSON / {slides} and validates before touching the deck', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    await doc.createSlides('[{"title":"JSON 页","bullets":["一","二"]}]');
    await doc.createSlides('```json\n{"slides":[{"title":"包装页","bullets":[]}]}\n```');
    const titles = (await doc.getPresentationOutline()).map((s) => s.title);
    expect(titles.slice(-2)).toEqual(['JSON 页', '包装页']);
    const before = doc.getState().slides.length;
    await expect(doc.createSlides('[{"title":"x","bullets":[1]}]')).rejects.toThrow(/title/);
    await expect(doc.createSlides('{bad json')).rejects.toThrow('幻灯片 JSON 格式无效');
    await expect(doc.createSlides('[]')).rejects.toThrow('1–30');
    expect(doc.getState().slides.length).toBe(before);
  });

  it('rejects invalid slide / shape selections and empty decks gracefully', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    expect(() => doc.selectSlide(-1)).toThrow('幻灯片页码无效');
    expect(() => doc.selectSlide(99)).toThrow('幻灯片页码无效');
    expect(() => doc.selectSlide(1.5)).toThrow('幻灯片页码无效');
    expect(() => doc.selectShape(9)).toThrow('当前页没有这个文本框');
    expect(() => doc.selectShape(0, 3, 1)).toThrow('选区超出文本范围');
    expect(() => doc.selectShape(0, 0, 999)).toThrow('选区超出文本范围');
    const empty = new MockPowerPointDocumentAdapter([]);
    expect(await empty.getPresentationOutline()).toEqual([]);
    expect(await empty.getSelectedText()).toBe('');
    await expect(empty.getCurrentSlide()).rejects.toThrow('请只选中一页幻灯片');
    await expect(empty.appendTextBox('x')).rejects.toThrow('请只选中一页幻灯片');
    await empty.createSlides('# 第一页\n- 要点');
    expect(await empty.getPresentationOutline()).toHaveLength(1);
  });

  it('notifies selection listeners and keeps returned state immutable', () => {
    const doc = new MockPowerPointDocumentAdapter();
    const onSel = vi.fn();
    const off = doc.onSelectionChanged(onSel);
    doc.selectShape(0);
    doc.clearSelection();
    doc.clearSelection(); // no-op
    expect(onSel).toHaveBeenCalledTimes(2);
    off();
    doc.selectSlide(1);
    expect(onSel).toHaveBeenCalledTimes(2);
    const snap = doc.getState();
    snap.slides[0].shapes[0].text = 'mutated';
    expect(doc.getState().slides[0].shapes[0].text).toBe(SAMPLE_SLIDES[0].title);
  });
});

// ---------------------------------------------------------------- mock host detection / switching
describe('mock host selection', () => {
  it('parses ?mockHost= and builds the matching adapter', () => {
    expect(parseMockHost('?mockHost=powerpoint')).toBe('powerpoint');
    expect(parseMockHost('?mockHost=EXCEL')).toBe('excel');
    expect(parseMockHost('?mockHost=outlook')).toBe('word');
    expect(parseMockHost('')).toBe('word');
    expect(parseMockHost(undefined)).toBe('word');
    const ppt = createMockHost('powerpoint');
    expect(ppt.info).toMatchObject({ host: 'powerpoint', isMock: true });
    expect(ppt.adapter).toBeInstanceOf(MockPowerPointDocumentAdapter);
    expect(createMockHost('excel').adapter).toBeInstanceOf(MockExcelDocumentAdapter);
    expect(createMockHost('word').adapter).toBeInstanceOf(MockDocumentAdapter);
    expect(mockHostOf(ppt.adapter)).toBe('powerpoint');
    expect(mockHostOf(new MockExcelDocumentAdapter())).toBe('excel');
    expect(mockHostOf(new MockDocumentAdapter())).toBe('word');
    expect(mockHostOf(new PowerPointDocumentAdapter({ run: async () => undefined as never, isSetSupported: () => true }))).toBeUndefined();
  });

  it('rewrites the URL query without dropping other parameters', () => {
    expect(mockHostUrl('https://localhost:3000/?a=1', 'powerpoint')).toBe('https://localhost:3000/?a=1&mockHost=powerpoint');
    expect(mockHostUrl('https://localhost:3000/?mockHost=excel&a=1#x', 'word')).toBe('https://localhost:3000/?a=1#x');
  });

  it('syncs the address bar even when Office.js nulled history.replaceState, and never throws', () => {
    history.replaceState(null, '', '/?a=1');
    expect(syncMockHostUrl('powerpoint')).toBe(true);
    expect(location.search).toBe('?a=1&mockHost=powerpoint');
    const calls: unknown[][] = [];
    const proto = { replaceState(...args: unknown[]) { calls.push(args); } };
    const nulled = Object.assign(Object.create(proto), { replaceState: null, state: null });
    expect(syncMockHostUrl('excel', { history: nulled, location: { href: 'http://x/?mockHost=powerpoint' } } as never)).toBe(true);
    expect(calls[0][2]).toBe('http://x/?mockHost=excel');
    expect(syncMockHostUrl('word', { history: Object.assign(Object.create(null), { replaceState: null }), location } as never)).toBe(false);
    expect(syncMockHostUrl('word', { history: { replaceState: () => { throw new Error('SecurityError'); } }, location } as never)).toBe(false);
  });

  it('initDocumentAdapter uses ?mockHost=powerpoint only outside Office', async () => {
    history.replaceState(null, '', '/?mockHost=powerpoint');
    const mock = await initDocumentAdapter(undefined);
    expect(mock.info).toMatchObject({ host: 'powerpoint', isMock: true });
    expect(mock.adapter).toBeInstanceOf(MockPowerPointDocumentAdapter);
    const live = await initDocumentAdapter({ onReady: async () => ({ host: 'Word', platform: 'Mac' }) });
    expect(live.info).toMatchObject({ host: 'word', platform: 'Mac' });
    expect(live.adapter.isLive).toBe(true);
  });
});

function connectorStore() {
  const store = new ProviderConfigStore(new MemoryStorage());
  store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test', model: 'deepseek-chat' });
  return store;
}

describe('PowerPoint mock UI and host switcher', () => {
  it('shows the switcher only in the browser mock and reports the chosen host', () => {
    const onSwitch = vi.fn();
    const { info, adapter } = createMockHost('powerpoint');
    const { unmount } = render(<App adapter={adapter} hostInfo={info} store={connectorStore()} conversations={new ConversationStore(new MemoryStorage())} onSwitchMockHost={onSwitch} />);
    const group = screen.getByRole('radiogroup', { name: '模拟宿主' });
    expect(within(group).getByRole('radio', { name: 'PPT' }).getAttribute('aria-checked')).toBe('true');
    expect(screen.getByTestId('host-badge').textContent).toContain('Mock · PowerPoint');
    // PowerPoint quick actions + deck attachment button.
    expect(screen.getByRole('button', { name: '+ 演示稿' })).toBeTruthy();
    fireEvent.click(within(group).getByRole('radio', { name: 'PPT' }));
    expect(onSwitch).not.toHaveBeenCalled();
    fireEvent.click(within(group).getByRole('radio', { name: 'Excel' }));
    expect(onSwitch).toHaveBeenCalledWith('excel');
    unmount();

    const live = new PowerPointDocumentAdapter({ run: async () => undefined as never, isSetSupported: () => true });
    render(<App adapter={live} hostInfo={{ host: 'powerpoint' }} store={connectorStore()} conversations={new ConversationStore(new MemoryStorage())} onSwitchMockHost={onSwitch} />);
    expect(screen.queryByRole('radiogroup', { name: '模拟宿主' })).toBeNull();
  });

  it('panel switches slides, selects text, replaces, appends and creates slides live', async () => {
    const doc = new MockPowerPointDocumentAdapter();
    render(<MockPowerPointPanel adapter={doc} />);
    expect(screen.getByText('PowerPoint 模拟演示稿（3 页）')).toBeTruthy();
    fireEvent.click(screen.getByRole('tab', { name: '2' }));
    expect(screen.getByRole('tab', { name: '2' }).getAttribute('aria-selected')).toBe('true');
    fireEvent.change(screen.getByLabelText('模拟选中文字'), { target: { value: '核心' } });
    fireEvent.click(screen.getByRole('button', { name: '选中' }));
    expect(screen.getByText('核心', { selector: 'mark' })).toBeTruthy();
    fireEvent.change(screen.getByLabelText('模拟 PowerPoint 内容'), { target: { value: '主要' } });
    await act(async () => fireEvent.click(screen.getByRole('button', { name: '替换选区' })));
    expect(screen.getByText('主要能力')).toBeTruthy();
    await act(async () => fireEvent.click(screen.getByRole('button', { name: '追加文本框' })));
    expect(doc.getState().slides[1].shapes.at(-1)?.text).toBe('主要');
    fireEvent.change(screen.getByLabelText('模拟 PowerPoint 内容'), { target: { value: '# 第四页\n- 新要点' } });
    await act(async () => fireEvent.click(screen.getByRole('button', { name: '新建幻灯片' })));
    expect(screen.getByText('PowerPoint 模拟演示稿（4 页）')).toBeTruthy();
    expect(screen.getByRole('tab', { name: '4' })).toBeTruthy();
    await act(async () => fireEvent.click(screen.getByRole('button', { name: '全部概览' })));
    expect(screen.getByText(/## 第 4 页 · 第四页/)).toBeTruthy();
    fireEvent.change(screen.getByLabelText('模拟 PowerPoint 内容'), { target: { value: '[]' } });
    await act(async () => fireEvent.click(screen.getByRole('button', { name: '新建幻灯片' })));
    expect(screen.getByRole('status').textContent).toContain('1–30');
  });

  it('runs a PowerPoint quick action against the mock deck and writes back new slides', async () => {
    const rec = recordingFetch(() => streamResponse([openAIStream(['# 总结页\n- 要点 A'])]));
    const { info, adapter } = createMockHost('powerpoint');
    const doc = adapter as MockPowerPointDocumentAdapter;
    render(<App adapter={doc} hostInfo={info} store={connectorStore()} conversations={new ConversationStore(new MemoryStorage())} fetchImpl={rec.fetchImpl} />);
    const first = screen.getAllByRole('button').find((b) => b.classList.contains('chip'))!;
    await act(async () => fireEvent.click(first));
    await waitFor(() => expect(rec.calls).toHaveLength(1));
    expect(JSON.stringify(rec.calls[0].body.messages)).toContain('Office AI 助手产品介绍');
    await waitFor(() => expect(screen.getAllByRole('button', { name: /插入|追加|新建/ }).length).toBeGreaterThan(0));
    await doc.insertAfterSelection('# 总结页\n- 要点 A');
    expect((await doc.getPresentationOutline()).at(-1)?.title).toBe('总结页');
  });
});

// ---------------------------------------------------------------- conversation search
function conversation(id: string, title: string, contents: string[], updatedAt = 1): Conversation {
  return { id, title, createdAt: 1, updatedAt, messages: contents.map((content, i) => ({ id: id + i, role: i % 2 ? 'assistant' : 'user', content, createdAt: 1 })) };
}

describe('searchConversations', () => {
  const list = [
    conversation('a', '季度汇报', ['请帮我润色第一段', '好的，已经润色。']),
    conversation('b', '新对话', ['Translate this paragraph into English please', 'Sure, here is the TRANSLATION']),
    conversation('c', '预算表', ['计算 Q3 预算 $&(.*)']),
  ];
  it('matches titles and message bodies case-insensitively with all terms', () => {
    expect(searchConversations(list, '').map((h) => h.conversation.id)).toEqual(['a', 'b', 'c']);
    expect(searchConversations(list, '季度')).toEqual([{ conversation: list[0], field: 'title', snippet: '' }]);
    const body = searchConversations(list, 'translation');
    expect(body).toHaveLength(1);
    expect(body[0]).toMatchObject({ field: 'message' });
    expect(body[0].snippet).toMatch(/TRANSLATION/);
    expect(searchConversations(list, '汇报 润色').map((h) => h.conversation.id)).toEqual(['a']);
    expect(searchConversations(list, '汇报 预算')).toEqual([]);
    expect(searchConversations(list, '$&(.*)').map((h) => h.conversation.id)).toEqual(['c']);
    expect(searchConversations(list, '   ').length).toBe(3);
  });
  it('trims long snippets with ellipses', () => {
    const long = conversation('d', 't', ['x'.repeat(100) + 'needle' + 'y'.repeat(100)]);
    const [hit] = searchConversations([long], 'needle');
    expect(hit.snippet.startsWith('…')).toBe(true);
    expect(hit.snippet.endsWith('…')).toBe(true);
    expect(hit.snippet.length).toBeLessThan(60);
  });
});

describe('ConversationList search UI', () => {
  function setup() {
    const store = new ConversationStore(new MemoryStorage());
    const a = store.create('季度汇报');
    store.appendMessage(a.id, { role: 'user', content: '请总结销售数据' });
    const b = store.create('周会纪要');
    store.appendMessage(b.id, { role: 'user', content: '整理行动项：张三负责预算' });
    render(<ConversationList store={store} conversations={store.list()} activeId={store.getState().activeId} busy={false} onClose={() => {}} />);
    return store;
  }
  it('filters by title and body, shows hit counts, empty result and clears', () => {
    setup();
    const box = screen.getByRole('searchbox', { name: '搜索会话' });
    expect(screen.queryByRole('button', { name: '清空搜索' })).toBeNull();
    fireEvent.change(box, { target: { value: '季度' } });
    expect(screen.getByTestId('conv-search-hint').textContent).toBe('命中 1 / 2 个会话');
    expect(screen.getByText('季度汇报')).toBeTruthy();
    expect(screen.queryByText('周会纪要')).toBeNull();
    fireEvent.change(box, { target: { value: '张三' } });
    expect(screen.getByText('周会纪要')).toBeTruthy();
    expect(screen.getByText(/张三负责预算/)).toBeTruthy();
    fireEvent.change(box, { target: { value: '不存在' } });
    expect(screen.getByTestId('conv-search-hint').textContent).toBe('没有匹配的会话');
    expect(screen.queryAllByRole('listitem')).toHaveLength(0);
    fireEvent.click(screen.getByRole('button', { name: '清空搜索' }));
    expect((box as HTMLInputElement).value).toBe('');
    expect(screen.queryByTestId('conv-search-hint')).toBeNull();
    expect(screen.getAllByRole('listitem')).toHaveLength(2);
    fireEvent.change(box, { target: { value: '季度' } });
    fireEvent.keyDown(box, { key: 'Escape' });
    expect((box as HTMLInputElement).value).toBe('');
  });
  it('hides the search box when there is no history', () => {
    render(<ConversationList store={new ConversationStore(new MemoryStorage())} conversations={[]} activeId={null} busy={false} onClose={() => {}} />);
    expect(screen.queryByRole('searchbox')).toBeNull();
    expect(screen.getByText('还没有会话')).toBeTruthy();
  });
});

// ---------------------------------------------------------------- template variables
describe('template variable interpolation', () => {
  it('fills known placeholders with tolerant spacing and case', () => {
    expect(interpolateTemplate('在{{host}}中处理：{{ selection }}（{{DATE}}）', { host: 'Word', selection: '正文', date: '2026-12-14' })).toBe('在Word中处理：正文（2026-12-14）');
    expect(templateVariablesIn('{{selection}} {{ Host }} {{foo}} {{selection}}')).toEqual(['selection', 'host']);
  });
  it('treats values as plain text: no replacement patterns, regex chars or re-expansion', () => {
    const tricky = '$& $1 $$ $` {{host}} \\n (.*) <script>alert(1)</script> ${process.env}';
    expect(interpolateTemplate('[{{selection}}]', { selection: tricky, host: 'Excel' })).toBe(`[${tricky}]`);
    expect(interpolateTemplate('{{selection}}{{host}}', { selection: '{{host}}', host: 'PowerPoint' })).toBe('{{host}}PowerPoint');
  });
  it('uses clear hints (or blanks) for missing values and leaves unknown placeholders', () => {
    expect(interpolateTemplate('A {{selection}} B {{host}}', {})).toBe('A 【未选中文本】 B 【未知宿主】');
    expect(interpolateTemplate('A {{selection}} B', { selection: '   ' }, { missing: 'blank' })).toBe('A  B');
    expect(interpolateTemplate('{{unknown}} {{ 1bad }} {{constructor}} {{__proto__}} {selection}', {})).toBe('{{unknown}} {{ 1bad }} {{constructor}} {{__proto__}} {selection}');
    const huge = 'x'.repeat(TEMPLATE_VARIABLE_MAX_CHARS + 5);
    expect(interpolateTemplate('{{selection}}', { selection: huge })).toMatch(/…\[truncated\]$/);
  });
  it('derives host / date / time defaults', () => {
    const now = new Date(2026, 0, 5, 9, 7);
    expect(defaultTemplateVariables('powerpoint', now)).toEqual({ host: 'PowerPoint', date: '2026-01-05', time: '09:07' });
    expect(defaultTemplateVariables('mock', now).host).toBe('Word');
    expect(defaultTemplateVariables(undefined, now).host).toBeUndefined();
  });
  it('picker explains variables and picking fills the current selection', async () => {
    const templates = new PromptTemplateStore(new MemoryStorage());
    templates.add({ name: '变量模板', host: 'any', instruction: '宿主 {{host}}：请改写「{{selection}}」' });
    const doc = new MockDocumentAdapter('第一句。第二句。');
    doc.selectText('第二句');
    const { ChatPanel } = await import('../src/ui/components/ChatPanel');
    const controller = new ChatController({ store: new ConversationStore(new MemoryStorage()), assistant: new DocumentAssistant(doc, () => undefined), resolveConnector: () => undefined });
    render(<ChatPanel controller={controller} hasConnector={false} onOpenConnectors={() => {}} templateStore={templates} />);
    fireEvent.click(screen.getByRole('button', { name: 'Prompt 模板' }));
    expect(screen.getByTestId('template-vars').textContent).toContain('{{selection}}');
    await act(async () => fireEvent.click(screen.getByText('变量模板')));
    expect((screen.getByLabelText('消息输入') as HTMLTextAreaElement).value).toBe('宿主 Word：请改写「第二句」');
  });
});

// ---------------------------------------------------------------- session parameters
describe('session-level system prompt / temperature / max tokens', () => {
  it('sanitizes untrusted settings', () => {
    expect(sanitizeSettings({ systemPrompt: '  hi  ', temperature: 3, maxTokens: 512 })).toEqual({ systemPrompt: 'hi', temperature: 2, maxTokens: 512 });
    expect(sanitizeSettings({ temperature: -1 })).toEqual({ temperature: 0 });
    expect(sanitizeSettings({ temperature: '0.333', maxTokens: '64' })).toEqual({ temperature: 0.33, maxTokens: 64 });
    expect(sanitizeSettings({ temperature: NaN, maxTokens: 1.5, systemPrompt: 42 })).toBeUndefined();
    expect(sanitizeSettings({ maxTokens: 0 })).toBeUndefined();
    expect(sanitizeSettings({ maxTokens: 300_000 })).toBeUndefined();
    expect(sanitizeSettings('junk')).toBeUndefined();
    expect(sanitizeSettings({ systemPrompt: 'x'.repeat(5000) })?.systemPrompt).toHaveLength(4000);
  });

  it('persists per-conversation and global settings and drops dirty data on load', () => {
    const storage = new MemoryStorage();
    const store = new ConversationStore(storage);
    const c = store.create();
    store.setDefaultSettings({ temperature: 0.7, systemPrompt: '全局' });
    store.setConversationSettings(c.id, { maxTokens: 256, systemPrompt: '会话' });
    expect(store.getEffectiveSettings(c.id)).toEqual({ temperature: 0.7, systemPrompt: '会话', maxTokens: 256 });
    const reloaded = new ConversationStore(storage);
    expect(reloaded.getDefaultSettings()).toEqual({ temperature: 0.7, systemPrompt: '全局' });
    expect(reloaded.get(c.id)?.settings).toEqual({ maxTokens: 256, systemPrompt: '会话' });
    reloaded.setConversationSettings(c.id, undefined);
    expect(reloaded.getEffectiveSettings(c.id)).toEqual({ temperature: 0.7, systemPrompt: '全局' });
    reloaded.clearAll();
    expect(new ConversationStore(storage).getDefaultSettings()).toEqual({ temperature: 0.7, systemPrompt: '全局' });

    storage.setItem(CONVERSATIONS_KEY, JSON.stringify({
      conversations: [{ id: 'x', title: 't', createdAt: 1, updatedAt: 1, messages: [], settings: { temperature: 'hot', maxTokens: -5 } }],
      activeId: 'x',
      defaults: { temperature: 9, maxTokens: 'many' },
    }));
    const dirty = new ConversationStore(storage);
    expect(dirty.get('x')?.settings).toBeUndefined();
    expect(dirty.getDefaultSettings()).toEqual({ temperature: 2 });
  });

  it('keeps settings in memory when the storage quota is exceeded', () => {
    let fail = false;
    const mem = new MemoryStorage();
    const storage: KeyValueStorage = { getItem: (k) => mem.getItem(k), removeItem: (k) => mem.removeItem(k), setItem: (k, v) => { if (fail) throw new DOMException('full', 'QuotaExceededError'); mem.setItem(k, v); } };
    const store = new ConversationStore(storage);
    const c = store.create();
    fail = true;
    expect(() => store.setConversationSettings(c.id, { temperature: 0.2 })).not.toThrow();
    expect(store.getEffectiveSettings(c.id)).toEqual({ temperature: 0.2 });
  });

  it('ChatController passes effective parameters to the provider for send and regenerate', async () => {
    const provider = new FakeProvider();
    const store = new ConversationStore(new MemoryStorage());
    const controller = new ChatController({
      store,
      assistant: new DocumentAssistant(new MockDocumentAdapter(), () => provider),
      resolveConnector: () => ({ provider, config: { ...provider.config, systemPrompt: '连接器提示' } }),
    });
    await controller.send('你好');
    expect(provider.requests[0].temperature).toBeUndefined();
    expect(provider.requests[0].maxTokens).toBeUndefined();
    const conv = store.getActive()!;
    store.setDefaultSettings({ temperature: 1.2 });
    store.setConversationSettings(conv.id, { systemPrompt: '用正式语气', maxTokens: 128 });
    const answer = await controller.send('再来');
    expect(provider.requests[1]).toMatchObject({ temperature: 1.2, maxTokens: 128 });
    expect(provider.requests[1].systemPrompt).toBe([CHAT_SYSTEM_PROMPT, '连接器提示', '用正式语气'].join('\n\n'));
    await controller.regenerate(conv.id, answer!.id);
    expect(provider.requests[2]).toMatchObject({ temperature: 1.2, maxTokens: 128 });
  });

  it('parameter panel validates, saves and sends temperature / max_tokens / system prompt to the OpenAI adapter', async () => {
    const rec = recordingFetch(() => streamResponse([openAIStream(['好'])]));
    const conversations = new ConversationStore(new MemoryStorage());
    render(<App adapter={new MockDocumentAdapter('正文')} hostInfo={{ host: 'mock' }} store={connectorStore()} conversations={conversations} fetchImpl={rec.fetchImpl} />);
    fireEvent.click(screen.getByRole('button', { name: '会话参数' }));
    const panel = screen.getByRole('region', { name: '会话参数' });
    fireEvent.change(within(panel).getByLabelText('Temperature'), { target: { value: '2.5' } });
    fireEvent.click(within(panel).getByRole('button', { name: '保存参数' }));
    expect(within(panel).getByRole('alert').textContent).toContain('0.0–2.0');
    fireEvent.change(within(panel).getByLabelText('Temperature'), { target: { value: '0.3' } });
    fireEvent.change(within(panel).getByLabelText('Max Tokens'), { target: { value: '12.5' } });
    fireEvent.click(within(panel).getByRole('button', { name: '保存参数' }));
    expect(within(panel).getByRole('alert').textContent).toContain('整数');
    fireEvent.change(within(panel).getByLabelText('Max Tokens'), { target: { value: '256' } });
    fireEvent.change(within(panel).getByLabelText('自定义系统提示词'), { target: { value: '只用中文回答' } });
    fireEvent.click(within(panel).getByRole('button', { name: '保存参数' }));
    expect(within(panel).queryByRole('alert')).toBeNull();
    expect(screen.getByTestId('params-effective').textContent).toContain('T=0.3');
    expect(screen.getByRole('button', { name: '会话参数' }).textContent).toContain('•');
    expect(conversations.getActive()?.settings).toEqual({ systemPrompt: '只用中文回答', temperature: 0.3, maxTokens: 256 });

    const input = screen.getByLabelText('消息输入');
    fireEvent.change(input, { target: { value: '你好' } });
    await act(async () => fireEvent.keyDown(input, { key: 'Enter' }));
    await waitFor(() => expect(rec.calls).toHaveLength(1));
    const body = rec.calls[0].body;
    expect(body).toMatchObject({ temperature: 0.3, max_tokens: 256 });
    expect(body.messages[0]).toMatchObject({ role: 'system' });
    expect(body.messages[0].content).toContain('只用中文回答');

    // Global defaults apply to a fresh conversation; "跟随全局" clears the session override.
    fireEvent.click(within(panel).getByRole('tab', { name: '全局默认' }));
    fireEvent.change(within(panel).getByLabelText('Temperature'), { target: { value: '1' } });
    fireEvent.click(within(panel).getByRole('button', { name: '保存参数' }));
    fireEvent.click(within(panel).getByRole('tab', { name: '当前会话' }));
    expect((within(panel).getByLabelText('Max Tokens') as HTMLInputElement).value).toBe('256');
    fireEvent.click(within(panel).getByRole('button', { name: '跟随全局' }));
    expect(conversations.getActive()?.settings).toBeUndefined();
    expect(conversations.getEffectiveSettings(conversations.getState().activeId)).toEqual({ temperature: 1 });
  });
});
