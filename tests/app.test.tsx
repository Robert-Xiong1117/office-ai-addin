import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { ConversationStore } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import type { FetchLike } from '../src/providers/types';
import { App } from '../src/ui/App';
import { openAIStream, recordingFetch, sse, streamResponse, type RecordedCall } from './helpers';

afterEach(cleanup);

const DOC = '第一段。\n需要改进的句子。\n最后一段。';

/** A streaming response the test can push chunks into and close. */
function controllableStream() {
  let ctrl!: ReadableStreamDefaultController<Uint8Array>;
  const enc = new TextEncoder();
  const body = new ReadableStream<Uint8Array>({ start: (c) => void (ctrl = c) });
  return {
    response: new Response(body, { status: 200, headers: { 'Content-Type': 'text/event-stream' } }),
    push: (text: string) => ctrl.enqueue(enc.encode(sse([{ choices: [{ index: 0, delta: { content: text } }] }]))),
    end: () => {
      ctrl.enqueue(enc.encode('data: [DONE]\n\n'));
      ctrl.close();
    },
  };
}

function renderApp(opts: { withProvider?: boolean; respond?: (c: RecordedCall) => Response | Promise<Response>; fetchImpl?: FetchLike } = {}) {
  const adapter = new MockDocumentAdapter(DOC);
  const store = new ProviderConfigStore(new MemoryStorage());
  const conversations = new ConversationStore(new MemoryStorage());
  if (opts.withProvider !== false) {
    store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test-123456', model: 'deepseek-chat', models: ['deepseek-chat', 'deepseek-reasoner'] });
  }
  const rec = recordingFetch(opts.respond ?? (() => streamResponse([openAIStream(['改进后', '的句子。'])])));
  const fetchImpl = opts.fetchImpl ?? rec.fetchImpl;
  render(<App adapter={adapter} hostInfo={{ host: 'mock', reason: 'test' }} store={store} conversations={conversations} fetchImpl={fetchImpl} />);
  return { adapter, store, conversations, calls: rec.calls };
}

const input = () => screen.getByRole('textbox', { name: '消息输入' }) as HTMLTextAreaElement;
const assistantMessages = () => screen.queryAllByTestId('message-assistant');

describe('chat window', () => {
  it('sends with Enter (Shift+Enter is a newline), streams Markdown and labels the model', async () => {
    const { calls, conversations } = renderApp({ respond: () => streamResponse([openAIStream(['## 结论\n\n', '- **要点一**\n- 要点二\n\n```js\nx()\n```'])]) });
    expect(screen.getByTestId('host-badge').textContent).toContain('Browser Mock');

    fireEvent.change(input(), { target: { value: '第一行' } });
    fireEvent.keyDown(input(), { key: 'Enter', shiftKey: true });
    expect(calls).toHaveLength(0);

    fireEvent.change(input(), { target: { value: '帮我总结' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    expect(input().value).toBe('');

    const msg = await waitFor(() => {
      const m = assistantMessages()[0];
      expect(m.querySelector('strong')?.textContent).toBe('要点一');
      return m;
    });
    expect(msg.querySelector('h4')?.textContent).toBe('结论');
    expect(within(msg).getByText('DeepSeek · deepseek-chat')).toBeTruthy();
    expect(within(msg).getByRole('button', { name: '复制代码' })).toBeTruthy();
    expect(calls[0].body.messages.at(-1)).toEqual({ role: 'user', content: '帮我总结' });
    expect(conversations.getActive()?.title).toBe('帮我总结');
    // copy whole answer
    const writeText = vi.fn().mockResolvedValue(undefined);
    Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true });
    fireEvent.click(within(msg).getByRole('button', { name: '复制' }));
    await waitFor(() => expect(writeText).toHaveBeenCalledWith(expect.stringContaining('- **要点一**')));
  });

  it('runs a quick action as a turn and applies the answer to the document with inline feedback', async () => {
    const { adapter, calls } = renderApp();
    await act(async () => {
      adapter.selectText('需要改进的句子。');
    });
    await waitFor(() => expect(screen.getByRole('button', { name: /\+ 选区（8 字）/ })).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    const msg = await waitFor(() => {
      const m = assistantMessages()[0];
      expect(m.textContent).toContain('改进后的句子。');
      expect(within(m).getByRole('button', { name: '替换选区' })).toBeTruthy();
      return m;
    });
    expect(screen.getByTestId('message-user').textContent).toContain('选区 · 8 字');
    expect(calls[0].body.messages.at(-1).content).toContain('需要改进的句子。');

    // suggested mode for polish is highlighted
    expect(within(msg).getByRole('button', { name: '替换选区' }).className).toContain('primary');
    fireEvent.click(within(msg).getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(adapter.getState().text).toBe('第一段。\n改进后的句子。\n最后一段。'));
    expect(within(msg).getByRole('status').textContent).toContain('已替换选区');

    // the caret is collapsed after replacing → commenting fails inline, then succeeds on a selection
    fireEvent.click(within(msg).getByRole('button', { name: '添加批注' }));
    expect((await within(msg).findByRole('alert')).textContent).toContain('添加批注失败');
    await act(async () => {
      adapter.selectText('第一段。');
    });
    fireEvent.click(within(msg).getByRole('button', { name: '添加批注' }));
    await waitFor(() => expect(adapter.getState().comments).toHaveLength(1));
    // The comment lands before apply() resolves: wait for the inline feedback instead of racing it.
    await waitFor(() => expect(within(msg).getByRole('status').textContent).toContain('已添加批注'));
  });

  it('shows inline apply failures and errors for actions needing a selection', async () => {
    const { adapter } = renderApp();
    fireEvent.click(screen.getByRole('button', { name: '翻译' }));
    expect((await screen.findByRole('alert')).textContent).toContain('请先在文档中选中文本');

    fireEvent.change(input(), { target: { value: 'hi' } });
    fireEvent.click(screen.getByRole('button', { name: '发送' }));
    const msg = await waitFor(() => {
      const m = assistantMessages()[0];
      expect(within(m).getByRole('button', { name: '插入后方' })).toBeTruthy();
      return m;
    });
    vi.spyOn(adapter, 'insertAfterSelection').mockRejectedValueOnce(new Error('文档只读'));
    fireEvent.click(within(msg).getByRole('button', { name: '插入后方' }));
    expect((await within(msg).findByRole('alert')).textContent).toBe('插入后方失败：文档只读');
  });

  it('attaches selection / full document snapshots, supports removal and sends them as context', async () => {
    const { adapter, calls } = renderApp();
    await act(async () => {
      adapter.selectText('最后一段。');
    });
    fireEvent.click(await screen.findByRole('button', { name: /\+ 选区/ }));
    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    await waitFor(() => expect(screen.getAllByTestId('pending-attachment')).toHaveLength(2));
    expect(screen.getAllByTestId('pending-attachment')[1].textContent).toContain(`全文 · ${DOC.length} 字`);

    fireEvent.click(screen.getByRole('button', { name: '移除附件 全文' }));
    expect(screen.getAllByTestId('pending-attachment')).toHaveLength(1);

    fireEvent.change(input(), { target: { value: '解释一下' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    await waitFor(() => expect(calls).toHaveLength(1));
    const content = calls[0].body.messages.at(-1).content;
    expect(content).toContain('<selection>\n最后一段。\n</selection>');
    expect(content).not.toContain('<document>');
    expect(screen.queryAllByTestId('pending-attachment')).toHaveLength(0);
  });

  it('stops a streaming answer, follows the bottom only while the user has not scrolled up, and regenerates', async () => {
    const streams: Array<ReturnType<typeof controllableStream>> = [];
    renderApp({
      respond: () => {
        const s = controllableStream();
        streams.push(s);
        return s.response;
      },
    });
    const list = screen.getByTestId('message-list');
    let scrollHeight = 1000;
    Object.defineProperty(list, 'scrollHeight', { get: () => scrollHeight, configurable: true });
    Object.defineProperty(list, 'clientHeight', { get: () => 200, configurable: true });

    fireEvent.change(input(), { target: { value: '写长文' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    await waitFor(() => expect(streams).toHaveLength(1));
    await act(async () => streams[0].push('第一段'));
    await waitFor(() => expect(assistantMessages()[0].textContent).toContain('第一段'));
    expect(list.scrollTop).toBe(1000); // pinned to bottom

    // user scrolls up → new content must not steal the scrollbar
    list.scrollTop = 100;
    fireEvent.scroll(list);
    scrollHeight = 1500;
    await act(async () => streams[0].push('第二段'));
    await waitFor(() => expect(assistantMessages()[0].textContent).toContain('第二段'));
    expect(list.scrollTop).toBe(100);

    fireEvent.click(screen.getByRole('button', { name: '停止' }));
    await waitFor(() => expect(assistantMessages()[0].textContent).toContain('已停止'));
    expect(assistantMessages()[0].textContent).toContain('第一段第二段');

    fireEvent.click(within(assistantMessages()[0]).getByRole('button', { name: '重新生成' }));
    await waitFor(() => expect(streams).toHaveLength(2));
    await act(async () => {
      streams[1].push('新版本');
      streams[1].end();
    });
    await waitFor(() => expect(assistantMessages()[0].textContent).toContain('新版本'));
    expect(assistantMessages()).toHaveLength(1);
  });

  it('manages conversations: new, switch, rename, clear and delete', async () => {
    const { conversations } = renderApp();
    fireEvent.change(input(), { target: { value: '第一个会话' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    await waitFor(() => expect(assistantMessages()).toHaveLength(1));

    fireEvent.click(screen.getByRole('button', { name: '新建会话' }));
    expect(assistantMessages()).toHaveLength(0);
    expect(conversations.list()).toHaveLength(2);

    fireEvent.click(screen.getByRole('button', { name: '历史会话' }));
    const history = screen.getByRole('region', { name: '历史会话' });
    fireEvent.click(within(history).getByTitle('第一个会话'));
    await waitFor(() => expect(assistantMessages()).toHaveLength(1));

    fireEvent.click(screen.getByRole('button', { name: '历史会话' }));
    fireEvent.click(screen.getByRole('button', { name: '重命名 第一个会话' }));
    fireEvent.change(screen.getByRole('textbox', { name: '会话名称' }), { target: { value: '周报' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(conversations.getActive()?.title).toBe('周报');

    fireEvent.click(screen.getByRole('button', { name: '清空当前会话' }));
    fireEvent.click(screen.getByRole('button', { name: '确认清空' }));
    expect(assistantMessages()).toHaveLength(0);
    expect(conversations.getActive()?.messages).toEqual([]);

    const id = conversations.getActive()!.id;
    fireEvent.click(screen.getByRole('button', { name: '删除 周报' }));
    fireEvent.click(screen.getByRole('button', { name: '确认删除' }));
    expect(conversations.get(id)).toBeUndefined();
    expect(conversations.list()).toHaveLength(1);
  });

  it('switches connector and model from the top bar for the next turn', async () => {
    const { store, calls } = renderApp();
    store.upsert({ name: 'Qwen', kind: 'openai-compatible', baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1', apiKey: 'k', model: 'qwen-plus' });
    fireEvent.change(await screen.findByRole('combobox', { name: '当前模型' }), { target: { value: 'deepseek-reasoner' } });
    fireEvent.change(input(), { target: { value: 'a' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    await waitFor(() => expect(calls).toHaveLength(1));
    expect(calls[0].body.model).toBe('deepseek-reasoner');
    await waitFor(() => expect(within(assistantMessages()[0]).getByText('DeepSeek · deepseek-reasoner')).toBeTruthy());

    const qwen = store.list().find((p) => p.name === 'Qwen')!;
    fireEvent.change(screen.getByRole('combobox', { name: '当前连接器' }), { target: { value: qwen.id } });
    fireEvent.change(input(), { target: { value: 'b' } });
    fireEvent.keyDown(input(), { key: 'Enter' });
    await waitFor(() => expect(calls).toHaveLength(2));
    expect(calls[1].url).toBe('https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions');
    expect(calls[1].body.messages.filter((m: { role: string }) => m.role !== 'system').map((m: { content: string }) => m.content)).toEqual(['a', '改进后的句子。', 'b']);
  });
});

describe('connector panel', () => {
  it('adds a connector from a preset, validates, and shows it in the switcher', async () => {
    renderApp({ withProvider: false });
    const panel = screen.getByRole('region', { name: '连接器管理' });
    fireEvent.change(within(panel).getByLabelText('预设'), { target: { value: 'deepseek' } });
    expect((screen.getByLabelText('Base URL') as HTMLInputElement).value).toBe('https://api.deepseek.com/v1');
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(screen.getByRole('article', { name: '连接器 DeepSeek' })).toBeTruthy();
    expect((screen.getByRole('combobox', { name: '当前连接器' }) as HTMLSelectElement).selectedOptions[0].textContent).toBe('DeepSeek');

    fireEvent.click(screen.getByRole('button', { name: '+ 添加连接器' }));
    fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'anthropic' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(screen.getByRole('alert').textContent).toContain('API Key 不能为空');
    fireEvent.click(screen.getByRole('button', { name: '取消' }));

    // Ollama: no key required, ollama protocol
    fireEvent.click(screen.getByRole('button', { name: '+ 添加连接器' }));
    fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'ollama' } });
    expect((screen.getByLabelText('协议类型') as HTMLSelectElement).value).toBe('ollama');
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(screen.getByRole('article', { name: '连接器 Ollama（本地）' })).toBeTruthy();

    fireEvent.click(screen.getByRole('button', { name: '完成' }));
    expect(screen.getByRole('button', { name: '润色' })).toBeTruthy();
  });

  it('tests the connection, flags CORS and offers the proxy, then routes through it', async () => {
    let mode: 'cors' | 'ok' = 'cors';
    const calls: Array<{ url: string; headers: Record<string, string> }> = [];
    const fetchImpl: FetchLike = async (url, init = {}) => {
      calls.push({ url, headers: (init.headers ?? {}) as Record<string, string> });
      if (mode === 'cors') throw new TypeError('Failed to fetch');
      return new Response(JSON.stringify({ data: [{ id: 'deepseek-chat' }] }), { status: 200 });
    };
    const { store } = renderApp({ fetchImpl });
    fireEvent.click(screen.getByRole('button', { name: '连接器' }));
    const card = () => screen.getByRole('article', { name: '连接器 DeepSeek' });
    expect(within(card()).getByTestId('connector-status').textContent).toBe('未测试');
    expect(within(card()).getByText('直连')).toBeTruthy();

    fireEvent.click(within(card()).getByRole('button', { name: '测试连接' }));
    await waitFor(() => expect(within(card()).getByTestId('connector-status').textContent).toContain('疑似 CORS 跨域拦截'));
    fireEvent.click(within(card()).getByRole('button', { name: '切换为本地代理' }));
    expect(within(card()).getByText('代理')).toBeTruthy();
    expect(store.list()[0].connectionMode).toBe('proxy');

    mode = 'ok';
    fireEvent.click(within(card()).getByRole('button', { name: '测试连接' }));
    await waitFor(() => expect(within(card()).getByTestId('connector-status').textContent).toMatch(/已连接 · \d+ ms/));
    const last = calls.at(-1)!;
    expect(last.url).toBe('http://127.0.0.1:8787/proxy');
    expect(last.headers['x-target-url']).toBe('https://api.deepseek.com/v1/models');
  });

  it('fetches models, filters and picks one; duplicates, disables and deletes connectors', async () => {
    const fetchImpl: FetchLike = async () =>
      new Response(JSON.stringify({ data: [{ id: 'deepseek-chat' }, { id: 'deepseek-reasoner' }, { id: 'deepseek-coder' }] }), { status: 200 });
    const { store } = renderApp({ fetchImpl });
    fireEvent.click(screen.getByRole('button', { name: '连接器' }));
    const card = () => screen.getByRole('article', { name: '连接器 DeepSeek' });
    fireEvent.click(within(card()).getByRole('button', { name: '拉取模型' }));
    await waitFor(() => expect(within(card()).getByText('已拉取 3 个模型')).toBeTruthy());
    fireEvent.change(within(card()).getByLabelText('筛选模型'), { target: { value: 'coder' } });
    expect(within(card()).getAllByRole('option')).toHaveLength(1);
    fireEvent.click(within(card()).getByRole('option', { name: 'deepseek-coder' }));
    expect(store.list()[0].model).toBe('deepseek-coder');
    expect((screen.getByRole('combobox', { name: '当前模型' }) as HTMLSelectElement).value).toBe('deepseek-coder');

    fireEvent.click(within(card()).getByRole('button', { name: '复制 DeepSeek' }));
    const copy = screen.getByRole('article', { name: '连接器 DeepSeek 副本' });
    fireEvent.click(within(copy).getByRole('button', { name: '设为当前' }));
    expect(store.getActive()?.name).toBe('DeepSeek 副本');

    fireEvent.click(within(copy).getByRole('checkbox', { name: '启用 DeepSeek 副本' }));
    expect(store.list()[1].enabled).toBe(false);
    expect(store.getActive()?.name).toBe('DeepSeek');
    expect(within(screen.getByRole('combobox', { name: '当前连接器' })).queryByText('DeepSeek 副本')).toBeNull();

    // A disabled card offers an explicit, clickable "enable and make current" action (not a greyed-out "设为当前").
    expect(within(copy).queryByRole('button', { name: '设为当前' })).toBeNull();
    expect(within(copy).getByText('已禁用')).toBeTruthy();
    const enableBtn = within(copy).getByRole('button', { name: '启用并设为当前' }) as HTMLButtonElement;
    expect(enableBtn.disabled).toBe(false);
    expect(enableBtn.className).toContain('enable-activate');
    expect(enableBtn.title).toBe('启用「DeepSeek 副本」并设为当前连接器');
    fireEvent.click(enableBtn);
    expect(store.list()[1].enabled).toBe(true);
    expect(store.getActive()?.name).toBe('DeepSeek 副本');
    expect(within(copy).queryByRole('button', { name: '启用并设为当前' })).toBeNull();
    expect(within(copy).queryByText('已禁用')).toBeNull();
    fireEvent.click(within(copy).getByRole('checkbox', { name: '启用 DeepSeek 副本' }));
    expect(store.getActive()?.name).toBe('DeepSeek');

    fireEvent.click(within(copy).getByRole('button', { name: '删除 DeepSeek 副本' }));
    fireEvent.click(within(screen.getByRole('article', { name: '连接器 DeepSeek 副本' })).getByRole('button', { name: '确认删除' }));
    expect(screen.queryByRole('article', { name: '连接器 DeepSeek 副本' })).toBeNull();
    expect(store.list()).toHaveLength(1);
  });

  it('edits a connector: fetch models in the form, test, switch mode and save', async () => {
    const fetchImpl: FetchLike = async (url) =>
      url.endsWith('/api/tags') || url.includes('proxy')
        ? new Response(JSON.stringify({ models: [{ name: 'qwen2.5:7b' }, { name: 'llama3.1:latest' }] }), { status: 200 })
        : new Response('{}', { status: 404 });
    const { store } = renderApp({ withProvider: false, fetchImpl });
    fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'ollama' } });
    fireEvent.click(screen.getByRole('button', { name: '拉取模型' }));
    fireEvent.click(await screen.findByRole('option', { name: 'qwen2.5:7b' }));
    expect((screen.getByLabelText('模型 ID') as HTMLInputElement).value).toBe('qwen2.5:7b');
    fireEvent.click(screen.getByRole('button', { name: '测试连接' }));
    expect((await screen.findByRole('status')).textContent).toContain('2 个模型');
    fireEvent.click(screen.getByRole('radio', { name: '经本地代理' }));
    fireEvent.change(screen.getByLabelText('温度'), { target: { value: '0.2' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(store.list()[0]).toMatchObject({ kind: 'ollama', model: 'qwen2.5:7b', connectionMode: 'proxy', temperature: 0.2, models: ['llama3.1:latest', 'qwen2.5:7b'] });
    // The direct connection result cannot certify the newly selected proxy route.
    expect(store.getStatus(store.list()[0].id).state).toBe('untested');

    fireEvent.click(screen.getByRole('button', { name: '编辑' }));
    expect((screen.getByLabelText('名称') as HTMLInputElement).value).toBe('Ollama（本地）');
    fireEvent.change(screen.getByLabelText('名称'), { target: { value: '本地 Qwen' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(screen.getByRole('article', { name: '连接器 本地 Qwen' })).toBeTruthy();
  });

  it('checks the local proxy health', async () => {
    const fetchImpl: FetchLike = async (url) =>
      url === 'http://127.0.0.1:8787/health' ? new Response(JSON.stringify({ ok: true, name: 'office-ai-proxy' })) : Promise.reject(new TypeError('Failed to fetch'));
    renderApp({ fetchImpl });
    fireEvent.click(screen.getByRole('button', { name: '连接器' }));
    fireEvent.click(screen.getByRole('button', { name: '检测代理' }));
    expect((await screen.findByText(/本地代理运行中/)).textContent).toMatch(/\d+ ms/);
    fireEvent.change(screen.getByLabelText('本地代理地址'), { target: { value: 'http://127.0.0.1:9999' } });
    fireEvent.click(screen.getByRole('button', { name: '检测代理' }));
    expect((await screen.findByText(/无法连接本地代理/)).textContent).toContain('npm run proxy');
  });
});

describe('top bar connector switcher', () => {
  it('shows full connector / model names as tooltips so narrow panes can truncate safely', () => {
    const { store } = renderApp();
    const long = store.upsert({ name: 'Anthropic Claude（公司账号 · 生产环境）', kind: 'anthropic', baseUrl: 'https://api.anthropic.com', apiKey: 'sk-ant-1', model: 'claude-sonnet-5-5-long-model-id' });
    act(() => store.setActive(long.id));
    const connector = screen.getByRole('combobox', { name: '当前连接器' }) as HTMLSelectElement;
    const model = screen.getByRole('combobox', { name: '当前模型' }) as HTMLSelectElement;
    expect(connector.className).toBe('connector-select');
    expect(model.className).toBe('model-select');
    expect(connector.title).toBe('当前连接器：Anthropic Claude（公司账号 · 生产环境）');
    expect(model.title).toBe('当前模型：claude-sonnet-5-5-long-model-id');
    expect((within(connector).getByRole('option', { name: 'Anthropic Claude（公司账号 · 生产环境）' }) as HTMLOptionElement).title).toBe('Anthropic Claude（公司账号 · 生产环境）');
    expect(screen.getByTestId('host-badge').querySelector('.badge-label')?.textContent).toBe('Browser Mock');
  });
});

describe('narrow taskpane styles', () => {
  it('keeps disabled-card actions undimmed and gives the connector select more room at ~380px', async () => {
    const { readFileSync } = await import('node:fs');
    const css = readFileSync(`${__dirname}/../src/ui/styles.css`, 'utf8');
    expect(css).not.toMatch(/\.connector-card\.disabled\s*\{[^}]*opacity/);
    expect(css).toMatch(/\.connector-card\.disabled > header[^{]*\{ opacity/);
    expect(css).toMatch(/\.switcher \.connector-select \{ flex: 3 1 0; \}/);
    expect(css).toMatch(/@media \(max-width: 400px\)[\s\S]*\.topbar \.badge \.badge-label \{ display: none; \}/);
  });
});
