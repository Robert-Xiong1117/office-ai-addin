import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it } from 'vitest';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

afterEach(cleanup);

const DOC = '第一段。\n需要改进的句子。\n最后一段。';

function renderApp(withProvider = true) {
  const adapter = new MockDocumentAdapter(DOC);
  const store = new ProviderConfigStore(new MemoryStorage());
  if (withProvider) {
    store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test-123456', model: 'deepseek-chat' });
  }
  const { fetchImpl, calls } = recordingFetch(() => streamResponse([openAIStream(['改进后', '的句子。'])]));
  render(<App adapter={adapter} hostInfo={{ host: 'mock', reason: 'test' }} store={store} fetchImpl={fetchImpl} />);
  return { adapter, store, calls };
}

describe('App smoke test', () => {
  it('shows host badge and opens settings when no model is configured', async () => {
    renderApp(false);
    expect(screen.getByTestId('host-badge').textContent).toContain('Browser Mock');
    expect(screen.getByRole('heading', { name: '模型配置' })).toBeTruthy();
    // add a provider through the form
    fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'deepseek' } });
    expect((screen.getByLabelText('Base URL') as HTMLInputElement).value).toBe('https://api.deepseek.com/v1');
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    // OpenAI-compatible allows an empty key, so it saves without validation errors
    expect(screen.queryByRole('alert')).toBeNull();
    const select = screen.getByRole('combobox', { name: '当前模型' }) as HTMLSelectElement;
    expect(select.selectedOptions[0].textContent).toBe('DeepSeek · deepseek-chat');
    // validation: a Claude config without key is rejected
    fireEvent.click(screen.getByRole('button', { name: '+ 添加模型' }));
    fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'anthropic' } });
    fireEvent.click(screen.getByRole('button', { name: '保存' }));
    expect(screen.getByRole('alert').textContent).toContain('API Key 不能为空');
    // close settings → assistant view
    fireEvent.click(screen.getByRole('button', { name: '完成' }));
    expect(screen.getByRole('button', { name: '润色' })).toBeTruthy();
  });

  it('polishes the selection, previews, and applies to the document', async () => {
    const { adapter, calls } = renderApp();
    await act(async () => {
      adapter.selectText('需要改进的句子。');
    });
    await waitFor(() => expect(screen.getByTestId('selection-preview').textContent).toContain('需要改进的句子。'));

    fireEvent.click(screen.getByRole('button', { name: '润色' }));
    const preview = (await screen.findByRole('textbox', { name: '结果预览' })) as HTMLTextAreaElement;
    expect(preview.value).toBe('改进后的句子。');
    expect(calls[0].url).toBe('https://api.deepseek.com/v1/chat/completions');
    expect(calls[0].body.messages.at(-1).content).toContain('需要改进的句子。');

    // user tweaks the preview before applying
    fireEvent.change(preview, { target: { value: '改进后的句子！' } });
    fireEvent.click(screen.getByRole('button', { name: '替换选区' }));
    await waitFor(() => expect(adapter.getState().text).toBe('第一段。\n改进后的句子！\n最后一段。'));
    expect(screen.getByRole('status').textContent).toContain('已替换选区');
    expect((screen.getByLabelText('模拟文档') as HTMLTextAreaElement).value).toContain('改进后的句子！');
  });

  it('shows an error when a selection-only action runs without a selection', async () => {
    renderApp();
    fireEvent.click(screen.getByRole('button', { name: '翻译' }));
    expect((await screen.findByRole('alert')).textContent).toContain('请先在文档中选中文本');
  });
});
