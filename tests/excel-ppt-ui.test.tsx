import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { afterEach, expect, it } from 'vitest';
import { ConversationStore } from '../src/core/conversations';
import { MockExcelDocumentAdapter } from '../src/office/mockExcel';
import type { OfficeDocumentAdapter } from '../src/office/types';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

afterEach(cleanup);
function setup(adapter: OfficeDocumentAdapter, answer: string) {
  const store = new ProviderConfigStore(new MemoryStorage());
  store.upsert({ name: 'Test', kind: 'openai-compatible', baseUrl: 'https://example.com/v1', model: 'test', apiKey: '' });
  const rec = recordingFetch(() => streamResponse([openAIStream([answer])]));
  render(<App adapter={adapter} hostInfo={{ host: adapter.host }} store={store} conversations={new ConversationStore(new MemoryStorage())} fetchImpl={rec.fetchImpl} />);
}
it('shows Excel shortcuts and applies free-chat Markdown as cells, not plain prose', async () => {
  const adapter = new MockExcelDocumentAdapter();
  setup(adapter, '| A | B |\n| --- | --- |\n| 1 | 2 |');
  expect(screen.getByRole('button', { name: '清洗表格' })).toBeTruthy();
  expect(screen.queryByRole('button', { name: '润色' })).toBeNull();
  expect(screen.queryByRole('combobox', { name: '目标语言' })).toBeNull();
  fireEvent.change(screen.getByLabelText('消息输入'), { target: { value: '表格' } });
  fireEvent.click(screen.getByRole('button', { name: '发送' }));
  const message = await screen.findByTestId('message-assistant');
  await waitFor(() => expect(within(message).getByRole('button', { name: '写入选区' })).toBeTruthy());
  fireEvent.click(within(message).getByRole('button', { name: '写入选区' }));
  await waitFor(() => expect(adapter.cells.get('1,1')).toBe('2'));
  expect(within(message).getByRole('status').textContent).toContain('已写入选区');
});
it('shows PowerPoint shortcuts and makes structured creation reachable through writeback', async () => {
  const written: string[] = [];
  const adapter: OfficeDocumentAdapter = {
    host: 'powerpoint', isLive: false,
    capabilities: { readSelection: true, readDocument: true, replaceSelection: true, insertAfterSelection: true, addComment: false, trackChanges: false },
    getSelectedText: async () => '主题',
    getDocumentText: async () => '第一页',
    getSelectionContext: async () => ({ before: '', selection: '主题', after: '' }),
    replaceSelection: async (text) => { written.push(text); },
    insertAfterSelection: async (text) => { written.push(text); },
    addComment: async () => {},
  };
  const answer = '[{"title":"标题","bullets":["要点"]}]';
  setup(adapter, answer);
  fireEvent.click(screen.getByRole('button', { name: '扩充大纲' }));
  const message = await screen.findByTestId('message-assistant');
  await waitFor(() => expect(within(message).getByRole('button', { name: '追加文本 / 新建页' })).toBeTruthy());
  fireEvent.click(within(message).getByRole('button', { name: '追加文本 / 新建页' }));
  await waitFor(() => expect(written).toEqual([answer]));
  expect((within(message).getByRole('button', { name: '添加批注' }) as HTMLButtonElement).disabled).toBe(true);
});
