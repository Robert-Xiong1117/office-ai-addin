import { cleanup, fireEvent, render, screen, waitFor, act } from '@testing-library/react';
import { afterEach, expect, it, vi } from 'vitest';
import { ConnectorEditor, draftFromPreset, draftFromConfig } from '../src/ui/components/ConnectorEditor';
import { ConnectorPanel } from '../src/ui/components/ConnectorPanel';
import { MemoryStorage, ProviderConfigStore, STORAGE_KEY } from '../src/providers/configStore';
import { testConnection } from '../src/providers/connectivity';

afterEach(cleanup);
it('saves session-only keys without localStorage secrets while preserving test authentication', async () => {
  localStorage.clear();
  const store = new ProviderConfigStore(localStorage);
  const fetchImpl = vi.fn(async (_url: string, init?: RequestInit) => {
    expect(new Headers(init?.headers).get('authorization')).toBe('Bearer session-secret');
    return new Response('{"data":[]}');
  });
  render(<ConnectorEditor initial={{ ...draftFromPreset(), apiKey: 'session-secret' }} proxyUrl="http://localhost:8787" onCancel={() => {}} onSave={(c) => { store.upsert(c); }} fetchImpl={fetchImpl} />);
  const checkbox = screen.getByLabelText('仅本次会话保存密钥') as HTMLInputElement;
  expect(checkbox.checked).toBe(false);
  fireEvent.click(checkbox);
  fireEvent.change(screen.getByLabelText('预设'), { target: { value: 'deepseek' } });
  expect(checkbox.checked).toBe(true);
  fireEvent.click(screen.getByRole('button', { name: '测试连接' }));
  await screen.findByRole('status');
  fireEvent.click(screen.getByRole('button', { name: '保存' }));
  expect(localStorage.getItem(STORAGE_KEY)).not.toContain('session-secret');
  expect(draftFromConfig(store.getActive()!).ephemeralKey).toBe(true);
  expect((await testConnection(store.getActive()!, { fetchImpl })).ok).toBe(true);
  expect(fetchImpl).toHaveBeenCalledTimes(2);
  expect(new ProviderConfigStore(localStorage).getActive()?.apiKey).toBe('');
  localStorage.clear();
});
it('shows the actual protocol for an older persisted mismatched preset', () => {
  const store = new ProviderConfigStore(new MemoryStorage());
  store.upsert({ name: 'QA', kind: 'gemini', presetId: 'openai', baseUrl: 'http://localhost', model: 'm', apiKey: 'fake' });
  render(<ConnectorPanel store={store} settings={store.getSettings()} onClose={() => {}} />);
  expect(screen.getByRole('article').querySelector('.card-meta')?.textContent).toContain('Google Gemini');
});
it('clears a mismatched preset label when the protocol is changed', () => {
  const save = vi.fn();
  render(<ConnectorEditor initial={{ ...draftFromPreset(), apiKey: 'fake' }} proxyUrl="http://localhost:8787" onCancel={() => {}} onSave={save} />);
  fireEvent.change(screen.getByLabelText('协议类型'), { target: { value: 'gemini' } });
  fireEvent.click(screen.getByRole('button', { name: '保存' }));
  expect(save.mock.calls[0][0]).toMatchObject({ kind: 'gemini', presetId: undefined });
});
it('invalidates successful connection status when endpoint changes before saving', async () => {
  const save = vi.fn();
  render(<ConnectorEditor initial={{ ...draftFromPreset(), apiKey: 'fake' }} proxyUrl="http://localhost:8787" onCancel={() => {}} onSave={save} fetchImpl={async () => new Response('{"data":[]}')} />);
  fireEvent.click(screen.getByRole('button', { name: '测试连接' }));
  await screen.findByRole('status');
  fireEvent.change(screen.getByLabelText('Base URL'), { target: { value: 'http://localhost:1/v1' } });
  expect(screen.queryByRole('status')).toBeNull();
  fireEvent.click(screen.getByRole('button', { name: '保存' }));
  expect(save.mock.calls[0][1]).toBeUndefined();
});

it('discards a stale asynchronous test result after the draft changes', async () => {
  let resolve!: (res: Response) => void;
  render(<ConnectorEditor initial={{ ...draftFromPreset(), apiKey: 'fake' }} proxyUrl="http://localhost:8787" onCancel={() => {}} onSave={() => {}} fetchImpl={() => new Promise((r) => { resolve = r; })} />);
  fireEvent.click(screen.getByRole('button', { name: '测试连接' }));
  fireEvent.change(screen.getByLabelText('API Key'), { target: { value: 'different' } });
  await act(async () => resolve(new Response('{"data":[]}')));
  await waitFor(() => expect(screen.getByRole('button', { name: '测试连接' }).hasAttribute('disabled')).toBe(false));
  expect(screen.queryByRole('status')).toBeNull();
});
