/**
 * Cross-branch regression tests for merging `post-merge-qa` (diagnostics redaction, word-launch
 * child cleanup) with `ci-release-and-templates` (multi-host sideload, Markdown export).
 */
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { join, resolve } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { defaultWefDir, MAC_HOST_BUNDLES, parseHosts, resolveWefDir } from '../scripts/sideload-mac.ts';
import { parseWordLaunchArgs as parseLaunchArgs } from '../scripts/word-launch.ts';
import { ConversationStore } from '../src/core/conversations';
import { collectProviderSecrets, conversationToMarkdown, REDACTED } from '../src/core/exportConversation';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { buildDiagnosticsSnapshot, formatDiagnosticsReport } from '../src/ui/components/HostDiagnostics';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

afterEach(cleanup);

const KEY = 'merge-fake-credential-without-vendor-prefix';
const HEADER = 'merge-custom-auth-header-value';

describe('merge: shared secret collection for diagnostics and export', () => {
  it('collects API keys and credential-like extra headers only, longest first', () => {
    const secrets = collectProviderSecrets([
      { apiKey: 'short-key', extraHeaders: { 'HTTP-Referer': 'https://example.com', 'X-Access-Token': HEADER } },
      { apiKey: '', extraHeaders: { Cookie: 'session=abcdef' } },
      { apiKey: KEY },
    ]);
    expect(secrets).toEqual([KEY, HEADER, 'session=abcdef', 'short-key']);
  });

  it('Markdown export and diagnostics redact the same non-prefixed credentials', () => {
    const providers = [{ id: 'p', kind: 'openai-compatible' as const, name: 'local', model: 'm', baseUrl: 'http://localhost', apiKey: KEY, extraHeaders: { 'x-access-token': HEADER } }];
    const md = conversationToMarkdown(
      { id: 'c', title: `标题 ${KEY}`, createdAt: 0, updatedAt: 0, messages: [{ id: 'u', role: 'user', content: `key=${KEY} header=${HEADER}`, createdAt: 0 }] },
      { secrets: collectProviderSecrets(providers) },
    );
    expect(md).not.toContain(KEY);
    expect(md).not.toContain(HEADER);
    expect(md).toContain(REDACTED);

    const snapshot = buildDiagnosticsSnapshot({
      adapter: new MockDocumentAdapter(),
      hostInfo: { host: 'mock', reason: `failed ${KEY} ${HEADER}` },
      settings: { version: 1, activeId: 'p', statuses: {}, proxyUrl: '', providers },
    });
    const report = formatDiagnosticsReport(snapshot);
    expect(report).not.toContain(KEY);
    expect(report).not.toContain(HEADER);
  });

  it('App passes extra-header credentials to ExportMenu so exported chats never leak them', async () => {
    const store = new ProviderConfigStore(new MemoryStorage());
    store.upsert({ name: 'Local', kind: 'openai-compatible', baseUrl: 'https://llm.example.com/v1', apiKey: KEY, model: 'm', extraHeaders: { 'X-Access-Token': HEADER } });
    const rec = recordingFetch(() => streamResponse([openAIStream(['收到 ', HEADER])]));
    render(<App adapter={new MockDocumentAdapter('正文')} hostInfo={{ host: 'mock', reason: 'test' }} store={store} conversations={new ConversationStore(new MemoryStorage())} fetchImpl={rec.fetchImpl} />);

    const input = screen.getByLabelText('消息输入') as HTMLTextAreaElement;
    fireEvent.change(input, { target: { value: `请检查 ${KEY}` } });
    await act(async () => {
      fireEvent.keyDown(input, { key: 'Enter' });
    });
    await waitFor(() => expect(rec.calls).toHaveLength(1));
    await waitFor(() => expect((screen.getByRole('button', { name: '导出 Markdown' }) as HTMLButtonElement).disabled).toBe(false));

    const writeText = vi.fn(async (_: string) => undefined);
    Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true });
    fireEvent.click(screen.getByRole('button', { name: '导出 Markdown' }));
    await act(async () => {
      fireEvent.click(screen.getByRole('menuitem', { name: '复制 Markdown' }));
    });
    await waitFor(() => expect(writeText).toHaveBeenCalled());
    const md = writeText.mock.calls[0][0];
    expect(md).not.toContain(KEY);
    expect(md).not.toContain(HEADER);
    expect(md).toContain(REDACTED);
  });
});

describe('merge: word-launch stays on the Word sideload target after --host was added', () => {
  it('resolveWefDir without a host still targets Word (used by word-launch)', () => {
    const home = '/Users/tester';
    expect(resolveWefDir({ home })).toBe(resolve(join(home, 'Library', 'Containers', MAC_HOST_BUNDLES.word, 'Data', 'Documents', 'wef')));
    expect(defaultWefDir(home)).toBe(defaultWefDir(home, 'word'));
    expect(parseHosts(undefined)).toEqual({ hosts: ['word'] });
  });

  it('word-launch argument parsing is unaffected by the new sideload --host flag', () => {
    const args = parseLaunchArgs(['--dry-run', '--no-sideload']);
    expect(args.dryRun).toBe(true);
    expect(args.noSideload).toBe(true);
  });
});
