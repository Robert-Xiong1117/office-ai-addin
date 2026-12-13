/**
 * Cross-track integration: Excel/PowerPoint editing × Map-Reduce/revisions × Word host diagnostics.
 * Guards the merged App navigation (tool tabs + ⓘ / ⚙ top-bar panels) and the diagnostics matrix.
 */
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { checkManifestResult } from '../scripts/doctor.ts';
import { checkManifest, parseManifest } from '../scripts/manifest.ts';
import { ConversationStore } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import { MockExcelDocumentAdapter } from '../src/office/mockExcel';
import type { OfficeDocumentAdapter } from '../src/office/types';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { buildDiagnosticsSnapshot, formatDiagnosticsReport } from '../src/ui/components/HostDiagnostics';

afterEach(cleanup);

function renderApp(adapter: OfficeDocumentAdapter) {
  const store = new ProviderConfigStore(new MemoryStorage());
  store.upsert({ name: 'Test', kind: 'openai-compatible', baseUrl: 'https://example.com/v1', model: 'test', apiKey: '' });
  render(<App adapter={adapter} hostInfo={{ host: adapter.host, reason: 'test' }} store={store} conversations={new ConversationStore(new MemoryStorage())} />);
  return store;
}

describe('merged App navigation', () => {
  it('keeps the Map-Reduce panel alive across the diagnostics and connectors panels', () => {
    renderApp(new MockDocumentAdapter('第一段。\n\n第二段。'));
    fireEvent.click(screen.getByRole('tab', { name: '长文汇总' }));
    fireEvent.change(screen.getByRole('combobox', { name: 'Map-Reduce 模板' }), { target: { value: 'custom' } });

    fireEvent.click(screen.getByRole('button', { name: '宿主诊断' }));
    expect(screen.getByTestId('host-diagnostics')).toBeTruthy();
    // Full-pane panels hide the tool tabs.
    expect(screen.queryByRole('tablist', { name: '功能视图' })).toBeNull();

    fireEvent.click(screen.getByRole('button', { name: '返回' }));
    fireEvent.click(screen.getByRole('button', { name: '连接器' }));
    fireEvent.click(screen.getByRole('button', { name: '连接器' }));
    fireEvent.click(screen.getByRole('tab', { name: '长文汇总' }));
    // State survived: still on the custom template.
    expect((screen.getByRole('combobox', { name: 'Map-Reduce 模板' }) as HTMLSelectElement).value).toBe('custom');
  });

  it('renders the Excel mock with all five view entries and a graceful revisions fallback', async () => {
    renderApp(new MockExcelDocumentAdapter());
    const tabs = within(screen.getByRole('tablist', { name: '功能视图' })).getAllByRole('tab').map((t) => t.textContent);
    expect(tabs).toEqual(['对话', '长文汇总', '修订审阅']);
    expect(screen.getByRole('button', { name: '宿主诊断' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '连接器' })).toBeTruthy();
    expect(screen.getByRole('button', { name: '清洗表格' })).toBeTruthy();

    fireEvent.click(screen.getByRole('tab', { name: '修订审阅' }));
    await waitFor(() => expect(screen.getByTestId('revisions-unsupported')).toBeTruthy());

    fireEvent.click(screen.getByRole('button', { name: '宿主诊断' }));
    const matrix = screen.getByTestId('wordapi-matrix');
    expect(matrix.textContent).toContain('WordApi 1.6');
    expect(matrix.textContent).toContain('非 Word');
  });
});

describe('diagnostics × revisions', () => {
  it('reports WordApi 1.6 and the manageRevisions capability', () => {
    const adapter = new MockDocumentAdapter('文本');
    const snap = buildDiagnosticsSnapshot({
      hostInfo: { host: 'word' },
      adapter,
      settings: new ProviderConfigStore(new MemoryStorage()).getSettings(),
      pageLocation: { protocol: 'https:', origin: 'https://localhost:3000' },
      isSetSupported: (name, version) => name === 'WordApi' && Number(version) <= 1.6,
    });
    expect(snap.wordApi.map((r) => [r.version, r.status])).toEqual([
      ['1.3', 'supported'],
      ['1.4', 'supported'],
      ['1.5', 'supported'],
      ['1.6', 'supported'],
    ]);
    expect(snap.capabilities.manageRevisions).toBe(true);
    expect(formatDiagnosticsReport(snap)).toContain('WordApi 1.6');
  });
});

describe('multi-host manifest × doctor / manifest checks', () => {
  const ROOT = resolve(__dirname, '..');

  it('accepts the Word + Excel + PowerPoint manifest without false positives', () => {
    const xml = readFileSync(resolve(ROOT, 'manifest.xml'), 'utf8');
    for (const host of ['Document', 'Workbook', 'Presentation']) {
      expect(xml).toContain(`<Host Name="${host}"/>`);
      expect(xml).toContain(`<Host xsi:type="${host}">`);
    }
    // Three hosts share one Taskpane.Url resid: deduplicated, not reported three times.
    const info = parseManifest(xml);
    expect(info.sourceLocations.filter((s) => s.resid === 'Taskpane.Url')).toHaveLength(1);
    expect(info.unresolvedSourceResids).toEqual([]);

    const result = checkManifest(ROOT);
    expect(result.issues).toEqual([]);
    const check = checkManifestResult(result, ROOT);
    expect(check.level).toBe('ok');
  });
});
