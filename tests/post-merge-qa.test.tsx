import { afterEach, describe, expect, it, vi } from 'vitest';
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { clipParts, runMapReduce, MAP_REDUCE_TEMPLATES } from '../src/core/mapReduce';
import { ConversationStore } from '../src/core/conversations';
import { MemoryStorage } from '../src/providers/configStore';
import { MockDocumentAdapter } from '../src/office/mock';
import { MockExcelDocumentAdapter } from '../src/office/mockExcel';
import { parseExcelData } from '../src/office/excelData';
import { parseSlideOutline } from '../src/office/pptData';
import { MapReducePanel } from '../src/ui/components/MapReducePanel';
import { RevisionPanel } from '../src/ui/components/RevisionPanel';
import { buildDiagnosticsSnapshot, formatDiagnosticsReport } from '../src/ui/components/HostDiagnostics';
import type { ResolvedConnector } from '../src/core/chat';
import type { DocumentRevision } from '../src/office/revisions';

afterEach(cleanup);
const deferred = <T,>() => { let resolve!: (value: T) => void; const promise = new Promise<T>((r) => { resolve = r; }); return { promise, resolve }; };
const template = MAP_REDUCE_TEMPLATES.summary;

describe('post-merge regression: bounded reduce and cancellation', () => {
  it.each([{ parts: Array(100).fill('x'.repeat(500)) }, { parts: Array(10).fill('😀'.repeat(500)) }])('counts separators and UTF-16 in clipped output', ({ parts }) => {
    const out = clipParts(parts, 500).join('\n\n');
    expect(out.length).toBeLessThanOrEqual(500);
    expect(out).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])/);
  });
  it('bounds intermediate and final reduce payloads with oversized model outputs', async () => {
    const bodies: string[] = [];
    const result = await runMapReduce({ text: '段落。'.repeat(1600), budget: 500, reduceBudget: 500, maxReduceRounds: 2, template,
      provider: async (req) => { const content = req.messages[0].content; if (!content.includes('【分段内容】')) bodies.push(content.split('\n\n').slice(1, -1).join('\n\n')); return '😀'.repeat(1000); } });
    expect(bodies.length).toBeGreaterThan(1);
    expect(bodies.every((body) => body.length <= 500)).toBe(true);
    expect(result.reduceRounds).toBeLessThanOrEqual(2);
  });
  it('aborts during reduce without retrying or emitting done', async () => {
    const ctrl = new AbortController();
    const phases: string[] = [];
    let reductions = 0;
    await expect(runMapReduce({ text: '正文'.repeat(600), budget: 500, template, signal: ctrl.signal,
      onProgress: (p) => phases.push(p.phase), provider: async (req) => {
        if (req.messages[0].content.includes('【分段内容】')) return '摘要';
        reductions++; ctrl.abort(); return 'late result';
      } })).rejects.toMatchObject({ code: 'ABORTED' });
    expect(reductions).toBe(1);
    expect(phases).not.toContain('done');
  });
});

describe('post-merge regression: cross-view races', () => {
  it('keeps revisions anchored across manual prefix edits and invalidates overwritten ranges', async () => {
    const doc = new MockDocumentAdapter('alpha beta');
    doc.select(6, 10);
    await doc.replaceSelection('BETA', { trackChanges: true });
    doc.setText('prefix ' + doc.getState().text);
    await doc.rejectAllRevisions();
    expect(doc.getState().text).toBe('prefix alpha beta');
    expect(doc.getState().selectionEnd).toBeLessThanOrEqual(doc.getState().text.length);
    doc.select(0, 6);
    await doc.replaceSelection('NEW', { trackChanges: true });
    doc.setText('completely unrelated document');
    expect(await doc.rejectAllRevisions()).toBe(0);
    expect(doc.getState().text).toBe('completely unrelated document');
  });
  it.each([false, true])('pins the originating conversation, deleted=%s', async (deleted) => {
    const store = new ConversationStore(new MemoryStorage());
    const origin = store.create();
    const gate = deferred<string>();
    const complete = vi.fn(() => gate.promise);
    const connector = { config: { id: 'local', name: 'Local', model: 'mock' }, provider: { complete } } as unknown as ResolvedConnector;
    render(<MapReducePanel document={new MockDocumentAdapter('短文')} store={store} resolveConnector={() => connector} onOpenChat={() => {}} />);
    fireEvent.click(screen.getByText('开始处理全文'));
    await waitFor(() => expect(complete).toHaveBeenCalled());
    const other = store.create();
    if (deleted) store.remove(origin.id);
    await act(async () => gate.resolve('RESULT'));
    await screen.findByTestId('mapreduce-result');
    expect(store.get(other.id)?.messages).toEqual([]);
    expect(store.getActive()?.id).toBe(other.id);
    if (deleted) expect(screen.getByRole('alert').textContent).toContain('原会话已删除');
    else {
      expect(store.get(origin.id)?.messages.map((m) => m.content)).toContain('RESULT');
      fireEvent.click(screen.getByText('在会话中查看'));
      expect(store.getActive()?.id).toBe(origin.id);
    }
  });
  it('ignores a stale revision refresh that resolves after a newer refresh', async () => {
    const doc = new MockDocumentAdapter('text');
    const old = deferred<DocumentRevision[]>();
    const latest = deferred<DocumentRevision[]>();
    vi.spyOn(doc, 'listRevisions').mockImplementationOnce(() => old.promise).mockImplementationOnce(() => latest.promise);
    render(<RevisionPanel adapter={doc} />);
    act(() => doc.select(0, 1));
    await act(async () => latest.resolve([]));
    await act(async () => old.resolve([{ id: 'stale', type: 'insertion', text: 'resolved already', snippet: 'resolved already', author: 'AI' }]));
    expect(screen.queryAllByTestId('revision-item')).toHaveLength(0);
  });
});

describe('post-merge security and parser boundaries', () => {
  it('does not claim Office.js is initialized in the Excel browser mock', () => {
    const snapshot = buildDiagnosticsSnapshot({ adapter: new MockExcelDocumentAdapter(), hostInfo: { host: 'excel', isMock: true }, officeGlobal: {}, settings: { version: 1, activeId: null, providers: [], statuses: {}, proxyUrl: '' } });
    expect(snapshot.officeJsStatus).toBe('not-loaded');
  });
  it('redacts arbitrary keys and sensitive custom headers echoed in diagnostic metadata', () => {
    const key = 'qa-fake-credential-no-vendor-prefix';
    const header = 'custom-auth-secret';
    const snapshot = buildDiagnosticsSnapshot({ adapter: new MockDocumentAdapter(), hostInfo: { host: 'mock', reason: `failure ${key}; X-Api-Key: ${header}` },
      settings: { version: 1, activeId: 'local', statuses: {}, proxyUrl: `http://localhost:8787/${key}`, providers: [{ id: 'local', kind: 'openai-compatible', name: 'local', model: 'mock', baseUrl: 'http://localhost', apiKey: key, extraHeaders: { 'x-access-token': header } }] },
      proxyCheck: { ok: true, kind: 'ok', latencyMs: 1, proxyUrl: '', message: `version ${header} ${key}` } });
    expect(JSON.stringify(snapshot)).not.toContain(key);
    const report = formatDiagnosticsReport(snapshot);
    expect(report).not.toContain(key); expect(report).not.toContain(header);
  });
  it.each(['=wEbSeRvIcE("https://invalid")', ' =HYPERLINK("https://invalid")', '=SUM([book]A1)', '=RTD("x",,"y")'])('blocks external formula %s', (value) => {
    expect(() => parseExcelData(value)).toThrow(/外部/);
  });
  it.each(['\t=WEBSERVICE("https://invalid")', ' =SUM(A1:A2)', '{=SUM(A1:A2)}', '=sum(A1:A2)'])('keeps table cell text literal %s', (value) => {
    const parsed = parseExcelData(JSON.stringify([[value]]));
    expect(parsed.formula).toBe(false);
    expect(String(parsed.grid[0][0]).startsWith('=')).toBe(false);
  });
  it('rejects worksheet overflow without mutating cells', async () => {
    const doc = new MockExcelDocumentAdapter();
    doc.select(1048575, 16383, 1, 1);
    await expect(doc.insertAfterSelection('x')).rejects.toThrow(/边界/);
    await expect(doc.insertAfterSelection('x', { placement: 'right' })).rejects.toThrow(/边界/);
    expect(doc.cells.size).toBe(6);
    expect(() => doc.select(0, 0, 0, 1)).toThrow(/无效/);
  });
  it.each(['{"slides":null}', '[null]', '[{"title":"x","bullets":[1]}]', '# ' + 'x'.repeat(501), '# x\n' + 'y'.repeat(2001), ''])('rejects malformed or excessive PPT outlines', (value) => {
    expect(() => parseSlideOutline(value)).toThrow();
  });
});
