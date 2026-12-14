import { act, cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { ResolvedConnector } from '../src/core/chat';
import { ConversationStore } from '../src/core/conversations';
import {
  appendMapReduceToChat,
  clipParts,
  groupForReduce,
  MAP_REDUCE_TEMPLATES,
  MapReduceError,
  resolveTemplate,
  runMapReduce,
  runPool,
  type MapReduceProgress,
} from '../src/core/mapReduce';
import { ExcelDocumentAdapter } from '../src/office/excel';
import { MockDocumentAdapter } from '../src/office/mock';
import { RevisionNotFoundError, RevisionsUnsupportedError, revisionSnippet, supportsRevisions } from '../src/office/revisions';
import { WordDocumentAdapter, type WordRunner } from '../src/office/word';
import type { ChatRequest } from '../src/providers/types';
import { MemoryStorage, ProviderConfigStore } from '../src/providers/configStore';
import { App } from '../src/ui/App';
import { MapReducePanel } from '../src/ui/components/MapReducePanel';
import { RevisionPanel } from '../src/ui/components/RevisionPanel';
import { setPreferenceStorage } from '../src/ui/preferences';
import { openAIStream, recordingFetch, streamResponse } from './helpers';

/** A document of `n` sections, each ~`size` chars, so chunkText(budget=size+50) yields n chunks. */
function longDoc(n: number, size = 600): string {
  return Array.from({ length: n }, (_, i) => `# 第${i + 1}节\n${`内容${i + 1}。`.repeat(Math.ceil(size / 5)).slice(0, size)}\n`).join('');
}

const segOf = (req: ChatRequest) => Number(/【分段 (\d+)\//.exec(req.messages[0].content)?.[1] ?? 0);
const isMap = (req: ChatRequest) => req.messages[0].content.includes('【分段内容】');

function deferred<T = string>() {
  let resolve!: (v: T) => void;
  let reject!: (e: unknown) => void;
  const promise = new Promise<T>((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

const noSleep = () => Promise.resolve();

// ------------------------------------------------------------------------------------------------
// Map-Reduce engine
// ------------------------------------------------------------------------------------------------

describe('runMapReduce', () => {
  const template = MAP_REDUCE_TEMPLATES.summary;

  it('single segment: one map call, no reduce', async () => {
    const complete = vi.fn(async () => '短文摘要');
    const progress: MapReduceProgress[] = [];
    const res = await runMapReduce({ text: '一篇很短的文档。', provider: { complete }, template, onProgress: (p) => progress.push(p) });
    expect(res.output).toBe('短文摘要');
    expect(res.reduceRounds).toBe(0);
    expect(complete).toHaveBeenCalledTimes(1);
    expect(progress.at(-1)).toMatchObject({ phase: 'done', completed: 1, total: 1 });
  });

  it('multi segment: maps every chunk in order, then one final reduce with all partial results', async () => {
    const calls: ChatRequest[] = [];
    const complete = async (req: ChatRequest) => {
      calls.push(req);
      return isMap(req) ? `摘要${segOf(req)}` : '最终汇总';
    };
    const progress: MapReduceProgress[] = [];
    const res = await runMapReduce({ text: longDoc(4), provider: complete, template, budget: 700, onProgress: (p) => progress.push(p) });
    expect(res.output).toBe('最终汇总');
    expect(res.segments).toHaveLength(4);
    expect(res.reduceRounds).toBe(1);
    expect(res.requests).toBe(5);
    const reduce = calls.at(-1)!.messages[0].content;
    for (let i = 1; i <= 4; i++) expect(reduce).toContain(`摘要${i}`);
    expect(reduce.indexOf('摘要1')).toBeLessThan(reduce.indexOf('摘要4'));
    expect(reduce).toContain(template.reducePrompt);
    expect(calls[0].systemPrompt).toBeTruthy();
    expect(progress.some((p) => p.phase === 'map' && p.completed === 2)).toBe(true);
    expect(progress.some((p) => p.phase === 'reduce' && p.reduceRound === 1)).toBe(true);
    expect(progress.at(-1)?.phase).toBe('done');
    expect(res.segments[0].heading).toBe('第1节');
  });

  it('recursively reduces when map output exceeds the reduce budget', async () => {
    const calls: string[] = [];
    const complete = async (req: ChatRequest) => {
      const c = req.messages[0].content;
      calls.push(c);
      if (isMap(req)) return `段${segOf(req)}:` + 'x'.repeat(300);
      if (c.includes('若干连续分段')) return '合并' + 'y'.repeat(50);
      return 'FINAL';
    };
    const res = await runMapReduce({ text: longDoc(8), provider: complete, template, budget: 700, reduceBudget: 800 });
    expect(res.output).toBe('FINAL');
    expect(res.reduceRounds).toBeGreaterThanOrEqual(2);
    expect(res.clipped).toBe(false);
    expect(calls.filter((c) => c.includes('若干连续分段')).length).toBeGreaterThanOrEqual(2);
  });

  it('stops recursing at maxReduceRounds and clips instead of looping forever', async () => {
    // Intermediate reduces never shrink: without the cap this would recurse indefinitely.
    const complete = vi.fn(async (req: ChatRequest) => (isMap(req) ? 'm'.repeat(600) : req.messages[0].content.includes('若干连续分段') ? 'r'.repeat(900) : 'FINAL'));
    const res = await runMapReduce({ text: longDoc(6), provider: { complete }, template, budget: 700, reduceBudget: 600, maxReduceRounds: 3 });
    expect(res.output).toBe('FINAL');
    expect(res.reduceRounds).toBeLessThanOrEqual(3);
    expect(res.clipped).toBe(true);
    expect(complete.mock.calls.length).toBeLessThan(20);
  });

  it('respects the concurrency limit', async () => {
    let inFlight = 0;
    let peak = 0;
    const complete = async (req: ChatRequest) => {
      inFlight++;
      peak = Math.max(peak, inFlight);
      await new Promise((r) => setTimeout(r, 5));
      inFlight--;
      return isMap(req) ? 'ok' : 'done';
    };
    await runMapReduce({ text: longDoc(6), provider: complete, template, budget: 700, concurrency: 2 });
    expect(peak).toBe(2);
    peak = 0;
    await runMapReduce({ text: longDoc(4), provider: complete, template, budget: 700, concurrency: 1 });
    expect(peak).toBe(1);
  });

  it('retries a failing segment, then tolerates a permanent failure and reports it', async () => {
    const attempts = new Map<number, number>();
    const complete = async (req: ChatRequest) => {
      if (!isMap(req)) return `汇总:${req.messages[0].content.includes('第 3 段处理失败') ? '含失败说明' : ''}`;
      const s = segOf(req);
      attempts.set(s, (attempts.get(s) ?? 0) + 1);
      if (s === 2 && attempts.get(s) === 1) throw new Error('429 rate limited');
      if (s === 3) throw new Error('server 500');
      return `摘要${s}`;
    };
    const progress: MapReduceProgress[] = [];
    const sleep = vi.fn(noSleep);
    const res = await runMapReduce({ text: longDoc(4), provider: complete, template, budget: 700, retries: 1, sleep, onProgress: (p) => progress.push(p) });
    expect(attempts.get(2)).toBe(2);
    expect(attempts.get(3)).toBe(2);
    expect(sleep).toHaveBeenCalled();
    expect(res.failedSegments).toEqual([2]);
    expect(res.output).toBe('汇总:含失败说明');
    expect(res.segments[2]).toMatchObject({ status: 'error', error: 'server 500', attempts: 2 });
    expect(res.segments[1]).toMatchObject({ status: 'done', attempts: 2 });
    expect(progress.some((p) => p.segments[1].status === 'retrying')).toBe(true);
  });

  it('fails with ALL_SEGMENTS_FAILED when nothing succeeds, and TOO_MANY_FAILURES past the limit', async () => {
    const fail = async () => {
      throw new Error('boom');
    };
    await expect(runMapReduce({ text: longDoc(3), provider: fail, template, budget: 700, retries: 0 })).rejects.toMatchObject({ code: 'ALL_SEGMENTS_FAILED' });
    const someFail = async (req: ChatRequest) => {
      if (isMap(req) && segOf(req) <= 2) throw new Error('x');
      return 'ok';
    };
    await expect(runMapReduce({ text: longDoc(4), provider: someFail, template, budget: 700, retries: 0, concurrency: 1, maxFailedSegments: 1 })).rejects.toMatchObject({
      code: 'TOO_MANY_FAILURES',
    });
  });

  it('aborts mid-run: pending segments never start and the signal reaches in-flight requests', async () => {
    const ctrl = new AbortController();
    const seen: number[] = [];
    const signals: AbortSignal[] = [];
    const complete = (req: ChatRequest) => {
      seen.push(segOf(req));
      signals.push(req.signal!);
      if (seen.length === 2) queueMicrotask(() => ctrl.abort());
      return new Promise<string>((resolve, reject) => {
        req.signal?.addEventListener('abort', () => reject(Object.assign(new Error('aborted'), { name: 'AbortError' })));
        setTimeout(() => resolve('late'), 50);
      });
    };
    const err = await runMapReduce({ text: longDoc(6), provider: complete, template, budget: 700, concurrency: 2, signal: ctrl.signal }).catch((e) => e);
    expect(err).toBeInstanceOf(MapReduceError);
    expect(err.code).toBe('ABORTED');
    expect(seen).toEqual([1, 2]);
    expect(signals.every((s) => s.aborted)).toBe(true);
  });

  it('rejects immediately when already aborted, and on empty input', async () => {
    const ctrl = new AbortController();
    ctrl.abort();
    const complete = vi.fn(async () => 'x');
    await expect(runMapReduce({ text: longDoc(2), provider: complete, template, signal: ctrl.signal })).rejects.toMatchObject({ code: 'ABORTED' });
    await expect(runMapReduce({ text: '   ', provider: complete, template })).rejects.toMatchObject({ code: 'EMPTY_INPUT' });
    expect(complete).not.toHaveBeenCalled();
  });

  it('wraps a failing final reduce as REDUCE_FAILED', async () => {
    const complete = async (req: ChatRequest) => {
      if (isMap(req)) return 'ok';
      throw new Error('reduce down');
    };
    await expect(runMapReduce({ text: longDoc(3), provider: complete, template, budget: 700, retries: 0 })).rejects.toMatchObject({ code: 'REDUCE_FAILED' });
  });

  it('custom templates require both prompts and are used verbatim', async () => {
    expect(() => resolveTemplate('custom', { mapPrompt: 'a' })).toThrow(MapReduceError);
    const t = resolveTemplate('custom', { mapPrompt: '提取日期', reducePrompt: '整理时间线' });
    const calls: string[] = [];
    await runMapReduce({ text: longDoc(2), provider: async (r) => (calls.push(r.messages[0].content), 'x'), template: t, budget: 700 });
    expect(calls[0]).toContain('提取日期');
    expect(calls.at(-1)).toContain('整理时间线');
    expect(resolveTemplate('review').label).toBe('全文问题审阅');
  });
});

describe('map-reduce helpers', () => {
  it('groupForReduce always shrinks the part count', () => {
    const parts = Array.from({ length: 7 }, () => 'p'.repeat(400));
    const groups = groupForReduce(parts, 500);
    expect(groups.every((g) => g.length >= 2)).toBe(true);
    expect(groups.flat()).toHaveLength(7);
    expect(groups.length).toBeLessThan(7);
  });

  it('clipParts fits the budget', () => {
    const out = clipParts(['a'.repeat(1000), 'b'.repeat(1000)], 600);
    expect(out.join('').length).toBeLessThan(800);
    expect(out[0]).toContain('[已截断]');
  });

  it('runPool waits for all lanes and surfaces errors', async () => {
    const done: number[] = [];
    await expect(
      runPool([1, 2, 3], 2, async (n) => {
        if (n === 1) throw new Error('first');
        await new Promise((r) => setTimeout(r, 5));
        done.push(n);
      }),
    ).rejects.toThrow('first');
    expect(done).toContain(2);
  });

  it('appendMapReduceToChat adds a user + assistant turn with failure notes', async () => {
    const store = new ConversationStore(new MemoryStorage());
    const res = await runMapReduce({
      text: longDoc(3),
      provider: async (r) => {
        if (isMap(r) && segOf(r) === 2) throw new Error('x');
        return '结果';
      },
      template: MAP_REDUCE_TEMPLATES.keypoints,
      budget: 700,
      retries: 0,
    });
    const { turn } = appendMapReduceToChat(store, res, { connectorName: 'Fake', model: 'm1', totalChars: 1800 });
    const msgs = store.getActive()!.messages;
    expect(msgs[0]).toMatchObject({ role: 'user', content: '长文档 Map-Reduce · 关键要点 / 行动项（3 段，共 1,800 字）' });
    expect(turn).toMatchObject({ role: 'assistant', status: 'done', connectorName: 'Fake', suggestedApply: 'insertAfter' });
    expect(turn.content).toContain('第 2 段处理失败');
  });
});

// ------------------------------------------------------------------------------------------------
// Revisions: Mock adapter
// ------------------------------------------------------------------------------------------------

async function mockWithRevisions() {
  const doc = new MockDocumentAdapter('Alpha beta gamma.\nSecond line.', { now: () => Date.UTC(2026, 0, 2), author: 'AI' });
  doc.selectText('beta');
  await doc.replaceSelection('BETA', { trackChanges: true });
  doc.selectText('Second line.');
  await doc.insertAfterSelection('Added line.', { trackChanges: true });
  return doc;
}

describe('MockDocumentAdapter revision management', () => {
  it('lists replace revisions as a deletion + insertion and pure inserts as one insertion', async () => {
    const doc = await mockWithRevisions();
    expect(supportsRevisions(doc)).toBe(true);
    const list = await doc.listRevisions();
    expect(list.map((r) => [r.id, r.type, r.text])).toEqual([
      ['m1-del', 'deletion', 'beta'],
      ['m1-ins', 'insertion', 'BETA'],
      ['m2-ins', 'insertion', '\nAdded line.'],
    ]);
    expect(list[0]).toMatchObject({ author: 'AI', date: '2026-01-02T00:00:00.000Z', snippet: 'beta' });
  });

  it('accepting keeps the text; rejecting an insertion removes it and shifts later revisions', async () => {
    const doc = await mockWithRevisions();
    await doc.acceptRevision('m1-del');
    expect(doc.getState().text).toBe('Alpha BETA gamma.\nSecond line.\nAdded line.');
    expect((await doc.listRevisions()).map((r) => r.id)).toEqual(['m1-ins', 'm2-ins']);
    await doc.rejectRevision('m1-ins');
    expect(doc.getState().text).toBe('Alpha  gamma.\nSecond line.\nAdded line.');
    await doc.rejectRevision('m2-ins');
    expect(doc.getState().text).toBe('Alpha  gamma.\nSecond line.');
    expect(await doc.listRevisions()).toEqual([]);
  });

  it('rejecting a deletion restores the original text in front of its replacement', async () => {
    const doc = await mockWithRevisions();
    await doc.rejectRevision('m1-del');
    expect(doc.getState().text).toBe('Alpha betaBETA gamma.\nSecond line.\nAdded line.');
    await doc.rejectRevision('m1-ins');
    expect(doc.getState().text).toBe('Alpha beta gamma.\nSecond line.\nAdded line.');
    // the later insertion still points at its own text
    expect(doc.selectRevision(2)).toBe(true);
    expect(await doc.getSelectedText()).toBe('\nAdded line.');
  });

  it('rejecting the insertion half of a replace leaves a pending deletion', async () => {
    const doc = await mockWithRevisions();
    await doc.rejectRevision('m1-ins');
    expect(doc.getState().text).toBe('Alpha  gamma.\nSecond line.\nAdded line.');
    expect(doc.getState().revisions[0]).toMatchObject({ type: 'delete', deleted: 'beta', inserted: '' });
    await doc.rejectRevision('m1-del');
    expect(doc.getState().text).toBe('Alpha beta gamma.\nSecond line.\nAdded line.');
  });

  it('accept all / reject all', async () => {
    const a = await mockWithRevisions();
    expect(await a.acceptAllRevisions()).toBe(3);
    expect(a.getState().text).toBe('Alpha BETA gamma.\nSecond line.\nAdded line.');
    expect(await a.listRevisions()).toEqual([]);
    expect(await a.acceptAllRevisions()).toBe(0);

    const r = await mockWithRevisions();
    const changes = vi.fn();
    r.subscribe(changes);
    expect(await r.rejectAllRevisions()).toBe(3);
    expect(r.getState().text).toBe('Alpha beta gamma.\nSecond line.');
    expect(r.getState().revisions).toEqual([]);
    expect(changes).toHaveBeenCalled();
  });

  it('unknown or already-resolved ids raise RevisionNotFoundError', async () => {
    const doc = await mockWithRevisions();
    await doc.acceptRevision('m1-ins');
    await expect(doc.acceptRevision('m1-ins')).rejects.toBeInstanceOf(RevisionNotFoundError);
    await expect(doc.rejectRevision('nope')).rejects.toMatchObject({ code: 'REVISION_NOT_FOUND' });
  });
});

// ------------------------------------------------------------------------------------------------
// Revisions: Word adapter with a fake Word.run
// ------------------------------------------------------------------------------------------------

interface FakeTc {
  author: string;
  date: Date;
  text: string;
  type: string;
}

function fakeWordRevisions(initial: FakeTc[]) {
  const state = { changes: [...initial], accepted: [] as string[], rejected: [] as string[], syncs: 0 };
  const run = async (batch: (ctx: any) => Promise<unknown>) => {
    const ctx = {
      sync: async () => void state.syncs++,
      document: {
        body: {
          getTrackedChanges() {
            const snapshot = [...state.changes];
            return {
              items: snapshot.map((c) => ({
                ...c,
                accept: () => {
                  state.accepted.push(c.text);
                  state.changes = state.changes.filter((x) => x !== c);
                },
                reject: () => {
                  state.rejected.push(c.text);
                  state.changes = state.changes.filter((x) => x !== c);
                },
              })),
              load: vi.fn(),
              acceptAll: () => {
                state.accepted.push(...state.changes.map((c) => c.text));
                state.changes = [];
              },
              rejectAll: () => {
                state.rejected.push(...state.changes.map((c) => c.text));
                state.changes = [];
              },
            };
          },
        },
      },
    };
    return batch(ctx);
  };
  return { state, run: run as unknown as WordRunner };
}

const TCS: FakeTc[] = [
  { author: 'Ann', date: new Date('2026-03-01T08:00:00Z'), text: 'new words\r', type: 'Added' },
  { author: 'Bob', date: new Date('2026-03-02T08:00:00Z'), text: 'old words', type: 'Deleted' },
  { author: 'Cy', date: new Date('2026-03-03T08:00:00Z'), text: '', type: 'Formatted' },
];

describe('WordDocumentAdapter revision management (fake Word.run)', () => {
  const adapter = (fake: ReturnType<typeof fakeWordRevisions>, v16 = true) =>
    new WordDocumentAdapter({ run: fake.run, isSetSupported: (n, v) => n === 'WordApi' && (v !== '1.6' || v16) });

  it('detects WordApi 1.6 and maps tracked changes to DocumentRevision', async () => {
    const fake = fakeWordRevisions(TCS);
    const a = adapter(fake);
    expect(a.capabilities.manageRevisions).toBe(true);
    expect(supportsRevisions(a)).toBe(true);
    const list = await a.listRevisions();
    expect(list.map((r) => [r.type, r.author, r.text])).toEqual([
      ['insertion', 'Ann', 'new words\n'],
      ['deletion', 'Bob', 'old words'],
      ['other', 'Cy', ''],
    ]);
    expect(list[0].date).toBe('2026-03-01T08:00:00.000Z');
    expect(list[0].snippet).toBe('new words');
    expect(new Set(list.map((r) => r.id)).size).toBe(3);
  });

  it('accepts / rejects a single revision by id and detects stale ids', async () => {
    const fake = fakeWordRevisions(TCS);
    const a = adapter(fake);
    const [ins, del] = await a.listRevisions();
    await a.rejectRevision(del.id);
    expect(fake.state.rejected).toEqual(['old words']);
    // the list changed: the old id of the formatting change (index 2) is now stale
    await expect(a.acceptRevision(ins.id)).rejects.toBeInstanceOf(RevisionNotFoundError);
    await a.acceptRevision((await a.listRevisions())[0].id);
    expect(fake.state.accepted).toEqual(['new words\r']);
    const stale = 'w2-zzz';
    await expect(a.acceptRevision(stale)).rejects.toBeInstanceOf(RevisionNotFoundError);
    expect(await a.listRevisions()).toHaveLength(1);
  });

  it('accept all / reject all return the count', async () => {
    const f1 = fakeWordRevisions(TCS);
    expect(await adapter(f1).acceptAllRevisions()).toBe(3);
    expect(f1.state.changes).toEqual([]);
    const f2 = fakeWordRevisions(TCS.slice(0, 2));
    expect(await adapter(f2).rejectAllRevisions()).toBe(2);
    expect(f2.state.rejected).toEqual(['new words\r', 'old words']);
    expect(await adapter(fakeWordRevisions([])).acceptAllRevisions()).toBe(0);
  });

  it('does not resolve a second identical revision when the first id is reused', async () => {
    const fake = fakeWordRevisions([TCS[0], { ...TCS[0] }]);
    const a = adapter(fake);
    const [first] = await a.listRevisions();
    await a.acceptRevision(first.id);
    await expect(a.rejectRevision(first.id)).rejects.toBeInstanceOf(RevisionNotFoundError);
    expect(fake.state.changes).toHaveLength(1);
  });

  it('degrades with a structured error on hosts without WordApi 1.6', async () => {
    const fake = fakeWordRevisions(TCS);
    const a = adapter(fake, false);
    expect(a.capabilities.manageRevisions).toBe(false);
    expect(supportsRevisions(a)).toBe(false);
    const err = await a.listRevisions().catch((e) => e);
    expect(err).toBeInstanceOf(RevisionsUnsupportedError);
    expect(err).toMatchObject({ code: 'REVISIONS_UNSUPPORTED', requirement: 'WordApi 1.6' });
    await expect(a.acceptRevision('x')).rejects.toBeInstanceOf(RevisionsUnsupportedError);
    await expect(a.rejectAllRevisions()).rejects.toBeInstanceOf(RevisionsUnsupportedError);
    expect(fake.state.syncs).toBe(0);
  });

  it('non-Word hosts do not advertise revision management', () => {
    expect(supportsRevisions(new ExcelDocumentAdapter())).toBe(false);
    expect(revisionSnippet('a\n\n b   c', 3)).toBe('a b…');
  });
});

// ------------------------------------------------------------------------------------------------
// UI
// ------------------------------------------------------------------------------------------------

beforeEach(() => setPreferenceStorage(new MemoryStorage()));
afterEach(() => {
  cleanup();
  setPreferenceStorage(undefined);
});

describe('RevisionPanel', () => {
  it('lists revisions with styles, accepts / rejects one, and bulk-accepts', async () => {
    const doc = await mockWithRevisions();
    render(<RevisionPanel adapter={doc} />);
    const items = await screen.findAllByTestId('revision-item');
    expect(items).toHaveLength(3);
    expect(items[0].className).toContain('deletion');
    expect(items[0].querySelector('del')?.textContent).toBe('beta');
    expect(items[1].querySelector('ins')?.textContent).toBe('BETA');
    expect(screen.getByTestId('revision-count').textContent).toContain('3 条待处理');

    fireEvent.click(screen.getByRole('button', { name: '拒绝修订：beta' }));
    await waitFor(() => expect(screen.getAllByTestId('revision-item')).toHaveLength(2));
    expect(doc.getState().text).toContain('betaBETA');
    expect(screen.getByRole('status').textContent).toContain('已拒绝修订');

    fireEvent.click(screen.getByRole('button', { name: '接受修订：BETA' }));
    await waitFor(() => expect(screen.getAllByTestId('revision-item')).toHaveLength(1));

    fireEvent.click(screen.getByRole('button', { name: '全部接受' }));
    await waitFor(() => expect(screen.queryAllByTestId('revision-item')).toHaveLength(0));
    expect(screen.getByRole('status').textContent).toContain('已全部接受（1 条）');
    expect(screen.getByText(/没有待处理的修订/)).toBeTruthy();
    expect((screen.getByRole('button', { name: '全部拒绝' }) as HTMLButtonElement).disabled).toBe(true);
  });

  it('reject all rolls the document back and refresh picks up new revisions', async () => {
    const doc = await mockWithRevisions();
    render(<RevisionPanel adapter={doc} />);
    await screen.findAllByTestId('revision-item');
    fireEvent.click(screen.getByRole('button', { name: '全部拒绝' }));
    await waitFor(() => expect(doc.getState().text).toBe('Alpha beta gamma.\nSecond line.'));
    await waitFor(() => expect(screen.queryAllByTestId('revision-item')).toHaveLength(0));
    // new tracked write: the mock subscription refreshes the list automatically
    await act(async () => {
      doc.selectText('gamma');
      await doc.replaceSelection('GAMMA', { trackChanges: true });
    });
    await waitFor(() => expect(screen.getAllByTestId('revision-item')).toHaveLength(2));
  });

  it('shows errors from the host and an unsupported-host notice', async () => {
    const fake = fakeWordRevisions(TCS);
    const word = new WordDocumentAdapter({ run: fake.run, isSetSupported: () => true });
    render(<RevisionPanel adapter={word} />);
    await screen.findAllByTestId('revision-item');
    fake.state.changes = [];
    fireEvent.click(screen.getAllByRole('button', { name: /^接受修订/ })[0]);
    await waitFor(() => expect(screen.getByRole('alert').textContent).toContain('找不到该修订'));
    await waitFor(() => expect(screen.queryAllByTestId('revision-item')).toHaveLength(0));
    cleanup();

    render(<RevisionPanel adapter={new WordDocumentAdapter({ run: fake.run, isSetSupported: (_n, v) => v !== '1.6' })} />);
    expect(screen.getByTestId('revisions-unsupported').textContent).toContain('WordApi 1.6');
  });
});

function fakeConnector(complete: (req: ChatRequest) => Promise<string>): ResolvedConnector {
  return {
    config: { id: 'c1', name: 'Fake', kind: 'openai-compatible', baseUrl: 'https://x', apiKey: 'k', model: 'fake-1' },
    provider: { complete } as unknown as ResolvedConnector['provider'],
  };
}

describe('MapReducePanel', () => {
  it('runs with progress, collapsible partial results, writes the result to chat and back to the document', async () => {
    const doc = new MockDocumentAdapter(longDoc(3, 2500));
    const store = new ConversationStore(new MemoryStorage());
    const gates = [deferred(), deferred(), deferred()];
    const complete = (req: ChatRequest) => (isMap(req) ? gates[segOf(req) - 1].promise : Promise.resolve('## 全文摘要\n\n- 要点'));
    const onOpenChat = vi.fn();
    render(<MapReducePanel document={doc} store={store} resolveConnector={() => fakeConnector(complete)} onOpenChat={onOpenChat} retryDelayMs={0} />);

    fireEvent.change(screen.getByRole('combobox', { name: '分段预算' }), { target: { value: '4000' } });
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    await waitFor(() => expect(screen.getAllByTestId('mapreduce-segment')).toHaveLength(3));
    expect(screen.getByTestId('mapreduce-docinfo').textContent).toContain('3 段');
    expect(screen.getByRole('button', { name: '取消' })).toBeTruthy();
    // default concurrency 2: segments 1 and 2 are running, 3 waits
    expect(screen.getAllByTestId('mapreduce-segment').map((s) => s.querySelector('.mr-status')?.textContent)).toEqual(['处理中', '处理中', '等待']);

    await act(async () => gates[0].resolve('第一段摘要'));
    await waitFor(() => expect(screen.getByTestId('mapreduce-phase').textContent).toContain('已完成 1/3 段'));
    const first = screen.getAllByTestId('mapreduce-segment')[0];
    expect(within(first).getByText('第一段摘要')).toBeTruthy();
    expect(first.querySelector('details')).toBeTruthy();

    await act(async () => {
      gates[1].resolve('第二段摘要');
      gates[2].resolve('第三段摘要');
    });
    const result = await screen.findByTestId('mapreduce-result');
    expect(within(result).getByText('全文摘要')).toBeTruthy();
    expect(screen.getByRole('progressbar').getAttribute('aria-valuenow')).toBe('100');

    const msgs = store.getActive()!.messages;
    expect(msgs.map((m) => m.role)).toEqual(['user', 'assistant']);
    expect(msgs[1]).toMatchObject({ status: 'done', model: 'fake-1' });

    doc.select(0, 0);
    fireEvent.click(within(result).getByRole('button', { name: '插入到文档' }));
    await waitFor(() => expect(screen.getByText('✓ 已插入到文档')).toBeTruthy());
    expect(doc.getState().text).toContain('全文摘要');
    fireEvent.click(within(result).getByRole('button', { name: '在会话中查看' }));
    expect(onOpenChat).toHaveBeenCalled();
  });

  it('cancels a running job without touching the chat', async () => {
    const doc = new MockDocumentAdapter(longDoc(3, 2500));
    const store = new ConversationStore(new MemoryStorage());
    const signals: AbortSignal[] = [];
    const complete = (req: ChatRequest) =>
      new Promise<string>((_res, rej) => {
        signals.push(req.signal!);
        req.signal?.addEventListener('abort', () => rej(Object.assign(new Error('aborted'), { name: 'AbortError' })));
      });
    render(<MapReducePanel document={doc} store={store} resolveConnector={() => fakeConnector(complete)} />);
    fireEvent.change(screen.getByRole('combobox', { name: '分段预算' }), { target: { value: '4000' } });
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    await waitFor(() => expect(signals.length).toBe(2));
    fireEvent.click(screen.getByRole('button', { name: '取消' }));
    await waitFor(() => expect(screen.getByText('已取消，未生成汇总结果')).toBeTruthy());
    expect(signals.every((s) => s.aborted)).toBe(true);
    expect(screen.getByRole('button', { name: '开始处理全文' })).toBeTruthy();
    expect(store.getActive()).toBeFalsy();
  });

  it('validates custom prompts and a missing connector', async () => {
    const doc = new MockDocumentAdapter('短文。');
    const store = new ConversationStore(new MemoryStorage());
    const onOpenConnectors = vi.fn();
    const { rerender } = render(<MapReducePanel document={doc} store={store} resolveConnector={() => undefined} onOpenConnectors={onOpenConnectors} />);
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    expect(screen.getByRole('alert').textContent).toContain('连接器');
    fireEvent.click(screen.getByRole('button', { name: '去添加' }));
    expect(onOpenConnectors).toHaveBeenCalled();

    const complete = vi.fn(async () => '时间线');
    rerender(<MapReducePanel document={doc} store={store} resolveConnector={() => fakeConnector(complete)} />);
    fireEvent.change(screen.getByRole('combobox', { name: 'Map-Reduce 模板' }), { target: { value: 'custom' } });
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    expect(screen.getByRole('alert').textContent).toContain('Map 与 Reduce');
    fireEvent.change(screen.getByRole('textbox', { name: 'Map 提示词' }), { target: { value: '提取日期' } });
    fireEvent.change(screen.getByRole('textbox', { name: 'Reduce 提示词' }), { target: { value: '整理时间线' } });
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    await screen.findByTestId('mapreduce-result');
    expect((complete.mock.calls[0] as unknown as [ChatRequest])[0].messages[0].content).toContain('提取日期');
  });
});

describe('App integration', () => {
  function renderApp(text: string) {
    const adapter = new MockDocumentAdapter(text);
    const store = new ProviderConfigStore(new MemoryStorage());
    const conversations = new ConversationStore(new MemoryStorage());
    store.upsert({ name: 'DeepSeek', kind: 'openai-compatible', baseUrl: 'https://api.deepseek.com/v1', apiKey: 'sk-test-123456', model: 'deepseek-chat' });
    const rec = recordingFetch((c) => {
      const content: string = c.body.messages.at(-1).content;
      return streamResponse([openAIStream([content.includes('【分段内容】') ? '分段摘要' : '全文最终汇总'])]);
    });
    render(<App adapter={adapter} hostInfo={{ host: 'mock', reason: 'test' }} store={store} conversations={conversations} fetchImpl={rec.fetchImpl} />);
    return { adapter, conversations, calls: rec.calls };
  }

  it('opens Map-Reduce from the long-document picker and lands the result in the chat', async () => {
    const { conversations, calls } = renderApp(longDoc(3, 5000));
    fireEvent.click(screen.getByRole('button', { name: '+ 全文' }));
    fireEvent.click(await screen.findByRole('button', { name: 'Map-Reduce 全文汇总' }));
    expect(screen.getByRole('tab', { name: '长文汇总' }).getAttribute('aria-selected')).toBe('true');
    fireEvent.click(screen.getByRole('button', { name: '开始处理全文' }));
    await screen.findByTestId('mapreduce-result');
    expect(calls.length).toBeGreaterThanOrEqual(3);
    fireEvent.click(screen.getByRole('button', { name: '在会话中查看' }));
    await waitFor(() => expect(screen.getAllByTestId('message-assistant')[0].textContent).toContain('全文最终汇总'));
    expect(conversations.getActive()!.messages).toHaveLength(2);
  });

  it('reviews revisions from the 修订审阅 tab', async () => {
    const { adapter } = renderApp('Alpha beta gamma.');
    await act(async () => {
      adapter.selectText('beta');
      await adapter.replaceSelection('BETA', { trackChanges: true });
    });
    fireEvent.click(screen.getByRole('tab', { name: '修订审阅' }));
    const panel = await screen.findByTestId('revision-panel');
    await waitFor(() => expect(within(panel).getAllByTestId('revision-item')).toHaveLength(2));
    fireEvent.click(within(panel).getByRole('button', { name: '全部拒绝' }));
    await waitFor(() => expect(adapter.getState().text).toBe('Alpha beta gamma.'));
    fireEvent.click(screen.getByRole('tab', { name: '对话' }));
    expect(screen.getByRole('textbox', { name: '消息输入' })).toBeTruthy();
  });
});
