import { describe, expect, it, vi } from 'vitest';
import { DocumentAssistant } from '../src/core/assistant';
import { ExcelDocumentAdapter } from '../src/office/excel';
import { MockDocumentAdapter } from '../src/office/mock';
import { PowerPointDocumentAdapter } from '../src/office/powerpoint';
import { TrackChangesUnsupportedError } from '../src/office/types';
import { TRACK_ALL, WordDocumentAdapter, type WordRunner } from '../src/office/word';
import { FakeWordDoc } from './fakeWord';

const TEXT = 'Intro paragraph.\nThe quick brown fox.\nClosing words.';

function setup(sel: string, opts: { wordApi15?: boolean; mode?: string } = {}) {
  const start = TEXT.indexOf(sel);
  const fake = new FakeWordDoc(TEXT, start, start + sel.length);
  if (opts.mode) fake.changeTrackingMode = opts.mode;
  const isSetSupported = vi.fn((name: string, v: string) => name === 'WordApi' && (v !== '1.5' || opts.wordApi15 !== false));
  const adapter = new WordDocumentAdapter({ run: fake.run as unknown as WordRunner, isSetSupported });
  return { fake, adapter, isSetSupported };
}

describe('WordDocumentAdapter track changes (fake Word.run)', () => {
  it('detects support through WordApi 1.5', () => {
    const { adapter, isSetSupported } = setup('quick');
    expect(adapter.capabilities.trackChanges).toBe(true);
    expect(isSetSupported).toHaveBeenCalledWith('WordApi', '1.5');
    expect(setup('quick', { wordApi15: false }).adapter.capabilities.trackChanges).toBe(false);
    expect(TRACK_ALL).toBe('TrackAll');
  });

  it('replaces under TrackAll and restores the original mode', async () => {
    const { fake, adapter } = setup('quick brown', { mode: 'TrackMineOnly' });
    await adapter.replaceSelection('slow red', { trackChanges: true });
    expect(fake.text).toBe('Intro paragraph.\nThe slow red fox.\nClosing words.');
    expect(fake.writeModes).toEqual(['TrackAll']);
    expect(fake.modeLog).toEqual(['TrackAll', 'TrackMineOnly']);
    expect(fake.changeTrackingMode).toBe('TrackMineOnly');
  });

  it('inserts paragraphs under TrackAll and switches tracking back off', async () => {
    const { fake, adapter } = setup('quick');
    await adapter.insertAfterSelection('Line A\nLine B', { trackChanges: true });
    expect(fake.text.split('\n')).toEqual(['Intro paragraph.', 'The quick brown fox.', 'Line A', 'Line B', 'Closing words.']);
    expect(fake.writeModes).toEqual(['TrackAll', 'TrackAll']);
    expect(fake.changeTrackingMode).toBe('Off');
  });

  it('restores the original mode when the write throws', async () => {
    const { fake, adapter } = setup('quick', { mode: 'Off' });
    fake.failNextWrite = new Error('InvalidArgument');
    await expect(adapter.replaceSelection('x', { trackChanges: true })).rejects.toThrow('InvalidArgument');
    expect(fake.modeLog).toEqual(['TrackAll', 'Off']);
    expect(fake.changeTrackingMode).toBe('Off');
    expect(fake.text).toBe(TEXT);
  });

  it('retries the restore in a fresh context when the in-batch restore sync fails', async () => {
    const { fake, adapter } = setup('quick', { mode: 'Off' });
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    // syncs: 1 load mode, 2 switch on, 3 write, 4 restore (fails) → second Word.run restores.
    fake.failSyncs.add(4);
    await adapter.replaceSelection('fast', { trackChanges: true });
    expect(fake.runs).toBe(2);
    expect(fake.modeLog).toEqual(['TrackAll', 'Off', 'Off']);
    expect(fake.changeTrackingMode).toBe('Off');
    expect(warn).not.toHaveBeenCalled();
    warn.mockRestore();
  });

  it('keeps the original error when the write and the restore both fail', async () => {
    const { fake, adapter } = setup('quick', { mode: 'TrackAll' });
    fake.failSyncs.add(3).add(4);
    await expect(adapter.replaceSelection('x', { trackChanges: true })).rejects.toThrow('sync #3 failed');
    expect(fake.runs).toBe(2);
    expect(fake.changeTrackingMode).toBe('TrackAll');
  });

  it('does not touch changeTrackingMode for normal writes', async () => {
    const { fake, adapter } = setup('quick');
    await adapter.replaceSelection('slow');
    await adapter.insertAfterSelection('more', { trackChanges: false });
    expect(fake.modeLog).toEqual([]);
    expect(fake.writeModes).toEqual(['Off', 'Off']);
  });

  it('rejects tracked writes with a structured error when WordApi 1.5 is missing', async () => {
    const { fake, adapter } = setup('quick', { wordApi15: false });
    const err = await adapter.replaceSelection('x', { trackChanges: true }).catch((e) => e);
    expect(err).toBeInstanceOf(TrackChangesUnsupportedError);
    expect(err).toMatchObject({ code: 'TRACK_CHANGES_UNSUPPORTED', host: 'word', requirement: 'WordApi 1.5' });
    expect(err.message).toMatch(/WordApi 1\.5/);
    await expect(adapter.insertAfterSelection('x', { trackChanges: true })).rejects.toBeInstanceOf(TrackChangesUnsupportedError);
    expect(fake.runs).toBe(0);
    expect(fake.text).toBe(TEXT);
    // untracked writes still work on old hosts
    await adapter.replaceSelection('slow');
    expect(fake.text).toContain('The slow brown');
  });
});

describe('MockDocumentAdapter revisions', () => {
  const make = () => new MockDocumentAdapter('第一段 alpha。\n第二段 beta 内容。\n第三段 gamma。', { now: () => 1_700_000_000_000, author: 'AI' });

  it('records tracked replacements and insertions with ranges', async () => {
    const doc = make();
    expect(doc.capabilities.trackChanges).toBe(true);
    doc.selectText('beta');
    await doc.replaceSelection('BETA', { trackChanges: true });
    doc.selectText('alpha');
    await doc.insertAfterSelection('新段落', { trackChanges: true });
    const { revisions, text } = doc.getState();
    expect(text.split('\n')).toEqual(['第一段 alpha。', '新段落', '第二段 BETA 内容。', '第三段 gamma。']);
    expect(revisions).toEqual([
      { id: 1, type: 'replace', deleted: 'beta', inserted: 'BETA', start: 19, end: 23, author: 'AI', timestamp: 1_700_000_000_000 },
      { id: 2, type: 'insert', deleted: '', inserted: '\n新段落', start: 10, end: 14, author: 'AI', timestamp: 1_700_000_000_000 },
    ]);
  });

  it('records a replacement of an empty selection as an insertion, and none for untracked writes', async () => {
    const doc = make();
    doc.select(0, 0);
    await doc.replaceSelection('前言', { trackChanges: true });
    await doc.replaceSelection('无修订');
    expect(doc.getState().revisions).toMatchObject([{ type: 'insert', deleted: '', inserted: '前言', start: 0, end: 2 }]);
  });

  it('keeps earlier revision ranges in sync with later writes', async () => {
    const doc = make();
    doc.selectText('gamma');
    await doc.replaceSelection('GAMMA', { trackChanges: true });
    doc.selectText('alpha');
    await doc.replaceSelection('ALPHA-LONGER');
    expect(doc.selectRevision(1)).toBe(true);
    expect(await doc.getSelectedText()).toBe('GAMMA');
  });

  it('selects the text of a revision and clears records', async () => {
    const doc = make();
    const onSel = vi.fn();
    doc.onSelectionChanged(onSel);
    doc.selectText('gamma');
    await doc.replaceSelection('GAMMA!', { trackChanges: true });
    onSel.mockClear();
    expect(doc.selectRevision(1)).toBe(true);
    expect(await doc.getSelectedText()).toBe('GAMMA!');
    expect(onSel).toHaveBeenCalledOnce();
    expect(doc.selectRevision(99)).toBe(false);
    const onChange = vi.fn();
    doc.subscribe(onChange);
    doc.clearRevisions();
    expect(doc.getState().revisions).toEqual([]);
    expect(doc.getState().text).toContain('GAMMA!');
    expect(onChange).toHaveBeenCalledOnce();
  });

  it('getState returns a copy of the revisions array', async () => {
    const doc = make();
    doc.selectText('alpha');
    await doc.replaceSelection('A', { trackChanges: true });
    doc.getState().revisions.pop();
    expect(doc.getState().revisions).toHaveLength(1);
  });
});

describe('track changes through DocumentAssistant', () => {
  it('passes the option through and refuses it on hosts without support', async () => {
    const mock = new MockDocumentAdapter('abc def');
    mock.selectText('def');
    const assistant = new DocumentAssistant(mock, () => undefined);
    await assistant.apply('DEF', 'replace', { trackChanges: true });
    expect(mock.getState().revisions).toHaveLength(1);

    const excel = new ExcelDocumentAdapter();
    expect(excel.capabilities.trackChanges).toBe(false);
    await expect(new DocumentAssistant(excel, () => undefined).apply('x', 'replace', { trackChanges: true })).rejects.toBeInstanceOf(TrackChangesUnsupportedError);
    await expect(excel.insertAfterSelection('x', { trackChanges: true })).rejects.toMatchObject({ code: 'TRACK_CHANGES_UNSUPPORTED', host: 'excel' });
    const ppt = new PowerPointDocumentAdapter();
    expect(ppt.capabilities.trackChanges).toBe(false);
    await expect(ppt.replaceSelection('x', { trackChanges: true })).rejects.toBeInstanceOf(TrackChangesUnsupportedError);
  });

  it('ignores the flag for comments', async () => {
    const mock = new MockDocumentAdapter('abc def');
    mock.selectText('abc');
    const spy = vi.spyOn(mock, 'addComment');
    await new DocumentAssistant(mock, () => undefined).apply('note', 'comment', { trackChanges: true });
    expect(spy).toHaveBeenCalledWith('note');
  });
});
