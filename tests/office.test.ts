import { describe, expect, it, vi } from 'vitest';
import { createDocumentAdapter, detectHost } from '../src/office/detect';
import { ExcelDocumentAdapter, fromTsv } from '../src/office/excel';
import { MockDocumentAdapter } from '../src/office/mock';
import { PowerPointDocumentAdapter } from '../src/office/powerpoint';
import { WordDocumentAdapter, type WordRunner } from '../src/office/word';
import { FakeWordDoc } from './fakeWord';

describe('MockDocumentAdapter', () => {
  const make = () => new MockDocumentAdapter('第一段 alpha。\n第二段 beta 内容。\n第三段 gamma。');

  it('reads selection, document and selection context', async () => {
    const doc = make();
    expect(doc.selectText('beta')).toBe(true);
    expect(await doc.getSelectedText()).toBe('beta');
    const ctx = await doc.getSelectionContext();
    expect(ctx.before.endsWith('第二段 ')).toBe(true);
    expect(ctx.after.startsWith(' 内容')).toBe(true);
    expect(await doc.getDocumentText({ maxChars: 5 })).toBe('第一段 a\n…[truncated]');
  });

  it('replaces selection and moves caret to the end of inserted text', async () => {
    const doc = make();
    doc.selectText('beta');
    await doc.replaceSelection('BETA!');
    expect(doc.getState().text).toContain('第二段 BETA! 内容');
    expect(await doc.getSelectedText()).toBe('');
  });

  it('inserts after the paragraph containing the selection', async () => {
    const doc = make();
    doc.selectText('alpha');
    await doc.insertAfterSelection('新段落');
    expect(doc.getState().text.split('\n')).toEqual(['第一段 alpha。', '新段落', '第二段 beta 内容。', '第三段 gamma。']);
  });

  it('adds comments anchored to the selection and requires one', async () => {
    const doc = make();
    await expect(doc.addComment('x')).rejects.toThrow(/选中/);
    doc.selectText('gamma');
    await doc.addComment('建议改写');
    expect(doc.getState().comments).toMatchObject([{ anchor: 'gamma', text: '建议改写' }]);
  });

  it('notifies subscribers on change and selection', () => {
    const doc = make();
    const onChange = vi.fn();
    const onSel = vi.fn();
    doc.subscribe(onChange);
    doc.onSelectionChanged(onSel);
    doc.select(0, 3);
    doc.select(0, 3); // no-op
    expect(onSel).toHaveBeenCalledOnce();
    doc.setText('short');
    expect(onChange).toHaveBeenCalledTimes(2);
  });
});

describe('WordDocumentAdapter (fake Word.run)', () => {
  const setup = (text: string, sel: string, opts: { comments?: boolean } = {}) => {
    const start = text.indexOf(sel);
    const fake = new FakeWordDoc(text, start, start + sel.length);
    const adapter = new WordDocumentAdapter({
      run: fake.run as unknown as WordRunner,
      isSetSupported: (name, v) => name === 'WordApi' && (v !== '1.4' || opts.comments !== false),
    });
    return { fake, adapter };
  };

  const TEXT = 'Intro paragraph.\nThe quick brown fox.\nClosing words.';

  it('reads the selection and the body with load/sync', async () => {
    const { fake, adapter } = setup('A\r\nB', 'B');
    expect(await adapter.getSelectedText()).toBe('B');
    expect(await adapter.getDocumentText()).toBe('A\nB');
    expect(fake.syncs).toBe(2);
  });

  it('reads selection context via expandTo', async () => {
    const { adapter } = setup(TEXT, 'quick brown');
    expect(await adapter.getSelectionContext()).toEqual({
      before: 'Intro paragraph.\nThe ',
      selection: 'quick brown',
      after: ' fox.\nClosing words.',
    });
  });

  it('replaces the selection and places the caret at its end', async () => {
    const { fake, adapter } = setup(TEXT, 'quick brown');
    await adapter.replaceSelection('slow red');
    expect(fake.text).toBe('Intro paragraph.\nThe slow red fox.\nClosing words.');
    expect(fake.lastSelect).toEqual({ start: 21, end: 29 });
  });

  it('inserts multi-line text as paragraphs after the selection paragraph', async () => {
    const { fake, adapter } = setup(TEXT, 'quick');
    await adapter.insertAfterSelection('Line A\nLine B');
    expect(fake.text.split('\n')).toEqual(['Intro paragraph.', 'The quick brown fox.', 'Line A', 'Line B', 'Closing words.']);
  });

  it('adds a comment on the selection', async () => {
    const { fake, adapter } = setup(TEXT, 'brown fox');
    expect(adapter.capabilities.addComment).toBe(true);
    await adapter.addComment('Consider a stronger verb.');
    expect(fake.comments).toEqual([{ anchor: 'brown fox', text: 'Consider a stronger verb.' }]);
  });

  it('refuses comments on an empty selection or unsupported hosts', async () => {
    const empty = setup(TEXT, '');
    await expect(empty.adapter.addComment('x')).rejects.toThrow(/选中/);
    const old = setup(TEXT, 'fox', { comments: false });
    expect(old.adapter.capabilities.addComment).toBe(false);
    await expect(old.adapter.addComment('x')).rejects.toThrow(/WordApi 1.4/);
  });
});

describe('host detection', () => {
  it('falls back to mock without Office.js', async () => {
    expect(await detectHost(undefined)).toEqual({ host: 'mock', reason: 'Office.js not loaded' });
  });

  it('maps Office hosts', async () => {
    const office = (host: string | null) => ({ onReady: async () => ({ host, platform: 'Mac' }) });
    expect(await detectHost(office('Word'))).toEqual({ host: 'word', platform: 'Mac' });
    expect((await detectHost(office('Excel'))).host).toBe('excel');
    expect((await detectHost(office('PowerPoint'))).host).toBe('powerpoint');
    expect(await detectHost(office('Outlook'))).toMatchObject({ host: 'mock', reason: 'Unsupported host: Outlook' });
    expect(await detectHost(office(null))).toMatchObject({ host: 'mock', reason: 'Not running inside Office' });
  });

  it('times out when Office.onReady never resolves', async () => {
    const office = { onReady: () => new Promise<never>(() => {}) };
    expect(await detectHost(office, 10)).toEqual({ host: 'mock', reason: 'Office.onReady timed out' });
  });

  it('creates an adapter per host with declared capabilities', () => {
    expect(createDocumentAdapter('mock')).toBeInstanceOf(MockDocumentAdapter);
    expect(createDocumentAdapter('excel')).toBeInstanceOf(ExcelDocumentAdapter);
    const ppt = createDocumentAdapter('powerpoint');
    expect(ppt).toBeInstanceOf(PowerPointDocumentAdapter);
    expect(ppt.capabilities.addComment).toBe(false);
  });

  it('parses TSV for Excel writes', () => {
    expect(fromTsv('a\tb\r\nc\n')).toEqual([['a', 'b'], ['c']]);
  });
});
