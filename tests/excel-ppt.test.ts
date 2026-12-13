import { readFileSync } from 'node:fs';
import { describe, expect, it, afterEach, vi } from 'vitest';
import { actionsForHost, BUILTIN_ACTIONS } from '../src/core/actions';
import { DocumentAssistant } from '../src/core/assistant';
import { textForApply } from '../src/core/chat';
import { ExcelDocumentAdapter } from '../src/office/excel';
import { parseExcelData } from '../src/office/excelData';
import { MockExcelDocumentAdapter } from '../src/office/mockExcel';
import { parseSlideOutline } from '../src/office/pptData';
import { PowerPointDocumentAdapter, type PowerPointRunner } from '../src/office/powerpoint';
import { applyLabel } from '../src/ui/components/MessageItem';

afterEach(() => vi.unstubAllGlobals());

describe('Excel table parsing and formula safety', () => {
  it('parses fenced JSON with primitive types and pads ragged rows', () => {
    expect(parseExcelData('```json\n[[1,true,null],["x"]]\n```').grid).toEqual([[1, true, ''], ['x', '', '']]);
  });
  it('parses Markdown tables with escaped pipes, alignment and header', () => {
    expect(parseExcelData('| 名称 | 数量 |\n| :--- | ---: |\n| A\\|B | 2 |').grid).toEqual([['名称', '数量'], ['A|B', '2']]);
  });
  it('parses TSV and safely pads missing cells', () => {
    expect(parseExcelData('a\tb\r\nc\n').grid).toEqual([['a', 'b'], ['c', '']]);
    expect(parseExcelData('\ta\t\n\tb\t').grid).toEqual([['', 'a', ''], ['', 'b', '']]);
  });
  it('executes standalone formulas, treats table formulas as literal text', () => {
    expect(parseExcelData('=SUM(A1:A3)')).toEqual({ grid: [['=SUM(A1:A3)']], formula: true });
    expect(parseExcelData('[["=SUM(A1:A3)","+cmd"," @x","-1"]]').grid[0]).toEqual(["'=SUM(A1:A3)", "'+cmd", "' @x", "'-1"]);
    expect(parseExcelData('[["=SUM(A1:A3)"]]', true).formula).toBe(true);
  });
  it.each(['=WEBSERVICE("https://x")', '=HYPERLINK("https://x")', "='[book.xlsx]Sheet1'!A1", "=cmd|' /C calc'!A1"])('rejects external formula %s', (formula) => {
    expect(() => parseExcelData(formula)).toThrow(/外部/);
  });
  it.each(['', '[]', '[1,2]', '[[{}]]', '[[[]]]', '[bad', '[[]]'])('rejects invalid grids %j', (value) => {
    expect(() => parseExcelData(value)).toThrow();
  });
  it('caps cell count and cell text length', () => {
    expect(() => parseExcelData(JSON.stringify([Array(10001).fill(1)]))).toThrow(/10000/);
    expect(() => parseExcelData('a'.repeat(32768))).toThrow(/32767/);
  });
});

describe('Excel adapter using in-memory Excel.run', () => {
  it('reads structured selection, formulas, sheet name and used range', async () => {
    const doc = new MockExcelDocumentAdapter();
    const data = await doc.getSelectedData();
    expect(data).toMatchObject({ worksheet: 'Sheet1', rowCount: 3, columnCount: 2, values: [['项目', '金额'], ['A', 10], ['B', 20]] });
    expect(await doc.getSelectedText()).toContain('formulas:');
    expect(await doc.getDocumentText()).toContain('| 项目 | 金额 |');
    doc.cells.clear();
    expect(await doc.getUsedRangeData()).toBeNull();
    expect(await doc.getDocumentText()).toBe('');
  });
  it('writes data and formulas, preserving cells outside the target dimensions', async () => {
    const doc = new MockExcelDocumentAdapter();
    await doc.replaceSelection('[[1],[2]]');
    expect(doc.cells.get('0,1')).toBe('金额');
    expect(doc.cells.get('1,0')).toBe(2);
    await doc.replaceSelection('=SUM(B2:B3)');
    expect(doc.cells.get('0,0')).toBe('=SUM(B2:B3)');
  });
  it('rejects a write larger than the selection before changing cells', async () => {
    const doc = new MockExcelDocumentAdapter();
    doc.select(0, 0, 1, 1);
    await expect(doc.replaceSelection('a\tb')).rejects.toThrow(/大于选区/);
    expect(doc.cells.get('0,0')).toBe('项目');
  });
  it('writes immediately below or right and refuses occupied adjacent cells', async () => {
    const doc = new MockExcelDocumentAdapter();
    await doc.insertAfterSelection('[[1,2],[3,4]]');
    expect(doc.cells.get('3,0')).toBe(1);
    expect(doc.cells.get('4,1')).toBe(4);
    await expect(doc.insertAfterSelection('x')).rejects.toThrow(/已有内容/);
    await doc.insertAfterSelection('[[5]]', { placement: 'right' });
    expect(doc.cells.get('0,2')).toBe(5);
  });
  it('rejects sheet boundary overflow and unsupported tracked changes', async () => {
    const doc = new MockExcelDocumentAdapter();
    doc.select(1048575, 0, 1, 1);
    await expect(doc.insertAfterSelection('x')).rejects.toThrow(/边界/);
    doc.select(0, 16383, 1, 1);
    await expect(doc.insertAfterSelection('x', { placement: 'right' })).rejects.toThrow(/边界/);
    await expect(doc.replaceSelection('x', { trackChanges: true })).rejects.toThrow(/修订/);
  });
  it('adds comments at the first selected cell and explicitly rejects old APIs', async () => {
    const doc = new MockExcelDocumentAdapter();
    await doc.addComment('检查数据');
    expect(doc.comments).toEqual([{ row: 0, column: 0, text: '检查数据' }]);
    const old = new ExcelDocumentAdapter({ isSetSupported: (_, v) => v === '1.1' });
    expect(old.capabilities.addComment).toBe(false);
    expect(old.capabilities.replaceSelection).toBe(false);
    await expect(old.replaceSelection('x')).rejects.toThrow(/ExcelApi 1.2/);
    expect(old.capabilities.readDocument).toBe(false);
    await expect(old.addComment('x')).rejects.toThrow(/ExcelApi 1.10/);
    await expect(old.getDocumentText()).rejects.toThrow(/ExcelApi 1.4/);
  });
  it('bounds large reads and announces truncation', async () => {
    const doc = new MockExcelDocumentAdapter();
    doc.select(0, 0, 200, 100);
    const result = await doc.getSelectedData();
    expect(result.values).toHaveLength(100);
    expect(result.values[0]).toHaveLength(50);
    expect(result.truncated).toBe(true);
  });
});

function fakePowerPoint(version = 1.5) {
  const writes: string[] = [];
  const shape = (text: string, type = 'TextBox') => ({
    id: text, type,
    textFrame: { textRange: { text, load() {} } },
  });
  const slide = (id: string, texts: string[]) => ({
    id, shapes: {
      items: [...texts.map((t) => shape(t)), { id: 'picture', type: 'Image', get textFrame(): never { throw new Error('Image has no text'); } }],
      load() {},
      addTextBox(text: string) { this.items.push(shape(text)); writes.push(text); },
    },
  });
  const slides = {
    items: [slide('one', ['标题', '正文']), slide('two', ['另一页'])],
    load() {},
    add() { this.items.push(slide('new-' + this.items.length, [])); },
    getCount() { return { value: this.items.length }; },
    getItemAt(i: number) { return this.items[i]; },
  };
  const selected = { items: [slides.items[0]], load() {} };
  const run: PowerPointRunner = async (fn) => fn({
    sync: async () => {}, presentation: {
      slides, getSelectedSlides: () => selected,
      getSelectedShapes: () => ({ items: slides.items[0].shapes.items, load() {} }),
    },
  } as unknown as PowerPoint.RequestContext);
  const commonRead = vi.fn((_type, cb) => cb({ status: 'succeeded', value: '部分选中文字' }));
  const commonWrite = vi.fn((_text, _opts, cb) => cb({ status: 'succeeded' }));
  vi.stubGlobal('Office', { context: { document: { getSelectedDataAsync: commonRead, setSelectedDataAsync: commonWrite } }, CoercionType: { Text: 'text' }, AsyncResultStatus: { Succeeded: 'succeeded' } });
  return { doc: new PowerPointDocumentAdapter({ run, isSetSupported: (_, v) => Number(v) <= version }), slides, selected, writes, commonRead, commonWrite };
}

describe('PowerPoint structured reads, writes and capability fallbacks', () => {
  it('reads partial text without replacing it with the whole shape', async () => {
    const { doc } = fakePowerPoint();
    expect(await doc.getSelectedText()).toBe('部分选中文字');
  });
  it('falls back to selected shapes and excludes pictures', async () => {
    const { doc, commonRead } = fakePowerPoint();
    commonRead.mockImplementation((_type, cb) => cb({ status: 'failed', error: { message: 'no text selection' } }));
    expect(await doc.getSelectedText()).toBe('标题\n正文');
  });
  it('reads per-page text and current slide with page numbers', async () => {
    const { doc } = fakePowerPoint();
    expect(await doc.getPresentationOutline()).toEqual([
      { id: 'one', page: 1, title: '标题', texts: ['标题', '正文'] },
      { id: 'two', page: 2, title: '另一页', texts: ['另一页'] },
    ]);
    expect(await doc.getCurrentSlide()).toMatchObject({ page: 1 });
    expect(await doc.getDocumentText({ maxChars: 8 })).toContain('[truncated]');
    expect((await doc.getSelectionContext()).before).toContain('正文');
  });
  it('replaces selected text via Common API and appends a text box', async () => {
    const { doc, writes, commonWrite } = fakePowerPoint();
    await doc.replaceSelection('替换');
    expect(commonWrite).toHaveBeenCalledWith('替换', { coercionType: 'text' }, expect.any(Function));
    await doc.insertAfterSelection('• 要点');
    expect(writes).toEqual(['• 要点']);
  });
  it('creates new slides with titles and bullets from JSON and paged outlines', async () => {
    const { doc, slides, writes } = fakePowerPoint();
    await doc.createSlides('[{"title":"新标题","bullets":["甲","乙"]}]');
    expect(slides.items).toHaveLength(3);
    expect(writes).toEqual(['新标题', '• 甲\n• 乙']);
    await doc.insertAfterSelection('# 第二页\n- 丙\n---\n# 第三页\n- 丁');
    expect(slides.items).toHaveLength(5);
  });
  it('validates drafts before creating any slide', async () => {
    const { doc, slides } = fakePowerPoint();
    await expect(doc.createSlides('[{"title":"x","bullets":[42]}]')).rejects.toThrow(/title/);
    expect(slides.items).toHaveLength(2);
  });
  it('handles empty/multiple slide selection without writes', async () => {
    const { doc, selected, writes } = fakePowerPoint();
    selected.items = [];
    await expect(doc.insertAfterSelection('text')).rejects.toThrow(/只选中一页/);
    expect(writes).toEqual([]);
  });
  it('supports common selection on old hosts and explains deep API requirements', async () => {
    const { doc, writes } = fakePowerPoint(1.2);
    expect(await doc.getSelectedText()).toBe('部分选中文字');
    await doc.replaceSelection('ok');
    expect(doc.capabilities.readDocument).toBe(false);
    await expect(doc.getDocumentText()).rejects.toThrow(/1.4/);
    await expect(doc.createSlides('# x')).rejects.toThrow(/1.4/);
    await expect(doc.insertAfterSelection('x')).rejects.toThrow(/1.5/);
    await expect(doc.replaceSelection('x', { trackChanges: true })).rejects.toThrow(/修订/);
    expect(writes).toEqual([]);
  });
});

describe('Slide parser, host actions and manifest', () => {
  it('parses heading and page break outlines', () => {
    expect(parseSlideOutline('# 标题\n- 一\n- 二\n---\n下一页\n1. 三')).toEqual([{ title: '标题', bullets: ['一', '二'] }, { title: '下一页', bullets: ['三'] }]);
    expect(parseSlideOutline('{"slides":[{"title":"x","bullets":[]}]}')).toEqual([{ title: 'x', bullets: [] }]);
  });
  it.each(['', '[]', '[{"title":"","bullets":[]}]', '[{"title":"x"}]', '{oops'])('rejects malformed slide drafts %s', (text) => {
    expect(() => parseSlideOutline(text)).toThrow();
  });
  it('preserves all Word actions and chooses host-specific shortcuts', () => {
    expect(actionsForHost('word')).toBe(BUILTIN_ACTIONS);
    expect(actionsForHost('mock')).toBe(BUILTIN_ACTIONS);
    expect(actionsForHost('excel').map((a) => a.label)).toContain('生成公式');
    expect(actionsForHost('powerpoint').map((a) => a.label)).toContain('扩充大纲');
    expect(new DocumentAssistant(new MockExcelDocumentAdapter(), () => undefined).actions.list().map((a) => a.id)).toContain('excel-clean');
    expect(applyLabel('insertAfter', false, 'excel')).toBe('插入下方');
    expect(applyLabel('replace', false, 'word')).toBe('替换选区');
  });
  it('preserves Markdown table syntax in Excel and slide headings in PowerPoint', () => {
    const table = '| A | B |\n| --- | --- |\n| 1 | 2 |';
    expect(textForApply({ content: table }, 'excel')).toBe(table);
    expect(textForApply({ content: '# Slide\n- Point' }, 'powerpoint')).toBe('# Slide\n- Point');
  });
  it('declares three hosts and three desktop command entry points without a Word-only requirement', () => {
    const xml = readFileSync('manifest.xml', 'utf8');
    for (const host of ['Document', 'Workbook', 'Presentation']) {
      expect(xml).toContain('<Host Name="' + host + '"/>');
      expect(xml).toContain('<Host xsi:type="' + host + '">');
    }
    expect(xml.match(/<DesktopFormFactor>/g)).toHaveLength(3);
    expect(xml.match(/xsi:type="ShowTaskpane"/g)).toHaveLength(3);
    expect(xml).not.toContain('<Set Name="WordApi"');
  });
});
