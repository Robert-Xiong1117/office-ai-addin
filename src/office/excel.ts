import { parseExcelData, serializeExcelRange } from './excelData';
import { isSetSupported, type RequirementCheck } from './requirements';
import { TrackChangesUnsupportedError, truncateEnd, type ExcelRangeData, type WriteOptions, type OfficeDocumentAdapter, type ReadOptions } from './types';
export { fromTsv } from './excelData';
export type ExcelRunner = <T>(fn: (ctx: Excel.RequestContext) => Promise<T>) => Promise<T>;

export class ExcelDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'excel' as const;
  readonly isLive: boolean = true;
  private run: ExcelRunner;
  private supports: RequirementCheck;
  constructor(opts: { run?: ExcelRunner; isSetSupported?: RequirementCheck } = {}) {
    this.run = opts.run ?? ((fn) => Excel.run(fn));
    this.supports = opts.isSetSupported ?? isSetSupported;
  }
  get capabilities() {
    const base = this.supports('ExcelApi', '1.2');
    return { readSelection: base, readDocument: this.supports('ExcelApi', '1.4'), replaceSelection: base, insertAfterSelection: base, addComment: this.supports('ExcelApi', '1.10'), trackChanges: false };
  }
  private require(version = '1.2') {
    if (!this.supports('ExcelApi', version)) throw new Error('当前 Excel 不支持此操作，需要 ExcelApi ' + version);
  }
  private async read(used: boolean): Promise<ExcelRangeData | null> {
    this.require(used ? '1.4' : '1.2');
    return this.run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      sheet.load('name');
      const range = used ? sheet.getUsedRangeOrNullObject(true) : ctx.workbook.getSelectedRange();
      range.load('address,rowCount,columnCount');
      await ctx.sync();
      if (range.isNullObject) return null;
      const rows = Math.min(range.rowCount, 100), cols = Math.min(range.columnCount, 50);
      const sample = range.getCell(0, 0).getResizedRange(rows - 1, cols - 1);
      sample.load('values,formulas');
      await ctx.sync();
      return { address: range.address, worksheet: sheet.name, rowCount: range.rowCount, columnCount: range.columnCount,
        values: sample.values, formulas: sample.formulas, truncated: rows < range.rowCount || cols < range.columnCount };
    });
  }
  async getSelectedData(): Promise<ExcelRangeData> { return (await this.read(false))!; }
  getUsedRangeData() { return this.read(true); }
  async getSelectedText() { return serializeExcelRange(await this.getSelectedData()); }
  async getDocumentText(opts: ReadOptions = {}) {
    const data = await this.getUsedRangeData();
    return data ? truncateEnd(serializeExcelRange(data), opts.maxChars) : '';
  }
  async getSelectionContext(opts: ReadOptions = {}) {
    return { before: this.capabilities.readDocument ? await this.getDocumentText(opts) : '', selection: await this.getSelectedText(), after: '' };
  }
  replaceSelection(text: string, opts: WriteOptions = {}) { return this.write(text, false, opts); }
  insertAfterSelection(text: string, opts: WriteOptions = {}) { return this.write(text, true, opts); }
  private async write(text: string, adjacent: boolean, opts: WriteOptions) {
    if (opts.trackChanges) throw new TrackChangesUnsupportedError('excel');
    this.require();
    const { grid, formula } = parseExcelData(text, opts.allowFormulas);
    await this.run(async (ctx) => {
      const selected = ctx.workbook.getSelectedRange();
      selected.load('rowIndex,columnIndex,rowCount,columnCount');
      await ctx.sync();
      const dr = adjacent && opts.placement !== 'right' ? selected.rowCount : 0;
      const dc = adjacent && opts.placement === 'right' ? selected.columnCount : 0;
      if (!adjacent && (grid.length > selected.rowCount || grid[0].length > selected.columnCount)) throw new Error('数据大于选区，请扩大选区或选择插入下方/右侧');
      if (selected.rowIndex + dr + grid.length > 1048576 || selected.columnIndex + dc + grid[0].length > 16384) throw new Error('写入区域超出 Excel 工作表边界');
      const target = selected.getCell(0, 0).getOffsetRange(dr, dc).getResizedRange(grid.length - 1, grid[0].length - 1);
      if (adjacent) {
        target.load('values,formulas');
        await ctx.sync();
        if (target.formulas.some((r) => r.some((v) => v !== '' && v != null)) || target.values.some((r) => r.some((v) => v !== '' && v != null))) throw new Error('相邻区域已有内容，请先清空或选择其他空白区域');
      }
      if (formula) target.formulas = grid;
      else target.values = grid;
      await ctx.sync();
    });
  }
  async addComment(text: string) {
    this.require('1.10');
    if (!text.trim()) throw new Error('批注不能为空');
    await this.run(async (ctx) => {
      ctx.workbook.comments.add(ctx.workbook.getSelectedRange().getCell(0, 0), text);
      await ctx.sync();
    });
  }
}
