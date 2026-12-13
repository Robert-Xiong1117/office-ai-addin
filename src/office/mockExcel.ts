import { ExcelDocumentAdapter, type ExcelRunner } from './excel';
import type { CellValue } from './types';

/** In-memory Excel.run surface, shared by browser previews and adapter tests. */
export class MockExcelDocumentAdapter extends ExcelDocumentAdapter {
  override readonly isLive = false;
  readonly cells = new Map<string, CellValue>();
  readonly comments: { row: number; column: number; text: string }[] = [];
  selection = { row: 0, column: 0, rows: 3, columns: 2 };
  constructor() {
    let owner: MockExcelDocumentAdapter;
    const run: ExcelRunner = async (fn) => {
      const sheet = { name: 'Sheet1', load() {}, getUsedRangeOrNullObject: () => {
        const keys = [...owner.cells.keys()].map((k) => k.split(',').map(Number));
        return new MockRange(owner, 0, 0, Math.max(1, ...keys.map((k) => k[0] + 1)), Math.max(1, ...keys.map((k) => k[1] + 1)), !keys.length);
      } };
      return fn({ sync: async () => {}, workbook: {
        getSelectedRange: () => new MockRange(owner, owner.selection.row, owner.selection.column, owner.selection.rows, owner.selection.columns),
        worksheets: { getActiveWorksheet: () => sheet },
        comments: { add: (range: MockRange, text: string) => owner.comments.push({ row: range.rowIndex, column: range.columnIndex, text }) },
      } } as unknown as Excel.RequestContext);
    };
    super({ run, isSetSupported: () => true });
    owner = this;
    [['项目', '金额'], ['A', 10], ['B', 20]].forEach((row, r) => row.forEach((v, c) => this.cells.set(r + ',' + c, v)));
  }
  select(row: number, column: number, rows: number, columns: number) {
    if (![row, column, rows, columns].every(Number.isInteger) || row < 0 || column < 0 || rows < 1 || columns < 1 || row + rows > 1048576 || column + columns > 16384) throw new Error('无效选区');
    this.selection = { row, column, rows, columns };
  }
}
class MockRange {
  constructor(private doc: MockExcelDocumentAdapter, readonly rowIndex: number, readonly columnIndex: number, readonly rowCount: number, readonly columnCount: number, readonly isNullObject = false) {}
  get address() { return 'Sheet1!R' + (this.rowIndex + 1) + 'C' + (this.columnIndex + 1) + ':R' + (this.rowIndex + this.rowCount) + 'C' + (this.columnIndex + this.columnCount); }
  load() { return this; }
  getCell(r: number, c: number) { return new MockRange(this.doc, this.rowIndex + r, this.columnIndex + c, 1, 1); }
  getOffsetRange(r: number, c: number) { return new MockRange(this.doc, this.rowIndex + r, this.columnIndex + c, this.rowCount, this.columnCount); }
  getResizedRange(r: number, c: number) { return new MockRange(this.doc, this.rowIndex, this.columnIndex, this.rowCount + r, this.columnCount + c); }
  get values(): CellValue[][] { return Array.from({ length: this.rowCount }, (_, r) => Array.from({ length: this.columnCount }, (_, c) => this.doc.cells.get((r + this.rowIndex) + ',' + (c + this.columnIndex)) ?? '')); }
  set values(grid: CellValue[][]) { grid.forEach((row, r) => row.forEach((v, c) => this.doc.cells.set((r + this.rowIndex) + ',' + (c + this.columnIndex), v))); }
  get formulas() { return this.values; }
  set formulas(grid: CellValue[][]) { this.values = grid; } // Stores formulas without calculating them.
}
