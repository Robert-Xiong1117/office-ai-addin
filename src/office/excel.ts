import {
  TrackChangesUnsupportedError,
  UnsupportedOperationError,
  type WriteOptions,
  truncateEnd,
  type DocumentCapabilities,
  type OfficeDocumentAdapter,
  type ReadOptions,
  type SelectionContext,
} from './types';

/**
 * Excel adapter — early-stage implementation that demonstrates the extension point.
 * Cells are exchanged as tab-separated text (rows separated by newlines).
 */
export class ExcelDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'excel' as const;
  readonly isLive = true;
  readonly capabilities: DocumentCapabilities = {
    readSelection: true,
    readDocument: true,
    replaceSelection: true,
    insertAfterSelection: true,
    addComment: false,
    trackChanges: false,
  };

  getSelectedText(): Promise<string> {
    return Excel.run(async (ctx) => {
      const range = ctx.workbook.getSelectedRange();
      range.load('text');
      await ctx.sync();
      return toTsv(range.text);
    });
  }

  getDocumentText(opts: ReadOptions = {}): Promise<string> {
    return Excel.run(async (ctx) => {
      const used = ctx.workbook.worksheets.getActiveWorksheet().getUsedRangeOrNullObject(true);
      used.load('text');
      await ctx.sync();
      return used.isNullObject ? '' : truncateEnd(toTsv(used.text), opts.maxChars);
    });
  }

  async getSelectionContext(opts: ReadOptions = {}): Promise<SelectionContext> {
    const [selection, sheet] = await Promise.all([this.getSelectedText(), this.getDocumentText(opts)]);
    return { before: sheet, selection, after: '' };
  }

  /** Writes the text into the selected cells (TSV is split into the grid, anchored at top-left). */
  replaceSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) return Promise.reject(new TrackChangesUnsupportedError('excel'));
    return Excel.run(async (ctx) => {
      const grid = fromTsv(text);
      const target = ctx.workbook
        .getSelectedRange()
        .getCell(0, 0)
        .getResizedRange(grid.length - 1, Math.max(...grid.map((r) => r.length)) - 1);
      target.values = padGrid(grid);
      await ctx.sync();
    });
  }

  insertAfterSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) return Promise.reject(new TrackChangesUnsupportedError('excel'));
    return Excel.run(async (ctx) => {
      const grid = fromTsv(text);
      const below = ctx.workbook.getSelectedRange().getLastRow().getOffsetRange(1, 0).getColumn(0);
      const target = below.getResizedRange(grid.length - 1, Math.max(...grid.map((r) => r.length)) - 1);
      target.values = padGrid(grid);
      await ctx.sync();
    });
  }

  addComment(): Promise<void> {
    return Promise.reject(new UnsupportedOperationError('excel', 'addComment'));
  }
}

function toTsv(text: string[][]): string {
  return text.map((row) => row.join('\t')).join('\n');
}

export function fromTsv(text: string): string[][] {
  return text.replace(/\r\n?/g, '\n').replace(/\n+$/, '').split('\n').map((line) => line.split('\t'));
}

function padGrid(grid: string[][]): string[][] {
  const width = Math.max(...grid.map((r) => r.length));
  return grid.map((r) => [...r, ...Array(width - r.length).fill('')]);
}
