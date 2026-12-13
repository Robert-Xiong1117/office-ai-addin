import {
  normalizeNewlines,
  truncateEnd,
  truncateStart,
  type DocumentCapabilities,
  type OfficeDocumentAdapter,
  type ReadOptions,
  type SelectionContext,
} from './types';

/** Signature of `Word.run`; injectable so the adapter can be unit-tested with a fake context. */
export type WordRunner = <T>(batch: (context: Word.RequestContext) => Promise<T>) => Promise<T>;

export interface WordAdapterOptions {
  run?: WordRunner;
  /** Override requirement-set detection (tests / older hosts). */
  isSetSupported?: (name: string, version: string) => boolean;
  author?: string;
}

function defaultIsSetSupported(name: string, version: string): boolean {
  try {
    return Office.context.requirements.isSetSupported(name, version);
  } catch {
    return false;
  }
}

/** Word implementation built on the `Word.run` batch API (WordApi 1.3+, comments need 1.4). */
export class WordDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'word' as const;
  readonly isLive = true;
  readonly capabilities: DocumentCapabilities;
  private readonly run: WordRunner;

  constructor(opts: WordAdapterOptions = {}) {
    this.run = opts.run ?? (((batch) => Word.run(batch)) as WordRunner);
    const supported = opts.isSetSupported ?? defaultIsSetSupported;
    this.capabilities = {
      readSelection: true,
      readDocument: true,
      replaceSelection: true,
      insertAfterSelection: true,
      addComment: supported('WordApi', '1.4'),
    };
  }

  getSelectedText(): Promise<string> {
    return this.run(async (ctx) => {
      const range = ctx.document.getSelection();
      range.load('text');
      await ctx.sync();
      return normalizeNewlines(range.text);
    });
  }

  getDocumentText(opts: ReadOptions = {}): Promise<string> {
    return this.run(async (ctx) => {
      const body = ctx.document.body;
      body.load('text');
      await ctx.sync();
      return truncateEnd(normalizeNewlines(body.text), opts.maxChars);
    });
  }

  getSelectionContext(opts: ReadOptions = {}): Promise<SelectionContext> {
    return this.run(async (ctx) => {
      const body = ctx.document.body;
      const selection = ctx.document.getSelection();
      const before = selection.getRange('Start').expandTo(body.getRange('Start'));
      const after = selection.getRange('End').expandTo(body.getRange('End'));
      selection.load('text');
      before.load('text');
      after.load('text');
      await ctx.sync();
      return {
        before: truncateStart(normalizeNewlines(before.text), opts.maxChars),
        selection: normalizeNewlines(selection.text),
        after: truncateEnd(normalizeNewlines(after.text), opts.maxChars),
      };
    });
  }

  replaceSelection(text: string): Promise<void> {
    return this.run(async (ctx) => {
      const range = ctx.document.getSelection();
      const inserted = range.insertText(text, 'Replace');
      inserted.select('End');
      await ctx.sync();
    });
  }

  insertAfterSelection(text: string): Promise<void> {
    return this.run(async (ctx) => {
      // Insert each line as its own paragraph after the paragraph containing the selection
      // so the original text is untouched.
      let anchor: Word.Paragraph | Word.Range = ctx.document.getSelection().paragraphs.getLast();
      for (const line of normalizeNewlines(text).split('\n')) {
        anchor = anchor.insertParagraph(line, 'After');
      }
      anchor.select('End');
      await ctx.sync();
    });
  }

  addComment(text: string): Promise<void> {
    if (!this.capabilities.addComment) {
      return Promise.reject(new Error('当前 Word 版本不支持批注 API（需要 WordApi 1.4）'));
    }
    return this.run(async (ctx) => {
      const range = ctx.document.getSelection();
      range.load('isEmpty');
      await ctx.sync();
      if (range.isEmpty) throw new Error('请先在文档中选中要批注的文本');
      range.insertComment(text);
      await ctx.sync();
    });
  }

  onSelectionChanged(listener: () => void): () => void {
    const handler = () => listener();
    try {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
    } catch {
      return () => {};
    }
    return () => {
      try {
        Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler });
      } catch {
        /* ignore */
      }
    };
  }
}
