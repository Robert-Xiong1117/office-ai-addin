/**
 * A tiny in-memory imitation of the Word JS object model — just enough of
 * Range/Body/Document/RequestContext to exercise WordDocumentAdapter without Office.
 * Properties must be `load`ed and `sync`ed before reading, mirroring the real proxy objects.
 */
export class FakeWordDoc {
  comments: Array<{ anchor: string; text: string }> = [];
  syncs = 0;
  lastSelect?: { start: number; end: number };
  /** Document-level revision switch (`Word.Document.changeTrackingMode`). */
  changeTrackingMode = 'Off';
  /** Every value assigned to changeTrackingMode, in order. */
  modeLog: string[] = [];
  /** changeTrackingMode at the moment each text write happened. */
  writeModes: string[] = [];
  /** Throw from the next text write (simulates a failing insert). */
  failNextWrite?: Error;
  /** 1-based sync numbers that should throw. */
  failSyncs = new Set<number>();
  runs = 0;
  constructor(
    public text: string,
    public selStart = 0,
    public selEnd = 0,
  ) {}

  run = async <T>(batch: (ctx: any) => Promise<T>): Promise<T> => {
    this.runs++;
    return batch(new FakeContext(this));
  };

  recordWrite() {
    if (this.failNextWrite) {
      const e = this.failNextWrite;
      this.failNextWrite = undefined;
      throw e;
    }
    this.writeModes.push(this.changeTrackingMode);
  }
}

class FakeContext {
  private pending = new Set<Loadable>();
  document: FakeDocument;

  constructor(private doc: FakeWordDoc) {
    this.document = new FakeDocument(this, doc);
  }

  track(l: Loadable) {
    this.pending.add(l);
  }

  async sync() {
    this.doc.syncs++;
    if (this.doc.failSyncs.has(this.doc.syncs)) {
      this.pending.clear();
      throw new Error(`GeneralException: sync #${this.doc.syncs} failed`);
    }
    for (const l of this.pending) l.loaded = true;
    this.pending.clear();
  }
}

interface Loadable {
  loaded: boolean;
}

class FakeDocument implements Loadable {
  loaded = false;
  body: FakeRange;
  constructor(
    private ctx: FakeContext,
    private doc: FakeWordDoc,
  ) {
    this.body = new FakeRange(ctx, doc, 0, () => doc.text.length);
  }

  getSelection() {
    return new FakeRange(this.ctx, this.doc, this.doc.selStart, this.doc.selEnd);
  }

  load(_props?: string) {
    this.ctx.track(this);
    return this;
  }

  get changeTrackingMode() {
    if (!this.loaded) throw new Error('PropertyNotLoaded: changeTrackingMode');
    return this.doc.changeTrackingMode;
  }

  set changeTrackingMode(mode: string) {
    this.doc.changeTrackingMode = mode;
    this.doc.modeLog.push(mode);
  }
}

class FakeRange implements Loadable {
  loaded = false;
  constructor(
    private ctx: FakeContext,
    private doc: FakeWordDoc,
    private startPos: number,
    private endPos: number | (() => number),
  ) {}

  get start() {
    return this.startPos;
  }
  get end() {
    return typeof this.endPos === 'function' ? this.endPos() : this.endPos;
  }

  load(_props?: string) {
    this.ctx.track(this);
    return this;
  }

  private assertLoaded() {
    if (!this.loaded) throw new Error('PropertyNotLoaded: call load() and context.sync() first');
  }

  get text() {
    this.assertLoaded();
    return this.doc.text.slice(this.start, this.end);
  }

  get isEmpty() {
    this.assertLoaded();
    return this.start === this.end;
  }

  getRange(loc: 'Start' | 'End' | 'Whole') {
    if (loc === 'Start') return new FakeRange(this.ctx, this.doc, this.start, this.start);
    if (loc === 'End') return new FakeRange(this.ctx, this.doc, this.end, this.end);
    return new FakeRange(this.ctx, this.doc, this.start, this.end);
  }

  expandTo(other: FakeRange) {
    return new FakeRange(this.ctx, this.doc, Math.min(this.start, other.start), Math.max(this.end, other.end));
  }

  insertText(text: string, loc: 'Replace') {
    if (loc !== 'Replace') throw new Error('fake only supports Replace');
    this.doc.recordWrite();
    this.doc.text = this.doc.text.slice(0, this.start) + text + this.doc.text.slice(this.end);
    return new FakeRange(this.ctx, this.doc, this.start, this.start + text.length);
  }

  get paragraphs() {
    return {
      getLast: () => {
        const t = this.doc.text;
        const s = t.lastIndexOf('\n', Math.max(this.end - 1, 0)) + 1;
        let e = t.indexOf('\n', this.end);
        if (e < 0) e = t.length;
        return new FakeRange(this.ctx, this.doc, s, e);
      },
    };
  }

  insertParagraph(text: string, loc: 'After') {
    if (loc !== 'After') throw new Error('fake only supports After');
    this.doc.recordWrite();
    const at = this.end;
    this.doc.text = `${this.doc.text.slice(0, at)}\n${text}${this.doc.text.slice(at)}`;
    return new FakeRange(this.ctx, this.doc, at + 1, at + 1 + text.length);
  }

  insertComment(text: string) {
    this.doc.comments.push({ anchor: this.doc.text.slice(this.start, this.end), text });
  }

  select(_mode?: string) {
    this.doc.lastSelect = { start: this.start, end: this.end };
  }
}
