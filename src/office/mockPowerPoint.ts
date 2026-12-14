import { PowerPointDocumentAdapter, type PowerPointRunner } from './powerpoint';
import { TrackChangesUnsupportedError, type WriteOptions } from './types';

/** One text box on a simulated slide. */
export interface MockShape {
  id: string;
  text: string;
}
export interface MockSlide {
  id: string;
  shapes: MockShape[];
}
/** Highlighted text inside one text box of the current slide (`[start, end)` characters). */
export interface MockPptSelection {
  shape: number;
  start: number;
  end: number;
}
export interface MockPowerPointState {
  slides: MockSlide[];
  current: number;
  selection: MockPptSelection | null;
}

export const SAMPLE_SLIDES: readonly { title: string; bullets: string[] }[] = [
  { title: 'Office AI 助手产品介绍', bullets: ['多模型对话：OpenAI / Claude / Gemini / 本地模型', '直接在 Word、Excel、PowerPoint 侧边栏使用', '浏览器 Mock 模式零配置体验'] },
  { title: '核心能力', bullets: ['润色、翻译、总结与续写', '读取当前页大纲与全部幻灯片概览', '按大纲批量新建幻灯片'] },
  { title: '下一步计划', bullets: ['补充讲稿与演讲备注', '完善团队模板库', '收集试用反馈'] },
];

/**
 * In-memory presentation behind the real `PowerPointDocumentAdapter`: outline reads, current slide,
 * text-box appends and `createSlides` all run through the production adapter code via a fake
 * `PowerPoint.run`. Only the Common-API text selection (`Office.context.document`) is simulated here.
 */
export class MockPowerPointDocumentAdapter extends PowerPointDocumentAdapter {
  override readonly isLive = false;
  private state: MockPowerPointState;
  private nextId = 1;
  private changeListeners = new Set<(s: MockPowerPointState) => void>();
  private selectionListeners = new Set<() => void>();

  constructor(slides: readonly { title: string; bullets: string[] }[] = SAMPLE_SLIDES) {
    let owner: MockPowerPointDocumentAdapter;
    const run: PowerPointRunner = async (fn) => {
      const result = await fn(owner.context());
      owner.emitChange();
      return result;
    };
    super({ run, isSetSupported: () => true });
    owner = this;
    this.state = {
      slides: slides.map((s) => this.newSlide([s.title, ...(s.bullets.length ? [s.bullets.map((b) => '• ' + b).join('\n')] : [])])),
      current: 0,
      selection: null,
    };
  }

  // ---- mock-only API (browser panel + tests) ----

  getState(): MockPowerPointState {
    return {
      slides: this.state.slides.map((s) => ({ id: s.id, shapes: s.shapes.map((sh) => ({ ...sh })) })),
      current: this.state.current,
      selection: this.state.selection ? { ...this.state.selection } : null,
    };
  }

  subscribe(listener: (s: MockPowerPointState) => void): () => void {
    this.changeListeners.add(listener);
    return () => this.changeListeners.delete(listener);
  }

  onSelectionChanged(listener: () => void): () => void {
    this.selectionListeners.add(listener);
    return () => this.selectionListeners.delete(listener);
  }

  /** Make slide `index` (0-based) the current slide; clears the text selection. */
  selectSlide(index: number): void {
    if (!Number.isInteger(index) || index < 0 || index >= this.state.slides.length) throw new Error('幻灯片页码无效');
    this.state = { ...this.state, current: index, selection: null };
    this.notify();
  }

  /** Highlight `[start, end)` of a text box on the current slide (defaults to the whole box). */
  selectShape(shape: number, start = 0, end?: number): void {
    const target = this.state.slides[this.state.current]?.shapes[shape];
    if (!target) throw new Error('当前页没有这个文本框');
    const e = end ?? target.text.length;
    if (!Number.isInteger(start) || !Number.isInteger(e) || start < 0 || e > target.text.length || start > e) throw new Error('选区超出文本范围');
    this.state = { ...this.state, selection: { shape, start, end: e } };
    this.notify();
  }

  /** Select the first occurrence of `needle` on the current slide. Returns false if not found. */
  selectText(needle: string): boolean {
    if (!needle) return false;
    const shapes = this.state.slides[this.state.current]?.shapes ?? [];
    for (const [i, sh] of shapes.entries()) {
      const at = sh.text.indexOf(needle);
      if (at >= 0) {
        this.selectShape(i, at, at + needle.length);
        return true;
      }
    }
    return false;
  }

  /** Add a plain text box to the current slide (never splits into new slides). */
  async appendTextBox(text: string): Promise<void> {
    if (!text.trim()) throw new Error('追加内容不能为空');
    const slide = this.state.slides[this.state.current];
    if (!slide) throw new Error('请只选中一页幻灯片');
    slide.shapes.push({ id: slide.id + '-shape-' + this.nextId++, text });
    this.emitChange();
  }

  clearSelection(): void {
    if (!this.state.selection) return;
    this.state = { ...this.state, selection: null };
    this.notify();
  }

  // ---- Common-API surface (Office.context.document) simulated in memory ----

  override async getSelectedText(): Promise<string> {
    const sel = this.state.selection;
    if (!sel) return '';
    const shape = this.state.slides[this.state.current]?.shapes[sel.shape];
    return shape ? shape.text.slice(sel.start, sel.end) : '';
  }

  override async replaceSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) throw new TrackChangesUnsupportedError('powerpoint');
    const sel = this.state.selection;
    const slide = this.state.slides[this.state.current];
    const shape = sel && slide?.shapes[sel.shape];
    if (!sel || !shape) throw new Error('请选中文本后重试');
    const updated = shape.text.slice(0, sel.start) + text + shape.text.slice(sel.end);
    shape.text = updated;
    // Like PowerPoint, the caret lands after the inserted text.
    this.state = { ...this.state, selection: { shape: sel.shape, start: sel.start + text.length, end: sel.start + text.length } };
    this.notify();
  }

  // ---- fake PowerPoint.run context ----

  private newSlide(texts: string[]): MockSlide {
    const id = 'mock-slide-' + this.nextId++;
    return { id, shapes: texts.map((text, i) => ({ id: id + '-shape-' + i, text })) };
  }

  private context(): PowerPoint.RequestContext {
    const doc = this;
    const shapeProxy = (sh: MockShape) => ({
      id: sh.id,
      type: 'TextBox',
      load() {},
      textFrame: { textRange: { load() {}, get text() { return sh.text; } } },
    });
    const slideProxy = (slide: MockSlide) => ({
      id: slide.id,
      load() {},
      shapes: {
        load() {},
        get items() { return slide.shapes.map(shapeProxy); },
        addTextBox(text: string) {
          slide.shapes.push({ id: slide.id + '-shape-' + doc.nextId++, text: String(text) });
        },
      },
    });
    const collection = (list: () => MockSlide[]) => ({ load() {}, get items() { return list().map(slideProxy); } });
    const slides = {
      ...collection(() => doc.state.slides),
      add() { doc.state.slides.push(doc.newSlide([])); },
      getCount() { return { value: doc.state.slides.length }; },
      getItemAt(i: number) {
        const s = doc.state.slides[i];
        if (!s) throw new Error('幻灯片不存在');
        return slideProxy(s);
      },
    };
    const current = () => doc.state.slides[doc.state.current];
    return {
      sync: async () => {},
      presentation: {
        slides,
        getSelectedSlides: () => collection(() => (current() ? [current()] : [])),
        getSelectedShapes: () => {
          const sel = doc.state.selection;
          const shape = sel ? current()?.shapes[sel.shape] : undefined;
          return { load() {}, items: shape ? [shapeProxy(shape)] : [] };
        },
      },
    } as unknown as PowerPoint.RequestContext;
  }

  private emitChange() {
    const snapshot = this.getState();
    for (const l of this.changeListeners) l(snapshot);
  }

  private notify() {
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }
}
