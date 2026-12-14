import { parseSlideOutline } from './pptData';
import { isSetSupported, type RequirementCheck } from './requirements';
import { TrackChangesUnsupportedError, UnsupportedOperationError, truncateEnd, type WriteOptions, type OfficeDocumentAdapter, type ReadOptions, type SlideOutline } from './types';

export type PowerPointRunner = <T>(fn: (ctx: PowerPoint.RequestContext) => Promise<T>) => Promise<T>;
export class PowerPointDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'powerpoint' as const;
  readonly isLive: boolean = true;
  private run: PowerPointRunner;
  private supports: RequirementCheck;
  constructor(opts: { run?: PowerPointRunner; isSetSupported?: RequirementCheck } = {}) {
    this.run = opts.run ?? ((fn) => PowerPoint.run(fn));
    this.supports = opts.isSetSupported ?? isSetSupported;
  }
  get capabilities() {
    return { readSelection: true, readDocument: this.supports('PowerPointApi', '1.4'),
      replaceSelection: true, insertAfterSelection: this.supports('PowerPointApi', '1.5'), addComment: false, trackChanges: false };
  }
  private require(version: string) {
    if (!this.supports('PowerPointApi', version)) throw new Error('当前 PowerPoint 不支持此操作，需要 PowerPointApi ' + version + '；可复制内容后手动粘贴');
  }
  private commonSelection(): Promise<string> {
    return new Promise((resolve, reject) => Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded) resolve(String(res.value ?? ''));
      else reject(new Error(res.error?.message ?? 'Failed to read selection'));
    }));
  }
  async getSelectedText(): Promise<string> {
    // Common API preserves partial text selections. Shape selection falls back to 1.5.
    try { const text = await this.commonSelection(); if (text.trim() || !this.supports('PowerPointApi', '1.5')) return text; }
    catch (e) { if (!this.supports('PowerPointApi', '1.5')) throw e; }
    return this.run(async (ctx) => {
      const shapes = ctx.presentation.getSelectedShapes();
      shapes.load('items/id,items/type');
      await ctx.sync();
      return (await this.readShapes(ctx, shapes.items)).join('\n');
    });
  }
  private async readShapes(ctx: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]): Promise<string[]> {
    // Pictures, charts, tables and grouped shapes have no readable text frame here.
    const textShapes = shapes.filter((s) => ['TextBox', 'GeometricShape', 'Placeholder'].includes(s.type));
    for (const s of textShapes) s.textFrame.textRange.load('text');
    await ctx.sync();
    return textShapes.map((s) => s.textFrame.textRange.text).filter((t) => t.trim());
  }
  async getPresentationOutline(): Promise<SlideOutline[]> {
    this.require('1.4');
    return this.run(async (ctx) => {
      const slides = ctx.presentation.slides;
      slides.load('items/id');
      await ctx.sync();
      for (const slide of slides.items) slide.shapes.load('items/id,items/type');
      await ctx.sync();
      const result: SlideOutline[] = [];
      for (const [i, slide] of slides.items.entries()) {
        const texts = await this.readShapes(ctx, slide.shapes.items);
        result.push({ id: slide.id, page: i + 1, title: texts[0] ?? '(空白页)', texts });
      }
      return result;
    });
  }
  async getCurrentSlide(): Promise<SlideOutline> {
    this.require('1.5');
    const selectedId = await this.run(async (ctx) => {
      const selected = ctx.presentation.getSelectedSlides();
      selected.load('items/id');
      await ctx.sync();
      if (selected.items.length !== 1) throw new Error('请只选中一页幻灯片');
      return selected.items[0].id;
    });
    const slide = (await this.getPresentationOutline()).find((s) => s.id === selectedId);
    if (!slide) throw new Error('找不到当前幻灯片');
    return slide;
  }
  async getDocumentText(opts: ReadOptions = {}) {
    const slides = await this.getPresentationOutline();
    return truncateEnd(slides.map((s) => '## 第 ' + s.page + ' 页 · ' + s.title + '\n' + s.texts.join('\n')).join('\n\n'), opts.maxChars);
  }
  async getSelectionContext(opts: ReadOptions = {}) {
    const slide = this.supports('PowerPointApi', '1.5') ? await this.getCurrentSlide() : undefined;
    return { before: slide ? truncateEnd(JSON.stringify(slide), opts.maxChars) : '', selection: await this.getSelectedText(), after: '' };
  }
  async replaceSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) throw new TrackChangesUnsupportedError('powerpoint');
    // This API replaces only the highlighted text, rather than erasing the entire shape.
    return new Promise((resolve, reject) => Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, (res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded) resolve();
      else reject(new Error(res.error?.message ?? '请选中文本后重试'));
    }));
  }
  async insertAfterSelection(text: string, opts: WriteOptions = {}): Promise<void> {
    if (opts.trackChanges) throw new TrackChangesUnsupportedError('powerpoint');
    this.require('1.5');
    if (!text.trim()) throw new Error('追加内容不能为空');
    // Explicit structured slide instructions create pages; ordinary text appends a text box.
    if (/^[\[{]/.test(text.trim()) || /^#{1,2}\s/m.test(text) || /^---+$/m.test(text)) return this.createSlides(text);
    await this.run(async (ctx) => {
      const selected = ctx.presentation.getSelectedSlides();
      selected.load('items/id');
      await ctx.sync();
      if (selected.items.length !== 1) throw new Error('请只选中一页幻灯片');
      selected.items[0].shapes.addTextBox(text, { left: 40, top: 120, width: 600, height: 300 });
      await ctx.sync();
    });
  }
  async createSlides(text: string): Promise<void> {
    this.require('1.4'); // slides.add: 1.3; text boxes: 1.4.
    const drafts = parseSlideOutline(text);
    await this.run(async (ctx) => {
      const slides = ctx.presentation.slides;
      const count = slides.getCount();
      await ctx.sync();
      for (const _draft of drafts) slides.add();
      await ctx.sync();
      for (const [i, draft] of drafts.entries()) {
        const slide = slides.getItemAt(count.value + i);
        slide.shapes.addTextBox(draft.title, { left: 40, top: 25, width: 600, height: 70 });
        slide.shapes.addTextBox(draft.bullets.map((b) => '• ' + b).join('\n'), { left: 40, top: 110, width: 600, height: 350 });
      }
      await ctx.sync();
    });
  }
  addComment(): Promise<void> { return Promise.reject(new UnsupportedOperationError('powerpoint', 'addComment')); }
}
