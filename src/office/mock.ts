import {
  normalizeNewlines,
  truncateEnd,
  truncateStart,
  type DocumentCapabilities,
  type OfficeDocumentAdapter,
  type ReadOptions,
  type SelectionContext,
} from './types';

export interface MockComment {
  id: number;
  /** Quoted text the comment is anchored on. */
  anchor: string;
  start: number;
  end: number;
  text: string;
}

export interface MockDocumentState {
  text: string;
  selectionStart: number;
  selectionEnd: number;
  comments: MockComment[];
}

export const SAMPLE_DOCUMENT = `Office AI 助手示例文档

这是一个在浏览器中运行的模拟文档，用于在没有 Office 宿主时调试插件。你可以直接编辑这段文字，然后选中其中一部分，使用侧边栏中的快捷动作进行润色、翻译或总结。

人工智能正在改变人们撰写和编辑文档的方式。通过把大语言模型接入熟悉的办公软件，用户可以在不离开文档的情况下完成改写、校对与翻译等任务。

生成的结果会先在侧边栏中预览，确认后再一键应用到文档：替换选区、插入到后方或添加批注。`;

/**
 * In-memory document that mimics Word behaviour well enough for browser preview and tests.
 * Selection is a [start, end) character range.
 */
export class MockDocumentAdapter implements OfficeDocumentAdapter {
  readonly host = 'mock' as const;
  readonly isLive = false;
  readonly capabilities: DocumentCapabilities = {
    readSelection: true,
    readDocument: true,
    replaceSelection: true,
    insertAfterSelection: true,
    addComment: true,
  };

  private state: MockDocumentState;
  private nextCommentId = 1;
  private changeListeners = new Set<(s: MockDocumentState) => void>();
  private selectionListeners = new Set<() => void>();

  constructor(text = SAMPLE_DOCUMENT) {
    this.state = { text, selectionStart: 0, selectionEnd: 0, comments: [] };
  }

  // ---- mock-only API used by the browser preview UI and tests ----

  getState(): MockDocumentState {
    return { ...this.state, comments: [...this.state.comments] };
  }

  setText(text: string): void {
    const len = text.length;
    this.state = {
      ...this.state,
      text,
      selectionStart: Math.min(this.state.selectionStart, len),
      selectionEnd: Math.min(this.state.selectionEnd, len),
    };
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }

  select(start: number, end: number): void {
    const len = this.state.text.length;
    const s = clamp(Math.min(start, end), 0, len);
    const e = clamp(Math.max(start, end), 0, len);
    if (s === this.state.selectionStart && e === this.state.selectionEnd) return;
    this.state = { ...this.state, selectionStart: s, selectionEnd: e };
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }

  /** Select the first occurrence of `needle`. Returns false if not found. */
  selectText(needle: string): boolean {
    const i = this.state.text.indexOf(needle);
    if (i < 0) return false;
    this.select(i, i + needle.length);
    return true;
  }

  subscribe(listener: (s: MockDocumentState) => void): () => void {
    this.changeListeners.add(listener);
    return () => this.changeListeners.delete(listener);
  }

  // ---- OfficeDocumentAdapter ----

  async getSelectedText(): Promise<string> {
    const { text, selectionStart, selectionEnd } = this.state;
    return text.slice(selectionStart, selectionEnd);
  }

  async getDocumentText(opts: ReadOptions = {}): Promise<string> {
    return truncateEnd(this.state.text, opts.maxChars);
  }

  async getSelectionContext(opts: ReadOptions = {}): Promise<SelectionContext> {
    const { text, selectionStart, selectionEnd } = this.state;
    return {
      before: truncateStart(text.slice(0, selectionStart), opts.maxChars),
      selection: text.slice(selectionStart, selectionEnd),
      after: truncateEnd(text.slice(selectionEnd), opts.maxChars),
    };
  }

  async replaceSelection(newText: string): Promise<void> {
    const { text, selectionStart, selectionEnd } = this.state;
    const updated = text.slice(0, selectionStart) + newText + text.slice(selectionEnd);
    const end = selectionStart + newText.length;
    this.state = { ...this.state, text: updated, selectionStart: end, selectionEnd: end };
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }

  async insertAfterSelection(newText: string): Promise<void> {
    // Mirror Word: insert as new paragraph(s) after the paragraph containing the selection end.
    const { text, selectionEnd } = this.state;
    let paraEnd = text.indexOf('\n', selectionEnd);
    if (paraEnd < 0) paraEnd = text.length;
    const insertion = `\n${normalizeNewlines(newText)}`;
    const updated = text.slice(0, paraEnd) + insertion + text.slice(paraEnd);
    const caret = paraEnd + insertion.length;
    this.state = { ...this.state, text: updated, selectionStart: caret, selectionEnd: caret };
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }

  async addComment(comment: string): Promise<void> {
    const { text, selectionStart, selectionEnd } = this.state;
    if (selectionStart === selectionEnd) throw new Error('请先在文档中选中要批注的文本');
    this.state = {
      ...this.state,
      comments: [
        ...this.state.comments,
        { id: this.nextCommentId++, anchor: text.slice(selectionStart, selectionEnd), start: selectionStart, end: selectionEnd, text: comment },
      ],
    };
    this.emitChange();
  }

  onSelectionChanged(listener: () => void): () => void {
    this.selectionListeners.add(listener);
    return () => this.selectionListeners.delete(listener);
  }

  private emitChange() {
    const snapshot = this.getState();
    for (const l of this.changeListeners) l(snapshot);
  }
}

function clamp(n: number, lo: number, hi: number) {
  return Math.max(lo, Math.min(hi, n));
}
