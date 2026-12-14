import {
  normalizeNewlines,
  truncateEnd,
  truncateStart,
  type DocumentCapabilities,
  type OfficeDocumentAdapter,
  type ReadOptions,
  type SelectionContext,
  type WriteOptions,
} from './types';
import { RevisionNotFoundError, revisionSnippet, type DocumentRevision } from './revisions';

export interface MockComment {
  id: number;
  /** Quoted text the comment is anchored on. */
  anchor: string;
  start: number;
  end: number;
  text: string;
}

/** A tracked change recorded by a write with `{ trackChanges: true }` (mirrors a Word revision). */
export interface MockRevision {
  id: number;
  /** `delete`: only the removed text is still pending (its insertion was already accepted / rejected). */
  type: 'replace' | 'insert' | 'delete';
  /** Original text removed by the write ('' for pure insertions). */
  deleted: string;
  /** New text written. */
  inserted: string;
  /** Range of the inserted text in the document (start === end for `delete`: where the removed text was). */
  start: number;
  end: number;
  author: string;
  timestamp: number;
}

export interface MockDocumentState {
  text: string;
  selectionStart: number;
  selectionEnd: number;
  comments: MockComment[];
  /** Tracked changes, oldest first. */
  revisions: MockRevision[];
}

export interface MockAdapterOptions {
  now?: () => number;
  author?: string;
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
    trackChanges: true,
    manageRevisions: true,
  };

  private state: MockDocumentState;
  private nextCommentId = 1;
  private nextRevisionId = 1;
  private readonly now: () => number;
  private readonly author: string;
  private changeListeners = new Set<(s: MockDocumentState) => void>();
  private selectionListeners = new Set<() => void>();

  constructor(text = SAMPLE_DOCUMENT, opts: MockAdapterOptions = {}) {
    this.state = { text, selectionStart: 0, selectionEnd: 0, comments: [], revisions: [] };
    this.now = opts.now ?? Date.now;
    this.author = opts.author ?? 'Office AI';
  }

  // ---- mock-only API used by the browser preview UI and tests ----

  getState(): MockDocumentState {
    return { ...this.state, comments: [...this.state.comments], revisions: [...this.state.revisions] };
  }

  /** Forget all tracked-change records (the text keeps its current content). */
  clearRevisions(): void {
    if (!this.state.revisions.length) return;
    this.state = { ...this.state, revisions: [] };
    this.emitChange();
  }

  /** Select the text inserted by a revision (clamped to the current document). Returns false if unknown. */
  selectRevision(id: number): boolean {
    const r = this.state.revisions.find((x) => x.id === id);
    if (!r) return false;
    this.select(r.start, r.end);
    return true;
  }

  setText(text: string): void {
    const previous = this.state.text;
    let start = 0;
    while (start < previous.length && start < text.length && previous[start] === text[start]) start++;
    let suffix = 0;
    while (suffix < previous.length - start && suffix < text.length - start && previous[previous.length - 1 - suffix] === text[text.length - 1 - suffix]) suffix++;
    const removed = previous.length - start - suffix;
    const added = text.length - start - suffix;
    // Direct textarea edits are untracked. Keep disjoint annotations anchored;
    // invalidate touched records rather than later deleting unrelated new text.
    const untouched = this.state.revisions.filter((r) => removed === 0
      ? !(r.start < start && start < r.end)
      : !(r.start < start + removed && r.end > start) && !(r.start === r.end && r.start >= start && r.start < start + removed));
    const len = text.length;
    this.state = {
      ...this.state,
      text,
      revisions: shiftRevisions(untouched, start, removed, added),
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

  async replaceSelection(newText: string, opts: WriteOptions = {}): Promise<void> {
    const { text, selectionStart, selectionEnd } = this.state;
    const updated = text.slice(0, selectionStart) + newText + text.slice(selectionEnd);
    const end = selectionStart + newText.length;
    const deleted = text.slice(selectionStart, selectionEnd);
    const shifted = shiftRevisions(this.state.revisions, selectionStart, selectionEnd - selectionStart, newText.length);
    const revisions = opts.trackChanges ? [...shifted, this.revision(deleted ? 'replace' : 'insert', deleted, newText, selectionStart, end)] : shifted;
    this.state = { ...this.state, text: updated, selectionStart: end, selectionEnd: end, revisions };
    this.emitChange();
    for (const l of this.selectionListeners) l();
  }

  async insertAfterSelection(newText: string, opts: WriteOptions = {}): Promise<void> {
    // Mirror Word: insert as new paragraph(s) after the paragraph containing the selection end.
    const { text, selectionEnd } = this.state;
    let paraEnd = text.indexOf('\n', selectionEnd);
    if (paraEnd < 0) paraEnd = text.length;
    const insertion = `\n${normalizeNewlines(newText)}`;
    const updated = text.slice(0, paraEnd) + insertion + text.slice(paraEnd);
    const caret = paraEnd + insertion.length;
    const shifted = shiftRevisions(this.state.revisions, paraEnd, 0, insertion.length);
    const revisions = opts.trackChanges ? [...shifted, this.revision('insert', '', insertion, paraEnd, caret)] : shifted;
    this.state = { ...this.state, text: updated, selectionStart: caret, selectionEnd: caret, revisions };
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

  // ---- revision management ----
  // A `replace` revision is exposed as two entries — the deletion of the original text and the
  // insertion of the new text — like Word lists them, so each half can be resolved separately.

  async listRevisions(): Promise<DocumentRevision[]> {
    const out: DocumentRevision[] = [];
    for (const r of [...this.state.revisions].sort((a, b) => a.start - b.start || a.id - b.id)) {
      const date = new Date(r.timestamp).toISOString();
      if (r.deleted) out.push({ id: `m${r.id}-del`, type: 'deletion', text: r.deleted, author: r.author, date, snippet: revisionSnippet(r.deleted) });
      if (r.inserted) out.push({ id: `m${r.id}-ins`, type: 'insertion', text: r.inserted, author: r.author, date, snippet: revisionSnippet(r.inserted) });
    }
    return out;
  }

  async acceptRevision(id: string): Promise<void> {
    this.resolveRevision(id, true);
  }

  async rejectRevision(id: string): Promise<void> {
    this.resolveRevision(id, false);
  }

  async acceptAllRevisions(): Promise<number> {
    const n = (await this.listRevisions()).length;
    // Accepting keeps the current text (insertions stay, deletions stay deleted).
    if (n) {
      this.state = { ...this.state, revisions: [] };
      this.emitChange();
    }
    return n;
  }

  async rejectAllRevisions(): Promise<number> {
    const list = await this.listRevisions();
    // Newest first so every rollback sees the document as it was right after that write.
    const ordered = [...this.state.revisions].sort((a, b) => b.id - a.id);
    for (const r of ordered) {
      if (r.inserted) this.resolveRevision(`m${r.id}-ins`, false, false);
      if (r.deleted) this.resolveRevision(`m${r.id}-del`, false, false);
    }
    if (list.length) {
      this.emitChange();
      for (const l of this.selectionListeners) l();
    }
    return list.length;
  }

  private resolveRevision(id: string, accept: boolean, notify = true): void {
    const m = /^m(\d+)-(ins|del)$/.exec(id);
    const r = m ? this.state.revisions.find((x) => x.id === Number(m[1])) : undefined;
    if (!m || !r || (m[2] === 'ins' ? !r.inserted : !r.deleted)) throw new RevisionNotFoundError(id);
    const others = this.state.revisions.filter((x) => x !== r);
    let { text, selectionStart, selectionEnd } = this.state;
    let next: MockRevision | undefined;
    let revisions = others;

    if (m[2] === 'ins') {
      if (!accept) {
        // Roll the insertion back: remove its text from the document.
        const len = r.end - r.start;
        text = text.slice(0, r.start) + text.slice(r.end);
        revisions = shiftRevisions(others, r.start, len, 0);
        selectionStart = shiftPos(selectionStart, r.start, len, 0);
        selectionEnd = shiftPos(selectionEnd, r.start, len, 0);
      }
      next = r.deleted ? { ...r, type: 'delete', inserted: '', end: r.start } : undefined;
    } else {
      if (!accept) {
        // Restore the deleted original text in front of whatever replaced it.
        const len = r.deleted.length;
        text = text.slice(0, r.start) + r.deleted + text.slice(r.start);
        revisions = shiftRevisions(others, r.start, 0, len);
        selectionStart = shiftPos(selectionStart, r.start, 0, len);
        selectionEnd = shiftPos(selectionEnd, r.start, 0, len);
        next = r.inserted ? { ...r, type: 'insert', deleted: '', start: r.start + len, end: r.end + len } : undefined;
      } else {
        next = r.inserted ? { ...r, type: 'insert', deleted: '' } : undefined;
      }
    }
    if (next) revisions = [...revisions, next].sort((a, b) => a.id - b.id);
    this.state = { ...this.state, text, selectionStart, selectionEnd, revisions };
    if (notify) {
      this.emitChange();
      for (const l of this.selectionListeners) l();
    }
  }

  onSelectionChanged(listener: () => void): () => void {
    this.selectionListeners.add(listener);
    return () => this.selectionListeners.delete(listener);
  }

  private revision(type: MockRevision['type'], deleted: string, inserted: string, start: number, end: number): MockRevision {
    return { id: this.nextRevisionId++, type, deleted, inserted, start, end, author: this.author, timestamp: this.now() };
  }

  private emitChange() {
    const snapshot = this.getState();
    for (const l of this.changeListeners) l(snapshot);
  }
}

/** Keep earlier revision ranges pointing at their text after an edit replacing `removed` chars at `at` with `added` chars. */
function shiftRevisions(revisions: MockRevision[], at: number, removed: number, added: number): MockRevision[] {
  const delta = added - removed;
  if (!revisions.length || (delta === 0 && removed === 0)) return revisions;
  return revisions.map((r) => {
    if (r.end <= at) return r;
    if (r.start >= at + removed) return { ...r, start: r.start + delta, end: r.end + delta };
    const start = Math.min(r.start, at);
    return { ...r, start, end: Math.max(start, r.end + delta) };
  });
}

/** Map a caret position across an edit replacing `removed` chars at `at` with `added` chars. */
function shiftPos(pos: number, at: number, removed: number, added: number): number {
  if (pos <= at) return pos;
  if (pos >= at + removed) return pos + added - removed;
  return at;
}

function clamp(n: number, lo: number, hi: number) {
  return Math.max(lo, Math.min(hi, n));
}
