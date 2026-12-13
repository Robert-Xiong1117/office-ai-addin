/**
 * Host-agnostic document contract. UI and core logic only talk to this interface;
 * every Office.js call lives behind an adapter implementation.
 */

import type { DocumentRevision } from './revisions';

export type HostKind = 'word' | 'excel' | 'powerpoint' | 'mock';

export interface DocumentCapabilities {
  readSelection: boolean;
  readDocument: boolean;
  replaceSelection: boolean;
  insertAfterSelection: boolean;
  addComment: boolean;
  /** Writes can be recorded as tracked changes (Word: WordApi 1.5 `changeTrackingMode`). */
  trackChanges: boolean;
  /** Existing revisions can be listed and accepted / rejected one by one (Word: WordApi 1.6). */
  manageRevisions?: boolean;
}

/** Options for write-back operations. */
export interface WriteOptions {
  /** Excel: adjacent insertion direction (default below). */
  placement?: 'below' | 'right';
  /** Excel: allow formulas inside tables; default false. Standalone formulas are explicit. */
  allowFormulas?: boolean;
  /** Record the write as a tracked change (revision) instead of a silent edit. */
  trackChanges?: boolean;
}

export interface SelectionContext {
  before: string;
  selection: string;
  after: string;
}

export interface ReadOptions {
  /** Truncate the returned text to at most this many characters. */
  maxChars?: number;
}

export interface OfficeDocumentAdapter {
  readonly host: HostKind;
  /** true when backed by a real Office host, false for the browser mock. */
  readonly isLive: boolean;
  readonly capabilities: DocumentCapabilities;

  getSelectedText(): Promise<string>;
  getDocumentText(opts?: ReadOptions): Promise<string>;
  /** Selection plus surrounding text (each side truncated to `maxChars`). */
  getSelectionContext(opts?: ReadOptions): Promise<SelectionContext>;

  replaceSelection(text: string, opts?: WriteOptions): Promise<void>;
  insertAfterSelection(text: string, opts?: WriteOptions): Promise<void>;
  addComment(text: string): Promise<void>;
  getSelectedData?(): Promise<ExcelRangeData>;
  getUsedRangeData?(): Promise<ExcelRangeData | null>;
  getCurrentSlide?(): Promise<SlideOutline>;
  getPresentationOutline?(): Promise<SlideOutline[]>;
  createSlides?(text: string): Promise<void>;

  /**
   * Optional revision (tracked change) management, available when `capabilities.manageRevisions`
   * is true. See `src/office/revisions.ts` (`supportsRevisions`, `RevisionsUnsupportedError`).
   */
  listRevisions?(): Promise<DocumentRevision[]>;
  acceptRevision?(id: string): Promise<void>;
  rejectRevision?(id: string): Promise<void>;
  /** Accept every pending revision; resolves to the number processed. */
  acceptAllRevisions?(): Promise<number>;
  /** Reject every pending revision; resolves to the number processed. */
  rejectAllRevisions?(): Promise<number>;

  /** Optional: notify when the user's selection changes. Returns an unsubscribe fn. */
  onSelectionChanged?(listener: () => void): () => void;
}

export type CellValue = string | number | boolean;
export interface ExcelRangeData {
  address: string;
  worksheet: string;
  values: CellValue[][];
  formulas: CellValue[][];
  rowCount: number;
  columnCount: number;
  truncated?: boolean;
}
export interface SlideOutline {
  id: string;
  page: number;
  title: string;
  texts: string[];
}

export type ApplyMode = 'replace' | 'insertAfter' | 'comment';

export class UnsupportedOperationError extends Error {
  constructor(host: HostKind, op: string) {
    super(`Operation "${op}" is not supported in ${host}`);
    this.name = 'UnsupportedOperationError';
  }
}

/**
 * Structured error raised when the user asked for a tracked-changes write but the host cannot
 * record revisions. Never silently falls back to an untracked write.
 */
export class TrackChangesUnsupportedError extends Error {
  readonly code = 'TRACK_CHANGES_UNSUPPORTED' as const;
  constructor(
    readonly host: HostKind,
    readonly requirement = host === 'word' ? 'WordApi 1.5' : undefined,
  ) {
    super(
      host === 'word'
        ? '当前 Word 版本不支持修订模式写入（需要 WordApi 1.5）。请升级 Office，或关闭「修订模式写入」后直接写入。'
        : `当前宿主（${host}）不支持修订模式写入。请关闭「修订模式写入」后直接写入。`,
    );
    this.name = 'TrackChangesUnsupportedError';
  }
}

export function truncateEnd(text: string, maxChars?: number): string {
  if (!maxChars || text.length <= maxChars) return text;
  return `${text.slice(0, maxChars)}\n…[truncated]`;
}

export function truncateStart(text: string, maxChars?: number): string {
  if (!maxChars || text.length <= maxChars) return text;
  return `[truncated]…\n${text.slice(text.length - maxChars)}`;
}

/** Word uses \r as paragraph separator; normalise to \n for prompts. */
export function normalizeNewlines(text: string): string {
  return text.replace(/\r\n?/g, '\n');
}
