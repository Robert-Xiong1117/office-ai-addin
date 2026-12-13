/**
 * Host-agnostic document contract. UI and core logic only talk to this interface;
 * every Office.js call lives behind an adapter implementation.
 */

export type HostKind = 'word' | 'excel' | 'powerpoint' | 'mock';

export interface DocumentCapabilities {
  readSelection: boolean;
  readDocument: boolean;
  replaceSelection: boolean;
  insertAfterSelection: boolean;
  addComment: boolean;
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

  replaceSelection(text: string): Promise<void>;
  insertAfterSelection(text: string): Promise<void>;
  addComment(text: string): Promise<void>;

  /** Optional: notify when the user's selection changes. Returns an unsubscribe fn. */
  onSelectionChanged?(listener: () => void): () => void;
}

export type ApplyMode = 'replace' | 'insertAfter' | 'comment';

export class UnsupportedOperationError extends Error {
  constructor(host: HostKind, op: string) {
    super(`Operation "${op}" is not supported in ${host}`);
    this.name = 'UnsupportedOperationError';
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
