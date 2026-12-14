/**
 * Per-revision (tracked change) review: list, accept and reject revisions one by one or all at once.
 *
 * The contract (`DocumentRevision`, `RevisionManager`, structured errors) is host-agnostic. The Word
 * implementation is built on the WordApi 1.6 `TrackedChange` API (`body.getTrackedChanges()`,
 * `trackedChange.accept()/reject()`, `TrackedChangeCollection.acceptAll()/rejectAll()`) and only
 * touches `Word.*` objects through the injected request context so it stays unit-testable.
 */
import type { HostKind, OfficeDocumentAdapter } from './types';

export type RevisionType = 'insertion' | 'deletion' | 'other';

export interface DocumentRevision {
  /** Stable for as long as the revision list does not change; pass it back to accept/reject. */
  id: string;
  type: RevisionType;
  /** Text inserted or deleted by the revision. */
  text: string;
  author: string;
  /** ISO-8601 timestamp when known. */
  date?: string;
  /** Short single-line preview of `text` for list rendering. */
  snippet: string;
}

/** Optional revision-management surface of an `OfficeDocumentAdapter`. */
export interface RevisionManager {
  listRevisions(): Promise<DocumentRevision[]>;
  acceptRevision(id: string): Promise<void>;
  rejectRevision(id: string): Promise<void>;
  /** Returns the number of revisions accepted. */
  acceptAllRevisions(): Promise<number>;
  /** Returns the number of revisions rejected. */
  rejectAllRevisions(): Promise<number>;
}

/** Host cannot list / accept / reject revisions (Word < WordApi 1.6, Excel, PowerPoint …). */
export class RevisionsUnsupportedError extends Error {
  readonly code = 'REVISIONS_UNSUPPORTED' as const;
  constructor(
    readonly host: HostKind,
    readonly requirement = host === 'word' ? 'WordApi 1.6' : undefined,
  ) {
    super(
      host === 'word'
        ? '当前 Word 版本不支持逐条修订管理（需要 WordApi 1.6）。请升级 Office，或在 Word「审阅」选项卡中手动处理修订。'
        : `当前宿主（${host}）不支持修订管理。`,
    );
    this.name = 'RevisionsUnsupportedError';
  }
}

/** The revision was already resolved or the document changed since the list was read. */
export class RevisionNotFoundError extends Error {
  readonly code = 'REVISION_NOT_FOUND' as const;
  constructor(readonly revisionId: string) {
    super('找不到该修订：它可能已被处理或文档已变更，请刷新修订列表。');
    this.name = 'RevisionNotFoundError';
  }
}

/** Whether an adapter can manage revisions (capability flag set and methods present). */
export function supportsRevisions(adapter: OfficeDocumentAdapter): adapter is OfficeDocumentAdapter & RevisionManager {
  return (
    !!adapter.capabilities.manageRevisions &&
    typeof adapter.listRevisions === 'function' &&
    typeof adapter.acceptRevision === 'function' &&
    typeof adapter.rejectRevision === 'function' &&
    typeof adapter.acceptAllRevisions === 'function' &&
    typeof adapter.rejectAllRevisions === 'function'
  );
}

/** Single-line preview: whitespace collapsed, clipped to `max` characters (surrogate-safe). */
export function revisionSnippet(text: string, max = 60): string {
  const flat = text.replace(/\s+/g, ' ').trim();
  const chars = Array.from(flat);
  return chars.length > max ? `${chars.slice(0, max).join('')}…` : flat;
}

/** Small deterministic hash (FNV-1a, base36) used to fingerprint revision ids. */
export function fingerprint(text: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(36);
}

export function countRevisions(list: DocumentRevision[]): { insertion: number; deletion: number; other: number } {
  const out = { insertion: 0, deletion: 0, other: 0 };
  for (const r of list) out[r.type]++;
  return out;
}

// ---------------------------------------------------------------------------------------------
// Word implementation (WordApi 1.6 TrackedChange API)
// ---------------------------------------------------------------------------------------------

/** Minimal structural view of `Word.TrackedChange` used here (keeps tests free of Office typings). */
interface WordTrackedChangeLike {
  author: string;
  date: Date | string;
  text: string;
  type: string;
  accept(): void;
  reject(): void;
}

interface WordTrackedChangeCollectionLike {
  items: WordTrackedChangeLike[];
  load(props: string): unknown;
  acceptAll(): void;
  rejectAll(): void;
}

interface WordContextLike {
  document: { body: { getTrackedChanges(): WordTrackedChangeCollectionLike } };
  sync(): Promise<unknown>;
}

export type WordRevisionRunner = <T>(batch: (ctx: WordContextLike) => Promise<T>) => Promise<T>;

function wordType(type: string): RevisionType {
  // Word.TrackedChangeType: 'None' | 'Added' | 'Deleted' | 'Formatted'
  if (type === 'Added') return 'insertion';
  if (type === 'Deleted') return 'deletion';
  return 'other';
}

function isoDate(d: Date | string | undefined): string | undefined {
  if (!d) return undefined;
  const date = d instanceof Date ? d : new Date(d);
  return Number.isNaN(date.getTime()) ? undefined : date.toISOString();
}

/**
 * Word tracked changes carry no id; we derive one from the position in the collection plus a
 * fingerprint of type/author/text and the full collection (including dates). Any
 * collection change invalidates old ids, including identical adjacent changes.
 */
function collectionFingerprint(items: WordTrackedChangeLike[]): string {
  return fingerprint(JSON.stringify(items.map((tc) => [tc.type, tc.author, tc.text, isoDate(tc.date)])));
}

function wordRevisionId(index: number, tc: WordTrackedChangeLike, snapshot: string): string {
  return `w${index}-${snapshot}-${fingerprint(`${tc.type}\u0000${tc.author}\u0000${tc.text}`)}`;
}

function toRevision(index: number, tc: WordTrackedChangeLike, snapshot: string): DocumentRevision {
  const text = (tc.text ?? '').replace(/\r\n?/g, '\n');
  return { id: wordRevisionId(index, tc, snapshot), type: wordType(tc.type), text, author: tc.author || '未知作者', date: isoDate(tc.date), snippet: revisionSnippet(text) };
}

async function loadTrackedChanges(ctx: WordContextLike): Promise<WordTrackedChangeCollectionLike> {
  const changes = ctx.document.body.getTrackedChanges();
  changes.load('items/author,items/date,items/text,items/type');
  await ctx.sync();
  return changes;
}

export function wordListRevisions(run: WordRevisionRunner): Promise<DocumentRevision[]> {
  return run(async (ctx) => {
    const { items } = await loadTrackedChanges(ctx);
    const snapshot = collectionFingerprint(items);
    return items.map((tc, i) => toRevision(i, tc, snapshot));
  });
}

export function wordResolveRevision(run: WordRevisionRunner, id: string, accept: boolean): Promise<void> {
  return run(async (ctx) => {
    const changes = await loadTrackedChanges(ctx);
    const snapshot = collectionFingerprint(changes.items);
    const index = changes.items.findIndex((tc, i) => wordRevisionId(i, tc, snapshot) === id);
    if (index < 0) throw new RevisionNotFoundError(id);
    const tc = changes.items[index];
    if (accept) tc.accept();
    else tc.reject();
    await ctx.sync();
  });
}

export function wordResolveAll(run: WordRevisionRunner, accept: boolean): Promise<number> {
  return run(async (ctx) => {
    const changes = await loadTrackedChanges(ctx);
    const n = changes.items.length;
    if (!n) return 0;
    if (accept) changes.acceptAll();
    else changes.rejectAll();
    await ctx.sync();
    return n;
  });
}
