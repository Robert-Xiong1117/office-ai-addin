/**
 * Lightweight text diff (no dependencies) for previewing a write-back before it happens.
 *
 * - Tokenises at paragraph, word or character level. Word level is CJK-aware: every Han/Kana/Hangul
 *   character is its own token while Latin/Greek/Cyrillic words and digit runs stay whole, so mixed
 *   Chinese/English text diffs naturally. Character level works on code points (never splits a
 *   surrogate pair).
 * - Uses Myers' O(ND) algorithm, iteratively (no recursion → no stack overflow), after trimming the
 *   common prefix/suffix.
 * - Complexity guard: the edit distance explored is capped so that (n + m) · D stays under
 *   `maxCost` and the stored trace under `maxEdits²`. When the cap is hit the diff retries at a
 *   coarser granularity (char → word → paragraph) and finally degrades to "delete all / insert all".
 */

export type DiffOpType = 'equal' | 'insert' | 'delete';

export interface DiffOp {
  type: DiffOpType;
  text: string;
}

export type DiffGranularity = 'char' | 'word' | 'paragraph';

export interface DiffStats {
  /** Inserted characters (code points). */
  inserted: number;
  /** Deleted characters (code points). */
  deleted: number;
  /** Unchanged characters (code points). */
  unchanged: number;
}

export interface DiffResult {
  ops: DiffOp[];
  stats: DiffStats;
  /** Granularity actually used. */
  granularity: DiffGranularity;
  /** The requested granularity was too expensive and a coarser one was used. */
  coarsened: boolean;
  /** Even paragraph level was too expensive: the result is a whole-text replacement. */
  degraded: boolean;
}

export interface DiffOptions {
  /** Starting granularity (default: word). */
  granularity?: DiffGranularity;
  /** Upper bound on the explored edit distance D (bounds trace memory ≈ D²). */
  maxEdits?: number;
  /** Upper bound on (n + m) · D token comparisons. */
  maxCost?: number;
  /** Inputs longer than this (characters, combined) skip straight to paragraph level. */
  maxFineChars?: number;
}

export const DIFF_DEFAULTS = {
  maxEdits: 2000,
  maxCost: 8_000_000,
  maxFineChars: 60_000,
} as const;

const CJK = '\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Hangul}';
const WORD_RE = new RegExp(`[${CJK}]|[\\p{Script=Latin}\\p{Script=Greek}\\p{Script=Cyrillic}\\p{N}_]+|\\s+|[^]`, 'gu');
const PARAGRAPH_RE = /[^\n]*\n|[^\n]+/g;

/** Split text into tokens; concatenating the tokens always gives back the input. */
export function tokenize(text: string, granularity: DiffGranularity): string[] {
  if (!text) return [];
  switch (granularity) {
    case 'char':
      return Array.from(text);
    case 'word':
      return text.match(WORD_RE) ?? [];
    case 'paragraph':
      return text.match(PARAGRAPH_RE) ?? [];
  }
}

/** Number of Unicode code points (what the UI reports as 字). */
export function countChars(text: string): number {
  let n = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff && i + 1 < text.length) {
      const d = text.charCodeAt(i + 1);
      if (d >= 0xdc00 && d <= 0xdfff) i++;
    }
    n++;
  }
  return n;
}

type Edit = { type: DiffOpType; token: string };

/**
 * Myers diff on token arrays. Returns null when the edit distance exceeds `maxD`.
 * Snapshots of V for each d are stored compactly (2d + 1 entries) for the backtrack.
 */
function myers(a: string[], b: string[], maxD: number): Edit[] | null {
  const n = a.length;
  const m = b.length;
  const max = n + m;
  if (max === 0) return [];
  const off = max + 1;
  const v = new Int32Array(2 * max + 3);
  const trace: Int32Array[] = [];
  const limit = Math.min(max, maxD);

  for (let d = 0; d <= limit; d++) {
    for (let k = -d; k <= d; k += 2) {
      let x = k === -d || (k !== d && v[off + k - 1] < v[off + k + 1]) ? v[off + k + 1] : v[off + k - 1] + 1;
      let y = x - k;
      while (x < n && y < m && a[x] === b[y]) {
        x++;
        y++;
      }
      v[off + k] = x;
      if (x >= n && y >= m) return backtrack(a, b, trace, d);
    }
    trace.push(v.slice(off - d, off + d + 1));
  }
  return null;
}

function backtrack(a: string[], b: string[], trace: Int32Array[], dFinal: number): Edit[] {
  const out: Edit[] = [];
  let x = a.length;
  let y = b.length;
  for (let d = dFinal; d > 0; d--) {
    const prev = trace[d - 1]; // V after step d-1, indexed by k + (d - 1)
    const at = (k: number) => prev[k + d - 1];
    const k = x - y;
    const down = k === -d || (k !== d && at(k - 1) < at(k + 1));
    const prevK = down ? k + 1 : k - 1;
    const prevX = at(prevK);
    const prevY = prevX - prevK;
    const startX = down ? prevX : prevX + 1;
    while (x > startX) {
      out.push({ type: 'equal', token: a[x - 1] });
      x--;
      y--;
    }
    if (down) out.push({ type: 'insert', token: b[prevY] });
    else out.push({ type: 'delete', token: a[prevX] });
    x = prevX;
    y = prevY;
  }
  while (x > 0) {
    out.push({ type: 'equal', token: a[x - 1] });
    x--;
  }
  return out.reverse();
}

/** Merge consecutive edits; inside each changed run emit the deletion before the insertion. */
function toOps(edits: Edit[]): DiffOp[] {
  const ops: DiffOp[] = [];
  let del = '';
  let ins = '';
  const flush = () => {
    if (del) ops.push({ type: 'delete', text: del });
    if (ins) ops.push({ type: 'insert', text: ins });
    del = ins = '';
  };
  for (const e of edits) {
    if (e.type === 'delete') del += e.token;
    else if (e.type === 'insert') ins += e.token;
    else {
      flush();
      const last = ops.at(-1);
      if (last?.type === 'equal') last.text += e.token;
      else ops.push({ type: 'equal', text: e.token });
    }
  }
  flush();
  return ops;
}

function diffTokens(a: string[], b: string[], opts: Required<Omit<DiffOptions, 'granularity' | 'maxFineChars'>>): Edit[] | null {
  let pre = 0;
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
  let suf = 0;
  while (suf < a.length - pre && suf < b.length - pre && a[a.length - 1 - suf] === b[b.length - 1 - suf]) suf++;
  const midA = a.slice(pre, a.length - suf);
  const midB = b.slice(pre, b.length - suf);
  const span = midA.length + midB.length;
  const maxD = Math.min(opts.maxEdits, span ? Math.floor(opts.maxCost / span) : 0);
  const mid = myers(midA, midB, maxD);
  if (!mid) return null;
  return [
    ...a.slice(0, pre).map((token): Edit => ({ type: 'equal', token })),
    ...mid,
    ...a.slice(a.length - suf).map((token): Edit => ({ type: 'equal', token })),
  ];
}

export function diffStats(ops: DiffOp[]): DiffStats {
  const stats: DiffStats = { inserted: 0, deleted: 0, unchanged: 0 };
  for (const op of ops) {
    const n = countChars(op.text);
    if (op.type === 'insert') stats.inserted += n;
    else if (op.type === 'delete') stats.deleted += n;
    else stats.unchanged += n;
  }
  return stats;
}

const ORDER: DiffGranularity[] = ['char', 'word', 'paragraph'];

/** Diff `before` → `after`. Always terminates within the configured complexity budget. */
export function diffText(before: string, after: string, options: DiffOptions = {}): DiffResult {
  const limits = {
    maxEdits: options.maxEdits ?? DIFF_DEFAULTS.maxEdits,
    maxCost: options.maxCost ?? DIFF_DEFAULTS.maxCost,
  };
  const maxFineChars = options.maxFineChars ?? DIFF_DEFAULTS.maxFineChars;
  const requested = options.granularity ?? 'word';
  let start = ORDER.indexOf(requested);
  if (before.length + after.length > maxFineChars) start = Math.max(start, ORDER.indexOf('paragraph'));

  if (before === after) {
    const ops: DiffOp[] = before ? [{ type: 'equal', text: before }] : [];
    return { ops, stats: diffStats(ops), granularity: requested, coarsened: false, degraded: false };
  }

  for (let i = start; i < ORDER.length; i++) {
    const g = ORDER[i];
    const edits = diffTokens(tokenize(before, g), tokenize(after, g), limits);
    if (edits) {
      const ops = toOps(edits);
      return { ops, stats: diffStats(ops), granularity: g, coarsened: g !== requested, degraded: false };
    }
  }
  const ops: DiffOp[] = [];
  if (before) ops.push({ type: 'delete', text: before });
  if (after) ops.push({ type: 'insert', text: after });
  return { ops, stats: diffStats(ops), granularity: 'paragraph', coarsened: true, degraded: true };
}

/** Rebuild the original / new text from ops (used by tests and as a sanity check). */
export function applyOps(ops: DiffOp[], side: 'before' | 'after'): string {
  return ops
    .filter((o) => o.type === 'equal' || (side === 'before' ? o.type === 'delete' : o.type === 'insert'))
    .map((o) => o.text)
    .join('');
}
