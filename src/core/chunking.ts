/**
 * Structure-aware chunking and context budgeting for long documents.
 *
 * Long full-document (or very long selection) attachments are split along heading / paragraph
 * boundaries so the user can attach one chunk at a time — or a head + tail window — instead of
 * pushing an oversized text into the model's context window.
 *
 * Invariants: chunks are contiguous, non-overlapping and concatenate back to the input; no cut ever
 * lands inside a UTF-16 surrogate pair; a single paragraph larger than the budget is split at
 * sentence ends first and only hard-cut as a last resort.
 */

/** Default per-request character budget for an attachment. */
export const DEFAULT_CONTEXT_BUDGET = 12_000;
export const CONTEXT_BUDGET_OPTIONS = [4_000, 8_000, 12_000, 20_000, 32_000] as const;
export const MIN_CONTEXT_BUDGET = 500;

export interface TextChunk {
  /** 0-based position. */
  index: number;
  /** [start, end) offsets into the source text. */
  start: number;
  end: number;
  text: string;
  chars: number;
  tokens: number;
  /** First heading-like line inside the chunk (if any), for labelling. */
  heading?: string;
}

/** What part of a long text is attached. */
export type AttachmentRange =
  | { kind: 'chunk'; index: number; total: number; start: number; end: number; heading?: string }
  | { kind: 'headTail'; headChars: number; tailChars: number; omittedChars: number };

const CJK_RE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u;

/**
 * Rough token estimate without a tokenizer: CJK characters ≈ 1 token each, other non-space text
 * ≈ 4 characters per token, whitespace runs are nearly free. Meant for budgeting, not billing.
 */
export function estimateTokens(text: string): number {
  let cjk = 0;
  let other = 0;
  let spaces = 0;
  for (const ch of text) {
    if (CJK_RE.test(ch)) cjk++;
    else if (/\s/.test(ch)) spaces++;
    else other++;
  }
  return Math.ceil(cjk + other / 4 + spaces / 8);
}

const HEADING_RE =
  /^\s{0,3}(#{1,6}\s+\S|第[一二三四五六七八九十百千零〇\d]+[章节部分篇卷条]|[一二三四五六七八九十]+[、.．]|[（(][一二三四五六七八九十\d]+[)）]|\d+(\.\d+){0,3}[.、．\s]\s*\S|(chapter|section|part)\s+\w+)/i;

/** Heuristic: short line that looks like a heading (Markdown, Chinese numbering, "1.2 Title" …). */
export function isHeading(line: string): boolean {
  const t = line.trim();
  return !!t && t.length <= 60 && HEADING_RE.test(t) && !/[。！？!?；;，,]$/.test(t);
}

/** Never cut between a high and a low surrogate. */
export function safeCut(text: string, pos: number): number {
  if (pos <= 0 || pos >= text.length) return Math.max(0, Math.min(pos, text.length));
  const prev = text.charCodeAt(pos - 1);
  const next = text.charCodeAt(pos);
  if (prev >= 0xd800 && prev <= 0xdbff && next >= 0xdc00 && next <= 0xdfff) return pos - 1;
  return pos;
}

interface Block {
  start: number;
  end: number;
  heading: boolean;
}

/** Paragraph blocks (each keeps its trailing newline). */
function paragraphs(text: string): Block[] {
  const out: Block[] = [];
  let i = 0;
  while (i < text.length) {
    const nl = text.indexOf('\n', i);
    const end = nl < 0 ? text.length : nl + 1;
    out.push({ start: i, end, heading: isHeading(text.slice(i, end)) });
    i = end;
  }
  return out;
}

const SENTENCE_END = /[。！？!?；;…]["”’」』）)]*|[.](?=\s)|\n/g;

/** Split one oversized block at sentence ends, hard-cutting (surrogate-safe) only when needed. */
function splitBlock(text: string, start: number, end: number, budget: number): Array<[number, number]> {
  const pieces: Array<[number, number]> = [];
  const local = text.slice(start, end);
  const ends: number[] = [];
  SENTENCE_END.lastIndex = 0;
  for (let m = SENTENCE_END.exec(local); m; m = SENTENCE_END.exec(local)) ends.push(m.index + m[0].length);
  let s = 0;
  while (local.length - s > budget) {
    let cut = -1;
    for (const e of ends) {
      if (e <= s) continue;
      if (e - s > budget) break;
      cut = e;
    }
    // Prefer a sentence end in the second half of the window; otherwise hard cut.
    if (cut < 0 || cut - s < budget / 2) cut = safeCut(local, s + budget);
    pieces.push([start + s, start + cut]);
    s = cut;
  }
  if (s < local.length) pieces.push([start + s, end]);
  return pieces;
}

function firstHeading(text: string, start: number, end: number): string | undefined {
  for (const b of paragraphs(text.slice(start, end))) {
    if (b.heading) return text.slice(start + b.start, start + b.end).trim().replace(/^#+\s*/, '');
  }
  return undefined;
}

/**
 * Split `text` into chunks of at most `budget` characters along paragraph boundaries. A heading
 * starts a new chunk once the current one is at least half full, so sections stay together.
 */
export function chunkText(text: string, budget = DEFAULT_CONTEXT_BUDGET): TextChunk[] {
  const max = Math.max(MIN_CONTEXT_BUDGET, Math.floor(budget));
  if (!text) return [];
  const ranges: Array<[number, number]> = [];
  if (text.length <= max) ranges.push([0, text.length]);
  else {
    let curStart = 0;
    let curEnd = 0;
    const close = () => {
      if (curEnd > curStart) ranges.push([curStart, curEnd]);
      curStart = curEnd;
    };
    for (const b of paragraphs(text)) {
      const len = b.end - b.start;
      const cur = curEnd - curStart;
      if (b.heading && cur >= max / 2) close();
      if (len > max) {
        close();
        for (const [s, e] of splitBlock(text, b.start, b.end, max)) ranges.push([s, e]);
        curStart = curEnd = b.end;
        continue;
      }
      if (curEnd - curStart + len > max) close();
      curEnd = b.end;
    }
    close();
  }
  return ranges.map(([start, end], index) => {
    const t = text.slice(start, end);
    return { index, start, end, text: t, chars: t.length, tokens: estimateTokens(t), heading: firstHeading(text, start, end) };
  });
}

export interface HeadTailWindow {
  text: string;
  headChars: number;
  tailChars: number;
  omittedChars: number;
}

/**
 * Keep the beginning and the end of a long text within `budget` characters (≈60% head / 40% tail),
 * snapping to paragraph boundaries when one is close enough, with an explicit omission marker.
 */
export function headTailWindow(text: string, budget = DEFAULT_CONTEXT_BUDGET): HeadTailWindow {
  const max = Math.max(MIN_CONTEXT_BUDGET, Math.floor(budget));
  if (text.length <= max) return { text, headChars: text.length, tailChars: 0, omittedChars: 0 };
  const headTarget = Math.floor(max * 0.6);
  const tailTarget = max - headTarget;
  let head = text.lastIndexOf('\n', headTarget - 1) + 1;
  if (head < headTarget * 0.7) head = headTarget;
  head = safeCut(text, head);
  let tailStart = text.indexOf('\n', text.length - tailTarget);
  tailStart = tailStart < 0 || text.length - (tailStart + 1) < tailTarget * 0.7 ? text.length - tailTarget : tailStart + 1;
  tailStart = Math.max(safeCut(text, tailStart), head);
  const omittedChars = tailStart - head;
  return {
    text: `${text.slice(0, head)}\n…[中间省略 ${omittedChars} 字]…\n${text.slice(tailStart)}`,
    headChars: head,
    tailChars: text.length - tailStart,
    omittedChars,
  };
}

export type RangeChoice = { kind: 'chunk'; index: number } | { kind: 'headTail' };

/** Resolve a user choice into the attached text plus a description of the range. */
export function selectRange(text: string, choice: RangeChoice, budget = DEFAULT_CONTEXT_BUDGET): { text: string; range: AttachmentRange } {
  if (choice.kind === 'headTail') {
    const w = headTailWindow(text, budget);
    return { text: w.text, range: { kind: 'headTail', headChars: w.headChars, tailChars: w.tailChars, omittedChars: w.omittedChars } };
  }
  const chunks = chunkText(text, budget);
  const c = chunks[choice.index];
  if (!c) throw new RangeError(`分段 ${choice.index + 1} 不存在（共 ${chunks.length} 段）`);
  return { text: c.text, range: { kind: 'chunk', index: c.index, total: chunks.length, start: c.start, end: c.end, heading: c.heading } };
}

/** Human-readable range label for attachment chips, e.g. "第 2/5 段" or "首尾窗口". */
export function describeRange(range: AttachmentRange | undefined): string {
  if (!range) return '';
  return range.kind === 'chunk' ? `第 ${range.index + 1}/${range.total} 段` : '首尾窗口';
}

/** Whether a text needs the long-content picker under the given budget. */
export function exceedsBudget(text: string, budget = DEFAULT_CONTEXT_BUDGET): boolean {
  return text.length > Math.max(MIN_CONTEXT_BUDGET, Math.floor(budget));
}
