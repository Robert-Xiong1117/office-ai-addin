/**
 * Cross-chunk Map-Reduce over long documents.
 *
 *   text ──chunkText──▶ segments ──map (bounded concurrency, retries)──▶ partial results
 *        ──reduce (recursive while over budget, capped rounds)──▶ final answer
 *
 * The engine only needs a `complete()` function (any `AIProvider` fits), reports progress after
 * every state change, honours an `AbortSignal` everywhere (pending segments never start, running
 * requests receive the signal, retries / backoff stop) and tolerates individual segment failures.
 */
import type { AIProvider, ChatRequest } from '../providers/types';
import type { ChatTurn, ConversationStore } from './conversations';
import { chunkText, DEFAULT_CONTEXT_BUDGET, MIN_CONTEXT_BUDGET, type TextChunk } from './chunking';

export type MapReduceTemplateId = 'summary' | 'keypoints' | 'review' | 'custom';

export interface MapReduceTemplate {
  id: MapReduceTemplateId;
  label: string;
  description: string;
  /** Instruction applied to each segment. */
  mapPrompt: string;
  /** Instruction applied to the collected segment results to produce the final answer. */
  reducePrompt: string;
  /** Instruction for intermediate (recursive) reduce rounds; defaults to a condensing merge. */
  combinePrompt?: string;
}

export const MAP_REDUCE_TEMPLATES: Record<Exclude<MapReduceTemplateId, 'custom'>, MapReduceTemplate> = {
  summary: {
    id: 'summary',
    label: '全局摘要',
    description: '逐段概括，再合成一份全文摘要',
    mapPrompt: '请用中文概括以下文档分段的核心内容（保留关键事实、数据与结论），不超过 300 字。只输出摘要本身。',
    reducePrompt:
      '以下是同一文档按顺序各分段的摘要。请整合为一份完整、连贯、不重复的全文摘要：先用 2–3 句话概述全文主旨，再按文档结构分点列出主要内容。使用 Markdown。',
  },
  keypoints: {
    id: 'keypoints',
    label: '关键要点 / 行动项',
    description: '逐段提炼要点与行动项，再去重合并',
    mapPrompt:
      '请从以下文档分段中提炼关键要点与行动项（待办、负责人、截止时间，如有）。用 Markdown 列表输出，分「要点」「行动项」两部分；没有则写“无”。',
    reducePrompt:
      '以下是同一文档各分段提炼的要点与行动项。请去重、合并同类项，按重要性排序，输出两个部分：「## 关键要点」与「## 行动项」（行动项尽量包含负责人与截止时间）。',
  },
  review: {
    id: 'review',
    label: '全文问题审阅',
    description: '逐段审阅逻辑、事实、表述与错别字问题，再汇总',
    mapPrompt:
      '请审阅以下文档分段，找出逻辑漏洞、事实或数据疑点、前后矛盾、表述不清与错别字。每条问题写明原文位置（引用原句片段）、问题与修改建议；没有问题则写“未发现明显问题”。',
    reducePrompt:
      '以下是同一文档各分段的审阅意见。请汇总为一份全文审阅报告：先给出总体评价，再按严重程度（严重 / 一般 / 轻微）分组列出问题，每条保留原文引用与修改建议，合并重复项，并指出跨分段的前后矛盾。',
  },
};

export const DEFAULT_COMBINE_PROMPT =
  '以下是同一文档若干连续分段的处理结果。请在不丢失关键信息的前提下合并、去重并压缩为一份更精炼的中间结果，保持原有的结构与格式。';

export const MAP_REDUCE_SYSTEM_PROMPT =
  '你是长文档处理助手，正在以 Map-Reduce 方式分段处理一篇长文档。严格依据提供的内容作答，不要编造；只输出结果本身，不要寒暄。';

export interface CustomPrompts {
  mapPrompt: string;
  reducePrompt: string;
}

/** Resolve a template id (+ custom prompts for `custom`) into a full template. */
export function resolveTemplate(id: MapReduceTemplateId, custom?: Partial<CustomPrompts>): MapReduceTemplate {
  if (id !== 'custom') return MAP_REDUCE_TEMPLATES[id];
  const mapPrompt = custom?.mapPrompt?.trim();
  const reducePrompt = custom?.reducePrompt?.trim();
  if (!mapPrompt || !reducePrompt) throw new MapReduceError('自定义模式需要同时填写 Map 与 Reduce 提示词', 'INVALID_OPTIONS');
  return { id, label: '自定义', description: '自定义 Map / Reduce 提示词', mapPrompt, reducePrompt };
}

export type SegmentStatus = 'pending' | 'running' | 'retrying' | 'done' | 'error';

export interface SegmentState {
  index: number;
  heading?: string;
  chars: number;
  status: SegmentStatus;
  /** Requests made for this segment so far (1 + retries). */
  attempts: number;
  output?: string;
  error?: string;
}

export type MapReducePhase = 'map' | 'reduce' | 'done';

export interface MapReduceProgress {
  phase: MapReducePhase;
  total: number;
  /** Segments finished (successfully or not). */
  completed: number;
  succeeded: number;
  failed: number;
  segments: SegmentState[];
  /** 0 during map; 1.. for each reduce round (the last round produces the final answer). */
  reduceRound: number;
  /** Groups in the current reduce round and how many are done. */
  reduceGroups: number;
  reduceCompleted: number;
}

export interface MapReduceResult {
  output: string;
  template: MapReduceTemplate;
  segments: SegmentState[];
  /** Reduce rounds run (0 when the document fits one segment). */
  reduceRounds: number;
  /** At least one intermediate or final reduce input was clipped to its budget. */
  clipped: boolean;
  failedSegments: number[];
  /** Model requests issued (including retries). */
  requests: number;
}

export type MapReduceErrorCode = 'ABORTED' | 'ALL_SEGMENTS_FAILED' | 'TOO_MANY_FAILURES' | 'REDUCE_FAILED' | 'EMPTY_INPUT' | 'INVALID_OPTIONS';

export class MapReduceError extends Error {
  constructor(
    message: string,
    readonly code: MapReduceErrorCode,
  ) {
    super(message);
    this.name = code === 'ABORTED' ? 'AbortError' : 'MapReduceError';
  }
}

export type CompleteFn = (req: ChatRequest) => Promise<string>;

export interface MapReduceOptions {
  text: string;
  /** Anything with `complete()` (an `AIProvider`) or a bare completion function. */
  provider: Pick<AIProvider, 'complete'> | CompleteFn;
  template: MapReduceTemplate;
  /** Per-segment character budget (default `DEFAULT_CONTEXT_BUDGET`). */
  budget?: number;
  /** Max characters of combined map output sent to one reduce request (default = budget). */
  reduceBudget?: number;
  /** Parallel segment requests (default 2; 1 = sequential). */
  concurrency?: number;
  /** Retries per failed request (default 1). */
  retries?: number;
  /** Base backoff between retries in ms (default 800, multiplied by the attempt number). */
  retryDelayMs?: number;
  /** Max reduce rounds before the final reduce input is clipped (default 4, min 1). */
  maxReduceRounds?: number;
  /** Max failed segments tolerated (default: all but one must succeed — i.e. Infinity). */
  maxFailedSegments?: number;
  systemPrompt?: string;
  signal?: AbortSignal;
  onProgress?: (p: MapReduceProgress) => void;
  /** Injectable for tests. */
  sleep?: (ms: number, signal?: AbortSignal) => Promise<void>;
}

export const DEFAULT_CONCURRENCY = 2;
export const DEFAULT_MAX_REDUCE_ROUNDS = 4;

function abortError(): MapReduceError {
  return new MapReduceError('已取消 Map-Reduce 处理', 'ABORTED');
}

export function isAbortError(e: unknown): boolean {
  return e instanceof Error && (e.name === 'AbortError' || (e instanceof MapReduceError && e.code === 'ABORTED'));
}

function defaultSleep(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(abortError());
    const t = setTimeout(() => {
      signal?.removeEventListener('abort', onAbort);
      resolve();
    }, ms);
    const onAbort = () => {
      clearTimeout(t);
      reject(abortError());
    };
    signal?.addEventListener('abort', onAbort, { once: true });
  });
}

/** Run `worker` over `items` with at most `limit` in flight; stops scheduling once `signal` aborts. */
export async function runPool<T>(items: T[], limit: number, worker: (item: T, index: number) => Promise<void>, signal?: AbortSignal): Promise<void> {
  let next = 0;
  const lanes = Math.max(1, Math.min(Math.floor(limit) || 1, items.length));
  const lane = async () => {
    while (next < items.length) {
      if (signal?.aborted) return;
      const i = next++;
      await worker(items[i], i);
    }
  };
  // Wait for every lane to settle (no late progress after we report), then surface the first error.
  const results = await Promise.allSettled(Array.from({ length: lanes }, lane));
  const failed = results.find((r): r is PromiseRejectedResult => r.status === 'rejected');
  if (failed) throw failed.reason;
}

function segmentLabel(i: number, total: number, heading?: string): string {
  return `【分段 ${i + 1}/${total}${heading ? ` · ${heading}` : ''}】`;
}

/** Text sent for one map request. */
export function buildMapMessage(template: MapReduceTemplate, chunk: TextChunk, total: number): string {
  return `${segmentLabel(chunk.index, total, chunk.heading)}\n这是一篇长文档的第 ${chunk.index + 1} 段（共 ${total} 段），只处理本段内容。\n\n【分段内容】\n${chunk.text}\n\n【指令】\n${template.mapPrompt}`;
}

/** Text sent for one reduce request. */
export function buildReduceMessage(instruction: string, parts: string[], final: boolean): string {
  const body = parts.join('\n\n');
  return `${final ? '以下是对整篇文档逐段处理后的结果（按原文顺序）。' : '以下是文档中若干连续分段的处理结果（按原文顺序）。'}\n\n${body}\n\n【指令】\n${instruction}`;
}

/**
 * Greedily pack consecutive parts into groups of at most `budget` characters. Every group holds at
 * least two parts when possible, so each round strictly reduces the number of parts (termination).
 */
export function groupForReduce(parts: string[], budget: number): string[][] {
  const groups: string[][] = [];
  let cur: string[] = [];
  let size = 0;
  for (const p of parts) {
    if (cur.length >= 2 && size + p.length > budget) {
      groups.push(cur);
      cur = [];
      size = 0;
    }
    cur.push(p);
    size += p.length + 2;
  }
  if (cur.length) {
    // A trailing singleton would not shrink: merge it into the previous group.
    if (cur.length === 1 && groups.length) groups[groups.length - 1].push(cur[0]);
    else groups.push(cur);
  }
  return groups;
}

/** Shorten every part proportionally so their total fits `budget` (last-resort guard). */
export function clipParts(parts: string[], budget: number): string[] {
  if (parts.join('\n\n').length <= budget) return parts;
  // Include separators and truncation markers in the UTF-16 budget. In particular,
  // a fixed minimum per part can exceed the entire budget with many map segments.
  const count = Math.min(parts.length, Math.max(1, Math.floor((budget + 2) / 3)));
  let remaining = Math.max(0, budget - (count - 1) * 2);
  return parts.slice(0, count).map((p, i) => {
    const size = Math.floor(remaining / (count - i));
    const marker = size >= 7 ? '\n…[已截断]' : '';
    let out = p;
    if (p.length > size) {
      out = p.slice(0, size - marker.length).replace(/[\uD800-\uDBFF]$/, '') + marker;
    }
    remaining -= out.length;
    return out;
  });
}

const totalLength = (parts: string[]) => parts.reduce((n, p) => n + p.length + 2, 0);

/** Run the full Map-Reduce pipeline. Throws `MapReduceError` (code `ABORTED` when cancelled). */
export async function runMapReduce(opts: MapReduceOptions): Promise<MapReduceResult> {
  const complete: CompleteFn = typeof opts.provider === 'function' ? opts.provider : (req) => (opts.provider as Pick<AIProvider, 'complete'>).complete(req);
  const { template, signal } = opts;
  const budget = Math.max(MIN_CONTEXT_BUDGET, Math.floor(opts.budget ?? DEFAULT_CONTEXT_BUDGET));
  const reduceBudget = Math.max(MIN_CONTEXT_BUDGET, Math.floor(opts.reduceBudget ?? budget));
  const concurrency = Math.max(1, Math.floor(opts.concurrency ?? DEFAULT_CONCURRENCY));
  const retries = Math.max(0, Math.floor(opts.retries ?? 1));
  const retryDelay = Math.max(0, opts.retryDelayMs ?? 800);
  const maxRounds = Math.max(1, Math.floor(opts.maxReduceRounds ?? DEFAULT_MAX_REDUCE_ROUNDS));
  const maxFailed = opts.maxFailedSegments ?? Infinity;
  const sleep = opts.sleep ?? defaultSleep;
  const systemPrompt = opts.systemPrompt ?? MAP_REDUCE_SYSTEM_PROMPT;

  if (signal?.aborted) throw abortError();
  if (!opts.text.trim()) throw new MapReduceError('文档为空，无法处理', 'EMPTY_INPUT');

  const chunks = chunkText(opts.text, budget);
  const segments: SegmentState[] = chunks.map((c) => ({ index: c.index, heading: c.heading, chars: c.chars, status: 'pending', attempts: 0 }));
  const progress: MapReduceProgress = {
    phase: 'map',
    total: chunks.length,
    completed: 0,
    succeeded: 0,
    failed: 0,
    segments,
    reduceRound: 0,
    reduceGroups: 0,
    reduceCompleted: 0,
  };
  const emit = () => opts.onProgress?.({ ...progress, segments: segments.map((s) => ({ ...s })) });
  let requests = 0;

  /** One model call with retries; never retries once aborted. */
  const call = async (content: string, onRetry?: (attempt: number) => void): Promise<string> => {
    let attempt = 0;
    for (;;) {
      if (signal?.aborted) throw abortError();
      attempt++;
      requests++;
      try {
        const out = await complete({ messages: [{ role: 'user', content }], systemPrompt, signal });
        if (signal?.aborted) throw abortError();
        if (!out.trim()) throw new Error('模型返回了空结果');
        return out.trim();
      } catch (e) {
        if (signal?.aborted || isAbortError(e)) throw abortError();
        if (attempt > retries) throw e;
        onRetry?.(attempt);
        await sleep(retryDelay * attempt, signal);
      }
    }
  };

  emit();

  // ---- map ----
  let tooManyFailures = false;
  await runPool(
    chunks,
    concurrency,
    async (chunk) => {
      if (tooManyFailures) return;
      const seg = segments[chunk.index];
      seg.status = 'running';
      seg.attempts = 1;
      emit();
      try {
        seg.output = await call(buildMapMessage(template, chunk, chunks.length), (attempt) => {
          seg.status = 'retrying';
          seg.attempts = attempt + 1;
          seg.error = undefined;
          emit();
        });
        seg.status = 'done';
        seg.error = undefined;
        progress.succeeded++;
      } catch (e) {
        if (isAbortError(e)) {
          seg.status = 'pending';
          throw e;
        }
        seg.status = 'error';
        seg.error = (e as Error).message || String(e);
        progress.failed++;
        if (progress.failed > maxFailed) tooManyFailures = true;
      }
      progress.completed++;
      emit();
    },
    signal,
  ).catch((e) => {
    if (isAbortError(e)) throw abortError();
    throw e;
  });
  if (signal?.aborted) throw abortError();

  const failedSegments = segments.filter((s) => s.status === 'error').map((s) => s.index);
  if (tooManyFailures) throw new MapReduceError(`失败分段过多（${failedSegments.length} 段），已停止处理`, 'TOO_MANY_FAILURES');
  const ok = segments.filter((s) => s.status === 'done');
  if (!ok.length) {
    const reason = segments.find((s) => s.error)?.error;
    throw new MapReduceError(`所有分段均处理失败${reason ? `：${reason}` : ''}`, 'ALL_SEGMENTS_FAILED');
  }

  const finish = (output: string, reduceRounds: number, clipped: boolean): MapReduceResult => {
    progress.phase = 'done';
    emit();
    return { output, template, segments: segments.map((s) => ({ ...s })), reduceRounds, clipped, failedSegments, requests };
  };

  // A single segment needs no reduce step.
  if (chunks.length === 1) return finish(ok[0].output!, 0, false);

  // ---- reduce ----
  let parts = ok.map((s) => `${segmentLabel(s.index, chunks.length, s.heading)}\n${s.output}`);
  if (failedSegments.length) parts.push(`【说明】第 ${failedSegments.map((i) => i + 1).join('、')} 段处理失败，其内容未纳入以上结果。`);
  progress.phase = 'reduce';
  let round = 0;
  let clipped = false;

  try {
    while (parts.length > 1 && totalLength(parts) > reduceBudget) {
      if (round + 1 >= maxRounds) {
        // Round cap reached: clip instead of recursing further (guards against runaway loops).
        parts = clipParts(parts, reduceBudget);
        clipped = true;
        break;
      }
      round++;
      const groups = groupForReduce(parts, reduceBudget);
      progress.reduceRound = round;
      progress.reduceGroups = groups.length;
      progress.reduceCompleted = 0;
      emit();
      const merged: string[] = new Array(groups.length);
      const instruction = template.combinePrompt ?? DEFAULT_COMBINE_PROMPT;
      await runPool(
        groups,
        concurrency,
        async (g, gi) => {
          const bounded = clipParts(g, reduceBudget);
          if (bounded !== g) clipped = true;
          merged[gi] = await call(buildReduceMessage(instruction, bounded, false));
          progress.reduceCompleted++;
          emit();
        },
        signal,
      );
      if (signal?.aborted) throw abortError();
      parts = merged.map((m, gi) => `【合并结果 ${gi + 1}/${merged.length}】\n${m}`);
    }
    if (parts.length === 1 && totalLength(parts) > reduceBudget) {
      parts = clipParts(parts, reduceBudget);
      clipped = true;
    }

    round++;
    progress.reduceRound = round;
    progress.reduceGroups = 1;
    progress.reduceCompleted = 0;
    emit();
    const output = await call(buildReduceMessage(template.reducePrompt, parts, true));
    progress.reduceCompleted = 1;
    return finish(output, round, clipped);
  } catch (e) {
    if (isAbortError(e) || signal?.aborted) throw abortError();
    if (e instanceof MapReduceError) throw e;
    throw new MapReduceError(`汇总阶段失败：${(e as Error).message}`, 'REDUCE_FAILED');
  }
}

/** Markdown appended to the chat as the assistant answer for a finished run. */
export function formatMapReduceAnswer(result: MapReduceResult): string {
  const notes: string[] = [];
  if (result.failedSegments.length) notes.push(`第 ${result.failedSegments.map((i) => i + 1).join('、')} 段处理失败，未纳入汇总。`);
  if (result.clipped) notes.push('中间结果超出归约预算，部分内容被截断。');
  return notes.length ? `${result.output}\n\n> ${notes.join(' ')}` : result.output;
}

/**
 * Record a finished run in the chat: a user turn describing the job and an assistant turn holding
 * the final answer, so the regular message actions (copy / insert / replace / comment) apply to it.
 */
export function appendMapReduceToChat(
  store: ConversationStore,
  result: MapReduceResult,
  meta: { connectorId?: string; connectorName?: string; model?: string; totalChars?: number; conversationId?: string | null } = {},
): { conversationId: string; turn: ChatTurn } {
  const conv = meta.conversationId === null ? store.create() : meta.conversationId ? store.get(meta.conversationId) : store.ensureActive();
  if (!conv) throw new Error('原会话已删除，汇总结果保留在长文汇总面板中');
  const n = result.segments.length;
  const chars = meta.totalChars ? `，共 ${meta.totalChars.toLocaleString('en-US')} 字` : '';
  store.appendMessage(conv.id, {
    role: 'user',
    content: `长文档 Map-Reduce · ${result.template.label}（${n} 段${chars}）`,
    prompt: result.template.reducePrompt,
  });
  const turn = store.appendMessage(conv.id, {
    role: 'assistant',
    content: formatMapReduceAnswer(result),
    status: 'done',
    connectorId: meta.connectorId,
    connectorName: meta.connectorName,
    model: meta.model,
    suggestedApply: 'insertAfter',
  });
  return { conversationId: conv.id, turn };
}
