import { getDefaultStorage, newProviderId, type KeyValueStorage } from '../providers/configStore';
import type { TokenUsage } from '../providers/types';
import type { ApplyMode } from '../office/types';
import type { AttachmentRange } from './chunking';

/** A snapshot of document text attached to a user turn. */
export interface ContextAttachment {
  id: string;
  kind: 'selection' | 'document';
  text: string;
  /** Text around the selection (actions such as polish/continue include it). */
  before?: string;
  after?: string;
  /** Length of `text` in characters (shown in the UI). */
  chars: number;
  truncated?: boolean;
  /** Only part of a long text was attached (a chunk or a head/tail window). */
  range?: AttachmentRange;
  /** Length of the whole source text when `range` is set. */
  totalChars?: number;
  /** Rough token estimate of `text`. */
  tokens?: number;
}

export type MessageStatus = 'streaming' | 'done' | 'error' | 'aborted';

export interface ChatTurn {
  id: string;
  role: 'user' | 'assistant';
  /** For users: what they typed (or the action label). For assistants: the (partial) answer. */
  content: string;
  createdAt: number;
  // ---- user turn ----
  attachments?: ContextAttachment[];
  /** Instruction actually sent to the model when it differs from `content` (quick actions). */
  prompt?: string;
  // ---- both ----
  /** Quick action that produced this turn (polish, translate...). */
  actionId?: string;
  // ---- assistant turn ----
  status?: MessageStatus;
  error?: string;
  connectorId?: string;
  connectorName?: string;
  model?: string;
  usage?: TokenUsage;
  /** Suggested write-back mode (from the action). */
  suggestedApply?: ApplyMode;
}

/** Per-conversation (or global default) model parameters; unset fields fall back to the connector. */
export interface ConversationSettings {
  /** Extra system prompt appended after the built-in and connector prompts. */
  systemPrompt?: string;
  /** 0.0–2.0 */
  temperature?: number;
  /** Max output tokens (1–200,000). */
  maxTokens?: number;
}

export const SETTINGS_LIMITS = { systemPrompt: 4000, temperatureMin: 0, temperatureMax: 2, maxTokensMin: 1, maxTokensMax: 200_000 } as const;

/**
 * Keep only well-formed settings (storage and UI input are untrusted): strings are trimmed and
 * capped, temperature is clamped to 0–2 (two decimals), max tokens must be a positive integer.
 * Returns undefined when nothing valid remains.
 */
export function sanitizeSettings(raw: unknown): ConversationSettings | undefined {
  if (!raw || typeof raw !== 'object') return undefined;
  const o = raw as Record<string, unknown>;
  const out: ConversationSettings = {};
  if (typeof o.systemPrompt === 'string' && o.systemPrompt.trim()) out.systemPrompt = o.systemPrompt.trim().slice(0, SETTINGS_LIMITS.systemPrompt);
  const t = typeof o.temperature === 'string' && o.temperature.trim() ? Number(o.temperature) : o.temperature;
  if (typeof t === 'number' && Number.isFinite(t)) out.temperature = Math.round(Math.min(SETTINGS_LIMITS.temperatureMax, Math.max(SETTINGS_LIMITS.temperatureMin, t)) * 100) / 100;
  const m = typeof o.maxTokens === 'string' && o.maxTokens.trim() ? Number(o.maxTokens) : o.maxTokens;
  if (typeof m === 'number' && Number.isInteger(m) && m >= SETTINGS_LIMITS.maxTokensMin && m <= SETTINGS_LIMITS.maxTokensMax) out.maxTokens = m;
  return Object.keys(out).length ? out : undefined;
}

export interface Conversation {
  id: string;
  title: string;
  /** Title was set by the user (do not auto-rename). */
  customTitle?: boolean;
  createdAt: number;
  updatedAt: number;
  messages: ChatTurn[];
  /** Session-level overrides of the global default parameters. */
  settings?: ConversationSettings;
}

export interface ConversationState {
  conversations: Conversation[];
  activeId: string | null;
  /** Global default parameters applied to every conversation without its own value. */
  defaults?: ConversationSettings;
}

export interface ConversationSearchHit {
  conversation: Conversation;
  /** Where the first match was found. */
  field: 'title' | 'message';
  /** Short excerpt around the first message match (empty for title-only hits). */
  snippet: string;
}

function excerpt(text: string, at: number, length: number, radius = 18): string {
  const flat = (s: string) => s.replace(/\s+/g, ' ');
  const start = Math.max(0, at - radius);
  const end = Math.min(text.length, at + length + radius);
  return (start > 0 ? '…' : '') + flat(text.slice(start, end)).trim() + (end < text.length ? '…' : '');
}

/**
 * Local, case-insensitive search over conversation titles and message text. Whitespace-separated
 * terms must all match (anywhere in the title or messages). An empty query returns every conversation.
 */
export function searchConversations(conversations: Conversation[], query: string): ConversationSearchHit[] {
  const terms = query.toLowerCase().split(/\s+/).filter(Boolean).slice(0, 8);
  if (!terms.length) return conversations.map((conversation) => ({ conversation, field: 'title', snippet: '' }));
  const hits: ConversationSearchHit[] = [];
  for (const conversation of conversations) {
    const title = conversation.title.toLowerCase();
    const bodies = conversation.messages.map((m) => m.content);
    const lower = bodies.map((b) => b.toLowerCase());
    if (!terms.every((t) => title.includes(t) || lower.some((b) => b.includes(t)))) continue;
    if (terms.every((t) => title.includes(t))) {
      hits.push({ conversation, field: 'title', snippet: '' });
      continue;
    }
    const term = terms.find((t) => !title.includes(t)) ?? terms[0];
    const i = lower.findIndex((b) => b.includes(term));
    hits.push({ conversation, field: 'message', snippet: i < 0 ? '' : excerpt(bodies[i], lower[i].indexOf(term), term.length) });
  }
  return hits;
}

export const CONVERSATIONS_KEY = 'office-ai-addin.conversations.v1';
export const DEFAULT_TITLE = '新对话';

export interface ConversationStoreOptions {
  /** Keep at most this many conversations (oldest dropped). */
  maxConversations?: number;
  now?: () => number;
}

export type ConversationListener = (state: ConversationState) => void;

const isCount = (v: unknown) => typeof v === 'number' && Number.isInteger(v) && v >= 0;

/** Persisted attachment ranges come from storage: accept only well-formed ones. */
function isValidRange(r: unknown): r is AttachmentRange {
  if (!r || typeof r !== 'object') return false;
  const o = r as Record<string, unknown>;
  if (o.kind === 'chunk') return isCount(o.index) && isCount(o.total) && isCount(o.start) && isCount(o.end) && (o.heading === undefined || typeof o.heading === 'string');
  if (o.kind === 'headTail') return isCount(o.headChars) && isCount(o.tailChars) && isCount(o.omittedChars);
  return false;
}

/** Derive a short title from the first user message. */
export function deriveTitle(text: string, max = 24): string {
  const t = text.replace(/\s+/g, ' ').trim();
  if (!t) return DEFAULT_TITLE;
  return t.length > max ? `${t.slice(0, max)}…` : t;
}

/**
 * Multi-conversation chat history persisted through a `KeyValueStorage` (localStorage by default).
 * Writes during streaming can skip persistence (`{ persist: false }`) and be flushed once at the end.
 */
export class ConversationStore {
  private state: ConversationState;
  private listeners = new Set<ConversationListener>();
  private snapshot: ConversationState;
  private readonly max: number;
  private readonly now: () => number;

  constructor(
    private readonly storage: KeyValueStorage = getDefaultStorage(),
    opts: ConversationStoreOptions = {},
  ) {
    this.max = opts.maxConversations ?? 50;
    this.now = opts.now ?? Date.now;
    this.state = this.load();
    this.snapshot = this.state;
  }

  private load(): ConversationState {
    try {
      const raw = this.storage.getItem(CONVERSATIONS_KEY);
      if (!raw) return { conversations: [], activeId: null };
      const parsed = JSON.parse(raw) as Partial<ConversationState>;
      const conversations = (Array.isArray(parsed.conversations) ? parsed.conversations : [])
        .filter((c): c is Conversation => !!c && typeof c.id === 'string' && Array.isArray(c.messages))
        .map(({ settings, ...c }) => ({
          ...c,
          ...(sanitizeSettings(settings) ? { settings: sanitizeSettings(settings) } : {}),
          title: typeof c.title === 'string' && c.title ? c.title : DEFAULT_TITLE,
          // A turn still "streaming" after a reload was interrupted.
          messages: c.messages
            .filter((m) => m && typeof m.id === 'string' && typeof m.content === 'string' && (m.role === 'user' || m.role === 'assistant')
              && ['prompt', 'actionId', 'error', 'connectorId', 'connectorName', 'model', 'status', 'suggestedApply'].every((k) => m[k as keyof ChatTurn] === undefined || typeof m[k as keyof ChatTurn] === 'string')
              && (m.attachments === undefined || (Array.isArray(m.attachments) && m.attachments.every((a) => a && typeof a.id === 'string' && typeof a.text === 'string' && typeof a.chars === 'number'
                && (a.kind === 'selection' || a.kind === 'document') && (a.before === undefined || typeof a.before === 'string') && (a.after === undefined || typeof a.after === 'string')))))
            .map((m) => (m.status === 'streaming' ? { ...m, status: 'aborted' as const } : m))
            .map((m) => (m.attachments?.some((a) => a.range !== undefined && !isValidRange(a.range))
              ? { ...m, attachments: m.attachments.map(({ range, ...a }) => (isValidRange(range) ? { ...a, range } : a)) }
              : m)),
        }));
      const activeId = conversations.some((c) => c.id === parsed.activeId) ? parsed.activeId! : (conversations[0]?.id ?? null);
      const defaults = sanitizeSettings(parsed.defaults);
      return defaults ? { conversations, activeId, defaults } : { conversations, activeId };
    } catch {
      return { conversations: [], activeId: null };
    }
  }

  private emit(persist: boolean) {
    // New top-level object so React's useSyncExternalStore sees a change.
    this.snapshot = { ...this.state, conversations: [...this.state.conversations] };
    if (persist) this.flush();
    for (const l of this.listeners) l(this.snapshot);
  }

  /** Write the current state to storage, dropping the oldest conversations if the quota is exceeded. */
  flush(): void {
    let conversations = this.state.conversations;
    for (;;) {
      try {
        this.storage.setItem(CONVERSATIONS_KEY, JSON.stringify({ conversations, activeId: this.state.activeId, defaults: this.state.defaults }));
        return;
      } catch {
        if (conversations.length <= 1) return; // give up silently; in-memory state is still intact
        const oldest = [...conversations].sort((a, b) => a.updatedAt - b.updatedAt)[0];
        conversations = conversations.filter((c) => c !== oldest);
      }
    }
  }

  subscribe(listener: ConversationListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /** Immutable snapshot (stable identity between changes). */
  getState(): ConversationState {
    return this.snapshot;
  }

  /** Conversations, most recently updated first. */
  list(): Conversation[] {
    return [...this.state.conversations].sort((a, b) => b.updatedAt - a.updatedAt);
  }

  get(id: string): Conversation | undefined {
    return this.state.conversations.find((c) => c.id === id);
  }

  getActive(): Conversation | undefined {
    return this.state.activeId ? this.get(this.state.activeId) : undefined;
  }

  /** Active conversation, creating one if none exists. */
  ensureActive(): Conversation {
    return this.getActive() ?? this.create();
  }

  create(title = DEFAULT_TITLE): Conversation {
    const t = this.now();
    const conv: Conversation = { id: newProviderId(), title, createdAt: t, updatedAt: t, messages: [] };
    this.state.conversations = [conv, ...this.state.conversations];
    if (this.state.conversations.length > this.max) {
      const keep = this.list().slice(0, this.max);
      this.state.conversations = this.state.conversations.filter((c) => keep.includes(c));
    }
    this.state.activeId = conv.id;
    this.emit(true);
    return conv;
  }

  setActive(id: string): void {
    if (!this.get(id)) throw new Error(`No conversation ${id}`);
    this.state.activeId = id;
    this.emit(true);
  }

  rename(id: string, title: string): void {
    const t = title.trim();
    if (!t) return;
    this.mutate(id, (c) => ({ ...c, title: t, customTitle: true }), { touch: false });
  }

  remove(id: string): void {
    this.state.conversations = this.state.conversations.filter((c) => c.id !== id);
    if (this.state.activeId === id) this.state.activeId = this.list()[0]?.id ?? null;
    this.emit(true);
  }

  /** Replace (or with `undefined`, clear) a conversation's own parameters. Invalid fields are dropped. */
  setConversationSettings(id: string, settings: ConversationSettings | undefined): void {
    const clean = sanitizeSettings(settings);
    this.mutate(id, ({ settings: _old, ...c }) => (clean ? { ...c, settings: clean } : c), { touch: false });
  }

  /** Replace (or clear) the global default parameters. */
  setDefaultSettings(settings: ConversationSettings | undefined): void {
    const clean = sanitizeSettings(settings);
    const { defaults: _old, ...rest } = this.state;
    this.state = clean ? { ...rest, defaults: clean } : rest;
    this.emit(true);
  }

  getDefaultSettings(): ConversationSettings {
    return { ...this.state.defaults };
  }

  /** Parameters for a request: the conversation's own values over the global defaults. */
  getEffectiveSettings(id: string | null | undefined): ConversationSettings {
    const own = id ? this.get(id)?.settings : undefined;
    return { ...this.state.defaults, ...own };
  }

  /** Remove all messages of a conversation (keeps the conversation itself). */
  clearMessages(id: string): void {
    this.mutate(id, (c) => ({ ...c, messages: [], title: c.customTitle ? c.title : DEFAULT_TITLE }));
  }

  appendMessage(conversationId: string, message: Omit<ChatTurn, 'id' | 'createdAt'> & { id?: string }, opts: { persist?: boolean } = {}): ChatTurn {
    const turn: ChatTurn = { ...message, id: message.id ?? newProviderId(), createdAt: this.now() };
    this.mutate(
      conversationId,
      (c) => {
        const title = !c.customTitle && c.title === DEFAULT_TITLE && turn.role === 'user' ? deriveTitle(turn.content) : c.title;
        return { ...c, title, messages: [...c.messages, turn] };
      },
      opts,
    );
    return turn;
  }

  updateMessage(conversationId: string, messageId: string, patch: Partial<ChatTurn>, opts: { persist?: boolean } = {}): void {
    this.mutate(conversationId, (c) => ({ ...c, messages: c.messages.map((m) => (m.id === messageId ? { ...m, ...patch } : m)) }), opts);
  }

  /** Drop a message and everything after it (used by regenerate). */
  truncateFrom(conversationId: string, messageId: string): void {
    this.mutate(conversationId, (c) => {
      const idx = c.messages.findIndex((m) => m.id === messageId);
      return idx < 0 ? c : { ...c, messages: c.messages.slice(0, idx) };
    });
  }

  private mutate(id: string, fn: (c: Conversation) => Conversation, opts: { persist?: boolean; touch?: boolean } = {}) {
    let found = false;
    this.state.conversations = this.state.conversations.map((c) => {
      if (c.id !== id) return c;
      found = true;
      const next = fn(c);
      return opts.touch === false ? next : { ...next, updatedAt: this.now() };
    });
    if (found) this.emit(opts.persist !== false);
  }

  clearAll(): void {
    // History goes; the global default parameters are a preference and survive.
    const defaults = this.state.defaults;
    this.state = defaults ? { conversations: [], activeId: null, defaults } : { conversations: [], activeId: null };
    try { this.storage.removeItem(CONVERSATIONS_KEY); } catch { /* in-memory clear still works */ }
    this.emit(!!defaults);
  }
}
