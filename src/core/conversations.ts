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

export interface Conversation {
  id: string;
  title: string;
  /** Title was set by the user (do not auto-rename). */
  customTitle?: boolean;
  createdAt: number;
  updatedAt: number;
  messages: ChatTurn[];
}

export interface ConversationState {
  conversations: Conversation[];
  activeId: string | null;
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
        .map((c) => ({
          ...c,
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
      return { conversations, activeId };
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
        this.storage.setItem(CONVERSATIONS_KEY, JSON.stringify({ conversations, activeId: this.state.activeId }));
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
    this.state = { conversations: [], activeId: null };
    try { this.storage.removeItem(CONVERSATIONS_KEY); } catch { /* in-memory clear still works */ }
    this.emit(false);
  }
}
