import type { ApplyMode, WriteOptions } from '../office/types';
import { describeStreamError } from '../providers/connectivity';
import { newProviderId } from '../providers/configStore';
import type { AIProvider, ChatMessage, ProviderConfig, TokenUsage } from '../providers/types';
import type { ActionParams } from './actions';
import { AssistantError, type DocumentAssistant } from './assistant';
import type { ChatTurn, ContextAttachment, ConversationStore } from './conversations';
import { chunkText, DEFAULT_CONTEXT_BUDGET, describeRange, estimateTokens, exceedsBudget, selectRange, type RangeChoice, type TextChunk } from './chunking';
import { markdownToPlainText } from './markdown';
import { cleanModelOutput, DEFAULT_SYSTEM_PROMPT, renderContext, type DocumentContext } from './prompt';

export interface ResolvedConnector {
  provider: AIProvider;
  config: ProviderConfig;
}

export interface ChatControllerOptions {
  store: ConversationStore;
  /** Document access, quick actions and write-back. */
  assistant: DocumentAssistant;
  /** Returns the connector to use for the next generation (read lazily so switching applies immediately). */
  resolveConnector: () => ResolvedConnector | undefined;
  systemPrompt?: string;
  /** Prior messages sent with each request. */
  maxHistoryMessages?: number;
  /** Attachments of older turns are shortened to this many characters to save tokens. */
  historyAttachmentChars?: number;
  /** Max characters captured for a full-document attachment. */
  maxDocumentChars?: number;
  /** Hard cap when reading a long document for chunked attachment (default 2,000,000). */
  maxDocumentReadChars?: number;
}

/** A selection / document too long for one request: the user picks a chunk or a head+tail window. */
export interface LongContent {
  kind: 'selection' | 'document';
  text: string;
  chars: number;
  tokens: number;
  budget: number;
  chunks: TextChunk[];
  /** The document read hit `maxDocumentReadChars`. */
  truncated?: boolean;
}

export type PreparedAttachment = { attachment: ContextAttachment } | { long: LongContent };

/** Build the attachment for one part of a long text. */
export function attachmentFromRange(long: LongContent, choice: RangeChoice): ContextAttachment {
  const { text, range } = selectRange(long.text, choice, long.budget);
  return { id: newProviderId(), kind: long.kind, text, chars: text.length, tokens: estimateTokens(text), range, totalChars: long.chars, truncated: long.truncated };
}

/** Describe which part of a long source an attachment covers (sent to the model with the text). */
export function describeAttachmentScope(a: ContextAttachment): string | undefined {
  if (!a.range) return undefined;
  const what = a.kind === 'selection' ? '选区' : '文档';
  const total = a.totalChars ?? a.chars;
  if (a.range.kind === 'chunk') {
    const heading = a.range.heading ? `，起始标题「${a.range.heading}」` : '';
    return `【挂载范围】${what}${describeRange(a.range)}（第 ${a.range.start + 1}–${a.range.end} 字，共 ${total} 字${heading}）。其余内容未提供，请勿臆测。`;
  }
  return `【挂载范围】${what}首尾窗口（开头 ${a.range.headChars} 字 + 结尾 ${a.range.tailChars} 字，中间省略 ${a.range.omittedChars} 字，共 ${total} 字）。省略部分未提供，请勿臆测。`;
}

export const CHAT_SYSTEM_PROMPT =
  '你是嵌入在 Microsoft Office 侧边栏中的办公助手，与用户进行多轮对话。' +
  '当用户提供【选中文本】或【文档全文】时，严格依据其内容回答，不要编造事实；' +
  '可以使用 Markdown（标题、列表、表格、代码块）组织回答，保持简洁。';

/** Convert a resolved document context into attachments stored on the user turn. */
export function contextToAttachments(ctx: DocumentContext): ContextAttachment[] {
  if (ctx.scope === 'selection' && ctx.selection.trim()) {
    return [{ id: newProviderId(), kind: 'selection', text: ctx.selection, before: ctx.before, after: ctx.after, chars: ctx.selection.length }];
  }
  if (ctx.scope === 'document' && ctx.document?.trim()) {
    return [{ id: newProviderId(), kind: 'document', text: ctx.document, chars: ctx.document.length, truncated: /\[truncated\]$/.test(ctx.document) }];
  }
  return [];
}

function shorten(text: string | undefined, max: number): string | undefined {
  if (text === undefined || text.length <= max) return text;
  return `${text.slice(0, max)}\n…[truncated]`;
}

/** Render a user turn (attachments + instruction) into the text sent to the model. */
export function renderUserTurn(turn: ChatTurn, maxAttachmentChars = Infinity): string {
  const blocks = (turn.attachments ?? []).map((a) => {
    const scope = describeAttachmentScope(a);
    const block = renderContext(
      a.kind === 'selection'
        ? {
            scope: 'selection',
            selection: shorten(a.text, maxAttachmentChars) ?? '',
            before: shorten(a.before, Math.floor(maxAttachmentChars / 4)),
            after: shorten(a.after, Math.floor(maxAttachmentChars / 4)),
          }
        : { scope: 'document', selection: '', document: shorten(a.text, maxAttachmentChars) },
    );
    return scope ? `${scope}\n${block}` : block;
  });
  const instruction = turn.prompt ?? turn.content;
  if (!blocks.length) return instruction;
  return `${blocks.join('\n\n')}\n\n【指令】\n${instruction || '请阅读以上内容。'}`;
}

/**
 * Build the provider message list from a conversation: failed/empty assistant turns are skipped,
 * the history is windowed, and older attachments are shortened.
 */
export function buildChatMessages(turns: ChatTurn[], opts: { maxHistoryMessages?: number; historyAttachmentChars?: number } = {}): ChatMessage[] {
  const usable = turns.filter((t) => t.role === 'user' || ((t.status === 'done' || t.status === 'aborted') && t.content.trim()));
  let lastUser = -1;
  usable.forEach((t, i) => t.role === 'user' && (lastUser = i));
  const messages: ChatMessage[] = usable.map((t, i) =>
    t.role === 'user'
      ? { role: 'user', content: renderUserTurn(t, i === lastUser ? Infinity : (opts.historyAttachmentChars ?? 2000)) }
      : { role: 'assistant', content: t.content },
  );
  let windowed = messages.slice(-(opts.maxHistoryMessages ?? 20));
  // Conversations must start with a user turn.
  while (windowed.length && windowed[0].role !== 'user') windowed = windowed.slice(1);
  return windowed;
}

/** Text to write into the document for an assistant turn. */
export function textForApply(turn: Pick<ChatTurn, 'content' | 'actionId'>, host?: string): string {
  // Quick-action prompts ask for plain output; free chat answers are Markdown.
  return turn.actionId || host === 'excel' || host === 'powerpoint' ? cleanModelOutput(turn.content) : markdownToPlainText(cleanModelOutput(turn.content));
}

export type BusyListener = (busy: boolean) => void;

/**
 * Drives multi-turn chat on top of a ConversationStore: sending, quick actions as turns,
 * streaming into the store, stop / regenerate, and writing answers back to the document.
 */
export class ChatController {
  private current: { ctrl: AbortController; conversationId: string; messageId?: string } | null = null;
  private busyListeners = new Set<BusyListener>();

  constructor(private readonly opts: ChatControllerOptions) {}

  get store(): ConversationStore {
    return this.opts.store;
  }

  get assistant(): DocumentAssistant {
    return this.opts.assistant;
  }

  isBusy(): boolean {
    return this.current !== null;
  }

  onBusyChange(l: BusyListener): () => void {
    this.busyListeners.add(l);
    return () => this.busyListeners.delete(l);
  }

  private setCurrent(c: ChatController['current']) {
    this.current = c;
    for (const l of this.busyListeners) l(c !== null);
  }

  /** Snapshot the current selection or the whole document as an attachment. */
  async captureAttachment(kind: 'selection' | 'document'): Promise<ContextAttachment> {
    const doc = this.opts.assistant.document;
    if (kind === 'selection') {
      const text = await doc.getSelectedText();
      if (!text.trim()) throw new AssistantError('当前没有选中文本');
      return { id: newProviderId(), kind, text, chars: text.length };
    }
    if (!doc.capabilities.readDocument) throw new AssistantError('当前宿主不支持读取全文');
    const text = await doc.getDocumentText({ maxChars: this.opts.maxDocumentChars ?? 20000 });
    if (!text.trim()) throw new AssistantError('文档为空');
    return { id: newProviderId(), kind, text, chars: text.length, truncated: /\[truncated\]$/.test(text) };
  }

  /**
   * Read the selection or the whole document for attaching. Texts within `budget` come back as a
   * ready attachment; longer ones as `LongContent` so the UI can let the user pick a chunk or a
   * head+tail window (see `attachmentFromRange`).
   */
  async prepareAttachment(kind: 'selection' | 'document', budget = DEFAULT_CONTEXT_BUDGET): Promise<PreparedAttachment> {
    const doc = this.opts.assistant.document;
    let text: string;
    let truncated = false;
    if (kind === 'selection') {
      text = await doc.getSelectedText();
      if (!text.trim()) throw new AssistantError('当前没有选中文本');
    } else {
      if (!doc.capabilities.readDocument) throw new AssistantError('当前宿主不支持读取全文');
      text = await doc.getDocumentText({ maxChars: this.opts.maxDocumentReadChars ?? 2_000_000 });
      if (!text.trim()) throw new AssistantError('文档为空');
      truncated = /\[truncated\]$/.test(text);
    }
    if (!exceedsBudget(text, budget)) {
      return { attachment: { id: newProviderId(), kind, text, chars: text.length, tokens: estimateTokens(text), truncated: truncated || undefined } };
    }
    return { long: { kind, text, chars: text.length, tokens: estimateTokens(text), budget, chunks: chunkText(text, budget), truncated: truncated || undefined } };
  }

  private requireConnector(): ResolvedConnector {
    const c = this.opts.resolveConnector();
    if (!c) throw new AssistantError('请先在「连接器」中添加并启用一个模型连接器');
    return c;
  }

  private requireIdle() {
    if (this.current) throw new AssistantError('正在生成中，请先停止当前回答');
  }

  /** Send a free-form message (optionally with document attachments). */
  async send(text: string, attachments: ContextAttachment[] = []): Promise<ChatTurn | undefined> {
    this.requireIdle();
    if (!text.trim() && !attachments.length) throw new AssistantError('请输入内容');
    const connector = this.requireConnector();
    const conv = this.store.ensureActive();
    this.store.appendMessage(conv.id, { role: 'user', content: text.trim(), attachments: attachments.length ? attachments : undefined });
    return this.generate(conv.id, connector, {});
  }

  /** Run a quick document action (polish, summarize ...) as a chat turn. */
  async runAction(actionId: string, params: ActionParams = {}): Promise<ChatTurn | undefined> {
    this.requireIdle();
    const action = this.assistant.actions.get(actionId);
    if (!action) throw new AssistantError(`未知动作：${actionId}`);
    if (action.requiresInput && !params.input?.trim()) throw new AssistantError('请输入指令');
    const connector = this.requireConnector();
    const ctx = await this.assistant.collectContext(action.scope, action.includeSurroundings);
    if (action.requiresSelection && !ctx.selection.trim()) throw new AssistantError('请先在文档中选中文本');

    const label =
      action.id === 'translate' ? `${action.label} → ${params.targetLanguage || '英文'}` : action.requiresInput ? (params.input ?? '').trim() : action.label;
    const conv = this.store.ensureActive();
    const attachments = contextToAttachments(ctx);
    this.store.appendMessage(conv.id, {
      role: 'user',
      content: label,
      prompt: action.buildInstruction(params),
      actionId: action.id,
      attachments: attachments.length ? attachments : undefined,
    });
    return this.generate(conv.id, connector, { actionId: action.id, suggestedApply: action.defaultApply });
  }

  /** Re-run the turn that produced `assistantMessageId` (retry after error, or regenerate). */
  async regenerate(conversationId: string, assistantMessageId: string): Promise<ChatTurn | undefined> {
    this.requireIdle();
    const conv = this.store.get(conversationId);
    const idx = conv?.messages.findIndex((m) => m.id === assistantMessageId) ?? -1;
    if (!conv || idx < 0) throw new AssistantError('找不到要重新生成的消息');
    const prevUser = [...conv.messages.slice(0, idx)].reverse().find((m) => m.role === 'user');
    if (!prevUser) throw new AssistantError('找不到对应的提问');
    const connector = this.requireConnector();
    const old = conv.messages[idx];
    this.store.truncateFrom(conversationId, assistantMessageId);
    return this.generate(conversationId, connector, { actionId: old.actionId ?? prevUser.actionId, suggestedApply: old.suggestedApply });
  }

  /** Abort the running generation (partial text is kept, marked as stopped). */
  stop(): void {
    this.current?.ctrl.abort();
  }

  /** Write an assistant answer back into the document. */
  async apply(turn: Pick<ChatTurn, 'content' | 'actionId'>, mode: ApplyMode, opts: WriteOptions = {}): Promise<void> {
    const host = this.assistant.document.host;
    await this.assistant.apply(textForApply(turn, host), mode, opts);
  }

  private async generate(
    conversationId: string,
    { provider, config }: ResolvedConnector,
    meta: { actionId?: string; suggestedApply?: ApplyMode },
  ): Promise<ChatTurn | undefined> {
    const conv = this.store.get(conversationId)!;
    const messages = buildChatMessages(conv.messages, {
      maxHistoryMessages: this.opts.maxHistoryMessages,
      historyAttachmentChars: this.opts.historyAttachmentChars,
    });
    const base = meta.actionId ? DEFAULT_SYSTEM_PROMPT : (this.opts.systemPrompt ?? CHAT_SYSTEM_PROMPT);
    // Session / global parameters: the custom system prompt is appended (built-in rules stay),
    // temperature / max tokens override the connector defaults for this request only.
    const params = this.store.getEffectiveSettings(conversationId);
    const systemPrompt = [base, config.systemPrompt, params.systemPrompt].filter((s) => s?.trim()).join('\n\n');

    const ctrl = new AbortController();
    this.setCurrent({ ctrl, conversationId });
    const turn = this.store.appendMessage(conversationId, {
      role: 'assistant',
      content: '',
      status: 'streaming',
      connectorId: config.id,
      connectorName: config.name,
      model: config.model,
      actionId: meta.actionId,
      suggestedApply: meta.suggestedApply ?? 'insertAfter',
    });
    this.current!.messageId = turn.id;

    let text = '';
    let usage: TokenUsage | undefined;
    const finish = (patch: Partial<ChatTurn>) => {
      this.store.updateMessage(conversationId, turn.id, { content: text, usage, ...patch });
      this.setCurrent(null);
      return this.store.get(conversationId)?.messages.find((m) => m.id === turn.id);
    };
    try {
      for await (const chunk of provider.stream({
        messages,
        systemPrompt,
        ...(params.temperature !== undefined ? { temperature: params.temperature } : {}),
        ...(params.maxTokens !== undefined ? { maxTokens: params.maxTokens } : {}),
        signal: ctrl.signal,
      })) {
        if (chunk.type === 'text') {
          text += chunk.text;
          this.store.updateMessage(conversationId, turn.id, { content: text }, { persist: false });
        } else if (chunk.type === 'error') {
          return finish({ status: 'error', error: describeStreamError(chunk.error, config) });
        } else if (chunk.type === 'done') {
          usage = chunk.usage;
        }
      }
    } catch (e) {
      if (ctrl.signal.aborted) return finish({ status: 'aborted' });
      return finish({ status: 'error', error: describeStreamError((e as Error).message, config) });
    }
    return finish({ status: ctrl.signal.aborted ? 'aborted' : 'done' });
  }
}
