import { TrackChangesUnsupportedError, type ApplyMode, type OfficeDocumentAdapter, type WriteOptions } from '../office/types';
import type { AIProvider, ChatMessage, TokenUsage } from '../providers/types';
import { ActionRegistry, actionsForHost, type ActionParams, type ContextScope } from './actions';
import { buildMessages, cleanModelOutput, DEFAULT_SYSTEM_PROMPT, type DocumentContext } from './prompt';

export interface AssistantOptions {
  /** Max characters per context section (selection surroundings / document). */
  maxContextChars?: number;
  /** Max prior chat messages kept in conversation history. */
  maxHistoryMessages?: number;
  systemPrompt?: string;
}

export interface GenerateCallbacks {
  /** Called with each delta and the accumulated text so far. */
  onDelta?: (delta: string, accumulated: string) => void;
  signal?: AbortSignal;
}

export type GenerationStatus = 'done' | 'error' | 'aborted';

export interface GenerationResult {
  status: GenerationStatus;
  /** Raw streamed text. */
  text: string;
  /** Cleaned text suitable to write into the document. */
  output: string;
  error?: string;
  usage?: TokenUsage;
  /** Suggested apply mode (from the action), the user may override. */
  suggestedApply: ApplyMode;
  context: DocumentContext;
}

export class AssistantError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'AssistantError';
  }
}

/**
 * Orchestrates "read document → build prompt → stream model output → apply to document".
 * Stateless w.r.t. UI; holds only the chat history.
 */
export class DocumentAssistant {
  readonly actions: ActionRegistry;
  private history: ChatMessage[] = [];
  private readonly opts: Required<AssistantOptions>;

  constructor(
    private readonly adapter: OfficeDocumentAdapter,
    private readonly getProvider: () => AIProvider | undefined,
    options: AssistantOptions = {},
    actions: ActionRegistry = new ActionRegistry(actionsForHost(adapter.host)),
  ) {
    this.actions = actions;
    this.opts = {
      maxContextChars: options.maxContextChars ?? 12000,
      maxHistoryMessages: options.maxHistoryMessages ?? 12,
      systemPrompt: options.systemPrompt ?? DEFAULT_SYSTEM_PROMPT,
    };
  }

  get document(): OfficeDocumentAdapter {
    return this.adapter;
  }

  getHistory(): ChatMessage[] {
    return [...this.history];
  }

  resetConversation(): void {
    this.history = [];
  }

  /** Read the requested part of the document. */
  async collectContext(scope: ContextScope, includeSurroundings = false): Promise<DocumentContext> {
    const max = this.opts.maxContextChars;
    if (scope === 'none') return { scope: 'none', selection: '' };

    if (scope === 'selection' || scope === 'auto') {
      if (includeSurroundings) {
        const ctx = await this.adapter.getSelectionContext({ maxChars: Math.floor(max / 2) });
        if (ctx.selection.trim() || scope === 'selection') return { scope: 'selection', ...ctx };
      } else {
        const selection = await this.adapter.getSelectedText();
        if (selection.trim() || scope === 'selection') return { scope: 'selection', selection };
      }
    }
    if (!this.adapter.capabilities.readDocument) return { scope: 'none', selection: '' };
    const document = await this.adapter.getDocumentText({ maxChars: max });
    return { scope: 'document', selection: '', document };
  }

  /** Run a quick action (polish / translate / ...) against the document. */
  async runAction(actionId: string, params: ActionParams = {}, cb: GenerateCallbacks = {}): Promise<GenerationResult> {
    const action = this.actions.get(actionId);
    if (!action) throw new AssistantError(`未知动作：${actionId}`);
    if (action.requiresInput && !params.input?.trim()) throw new AssistantError('请输入指令');

    const context = await this.collectContext(action.scope, action.includeSurroundings);
    if (action.requiresSelection && !context.selection.trim()) {
      throw new AssistantError('请先在文档中选中文本');
    }
    const messages = buildMessages({ instruction: action.buildInstruction(params), context });
    return this.generate(messages, context, action.defaultApply, cb, false);
  }

  /** Free-form chat turn, optionally grounded in document context. Kept in history. */
  async chat(input: string, scope: ContextScope = 'auto', cb: GenerateCallbacks = {}): Promise<GenerationResult> {
    if (!input.trim()) throw new AssistantError('请输入内容');
    const context = await this.collectContext(scope);
    const history = this.history.slice(-this.opts.maxHistoryMessages);
    const messages = buildMessages({ instruction: input, context, history });
    const result = await this.generate(messages, context, 'insertAfter', cb, true);
    if (result.status === 'done') {
      // Store the plain user text (not the full context) to keep history compact.
      this.history.push({ role: 'user', content: input }, { role: 'assistant', content: result.text });
      this.history = this.history.slice(-this.opts.maxHistoryMessages);
    }
    return result;
  }

  /** Write a (previewed) result back into the document. */
  async apply(text: string, mode: ApplyMode, opts: WriteOptions = {}): Promise<void> {
    if (!text.trim()) throw new AssistantError('没有可应用的内容');
    const caps = this.adapter.capabilities;
    // Never silently drop an explicit tracked-changes request (comments are not revisions).
    if (opts.trackChanges && mode !== 'comment' && !caps.trackChanges) throw new TrackChangesUnsupportedError(this.adapter.host);
    const write: WriteOptions = opts.trackChanges ? { trackChanges: true } : {};
    switch (mode) {
      case 'replace':
        if (!caps.replaceSelection) throw new AssistantError('当前宿主不支持替换选区');
        return this.adapter.replaceSelection(text, write);
      case 'insertAfter':
        if (!caps.insertAfterSelection) throw new AssistantError('当前宿主不支持插入');
        return this.adapter.insertAfterSelection(text, write);
      case 'comment':
        if (!caps.addComment) throw new AssistantError('当前宿主不支持批注');
        return this.adapter.addComment(text);
    }
  }

  private async generate(
    messages: ChatMessage[],
    context: DocumentContext,
    suggestedApply: ApplyMode,
    cb: GenerateCallbacks,
    isChat: boolean,
  ): Promise<GenerationResult> {
    const provider = this.getProvider();
    if (!provider) throw new AssistantError('请先在设置中添加并选择一个模型');

    const systemPrompt = [this.opts.systemPrompt, provider.config.systemPrompt].filter((s) => s?.trim()).join('\n\n');
    let text = '';
    let usage: TokenUsage | undefined;
    const base = { suggestedApply, context };
    const finish = (status: GenerationStatus, error?: string): GenerationResult => ({
      ...base,
      status,
      text,
      output: isChat ? text.trim() : cleanModelOutput(text),
      error,
      usage,
    });

    try {
      for await (const chunk of provider.stream({ messages, systemPrompt, signal: cb.signal })) {
        if (chunk.type === 'text') {
          text += chunk.text;
          cb.onDelta?.(chunk.text, text);
        } else if (chunk.type === 'error') {
          return finish('error', chunk.error);
        } else if (chunk.type === 'done') {
          usage = chunk.usage;
        }
      }
    } catch (e) {
      if (cb.signal?.aborted) return finish('aborted');
      return finish('error', (e as Error).message);
    }
    return finish(cb.signal?.aborted ? 'aborted' : 'done');
  }
}
