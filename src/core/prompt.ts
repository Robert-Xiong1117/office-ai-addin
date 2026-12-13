import type { ChatMessage } from '../providers/types';

export interface DocumentContext {
  /** Which scope was actually resolved. */
  scope: 'selection' | 'document' | 'none';
  selection: string;
  before?: string;
  after?: string;
  document?: string;
}

export const DEFAULT_SYSTEM_PROMPT =
  '你是嵌入在 Microsoft Office 中的写作与文档编辑助手。你会收到文档内容（选区、上下文或全文）与用户指令。' +
  '严格依据给定文档内容工作，不要编造事实；当被要求编辑文本时，只输出可直接写回文档的结果。';

/** Render document context into a tagged block the model can reliably parse. */
export function renderContext(ctx: DocumentContext): string {
  const parts: string[] = [];
  if (ctx.scope === 'selection') {
    if (ctx.before?.trim()) parts.push(`<context_before>\n${ctx.before.trim()}\n</context_before>`);
    parts.push(`【选中文本】\n<selection>\n${ctx.selection}\n</selection>`);
    if (ctx.after?.trim()) parts.push(`<context_after>\n${ctx.after.trim()}\n</context_after>`);
  } else if (ctx.scope === 'document') {
    parts.push(`【文档全文】\n<document>\n${ctx.document ?? ''}\n</document>`);
  }
  return parts.join('\n\n');
}

export interface BuildMessagesInput {
  instruction: string;
  context: DocumentContext;
  history?: ChatMessage[];
}

/** Assemble the final message list: prior turns + one user turn with context and instruction. */
export function buildMessages({ instruction, context, history = [] }: BuildMessagesInput): ChatMessage[] {
  const ctxBlock = renderContext(context);
  const content = ctxBlock ? `${ctxBlock}\n\n【指令】\n${instruction}` : instruction;
  return [...history, { role: 'user', content }];
}

/** Strip wrappers models often add despite instructions (code fences, surrounding quotes). */
export function cleanModelOutput(text: string): string {
  let t = text.trim();
  const fence = t.match(/^```[\w-]*\n([\s\S]*?)\n?```$/);
  if (fence) t = fence[1].trim();
  if (t.length >= 2 && /^["“「]/.test(t) && /["”」]$/.test(t) && !t.slice(1, -1).match(/["“”「」]/)) {
    t = t.slice(1, -1).trim();
  }
  return t;
}
