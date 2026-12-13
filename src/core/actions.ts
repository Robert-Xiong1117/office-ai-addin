import type { ApplyMode } from '../office/types';

/** Which document text an action needs. `auto` = selection if any, else whole document. */
export type ContextScope = 'selection' | 'document' | 'auto' | 'none';

export interface ActionParams {
  /** Free-form user instruction (custom edit / chat). */
  input?: string;
  /** Target language for translation. */
  targetLanguage?: string;
}

export interface DocumentAction {
  id: string;
  label: string;
  description: string;
  scope: ContextScope;
  /** How the result is applied by default (user can still choose another mode). */
  defaultApply: ApplyMode;
  /** The action needs a typed instruction from the user. */
  requiresInput?: boolean;
  /** The action refuses to run without some selected text. */
  requiresSelection?: boolean;
  /** Include surrounding text (before/after selection) to help the model stay coherent. */
  includeSurroundings?: boolean;
  buildInstruction(params: ActionParams): string;
}

export const OUTPUT_RULES =
  '只输出最终结果文本本身，不要添加解释、前言、引号或 Markdown 代码块；保持原文的语言（除非要求翻译）与段落结构。';

export const BUILTIN_ACTIONS: DocumentAction[] = [
  {
    id: 'polish',
    label: '润色',
    description: '改进措辞、流畅度与语法，保持原意',
    scope: 'selection',
    defaultApply: 'replace',
    requiresSelection: true,
    includeSurroundings: true,
    buildInstruction: () => `请润色【选中文本】，使其更清晰、流畅、专业，修正语法与用词问题，保持原意和语气。${OUTPUT_RULES}`,
  },
  {
    id: 'summarize',
    label: '总结',
    description: '提炼选区或全文要点',
    scope: 'auto',
    defaultApply: 'insertAfter',
    buildInstruction: () => '请用简洁的要点总结以下内容的核心信息（3–6 条），使用与原文相同的语言。只输出总结本身。',
  },
  {
    id: 'translate',
    label: '翻译',
    description: '翻译为目标语言',
    scope: 'selection',
    defaultApply: 'replace',
    requiresSelection: true,
    buildInstruction: ({ targetLanguage }) =>
      `请将【选中文本】翻译为${targetLanguage || '英文'}，忠实准确、表达自然，保留段落结构与专有名词。只输出译文，不要添加解释。`,
  },
  {
    id: 'continue',
    label: '续写',
    description: '根据上下文继续写作',
    scope: 'auto',
    defaultApply: 'insertAfter',
    includeSurroundings: true,
    buildInstruction: () => `请根据上下文自然地续写下一段（约 100–200 字），风格与原文一致，不要重复已有内容。${OUTPUT_RULES}`,
  },
  {
    id: 'review',
    label: '审阅',
    description: '给出修改意见，适合作为批注',
    scope: 'selection',
    defaultApply: 'comment',
    requiresSelection: true,
    buildInstruction: () => '请以审阅者身份对【选中文本】提出简洁、可执行的修改建议（不超过 5 条），用于作为文档批注。只输出建议本身。',
  },
  {
    id: 'custom',
    label: '自定义',
    description: '按你的指令编辑选区',
    scope: 'auto',
    defaultApply: 'replace',
    requiresInput: true,
    includeSurroundings: true,
    buildInstruction: ({ input }) => `请按以下要求处理文本：${input ?? ''}\n${OUTPUT_RULES}`,
  },
];

export class ActionRegistry {
  private actions = new Map<string, DocumentAction>();

  constructor(initial: DocumentAction[] = BUILTIN_ACTIONS) {
    for (const a of initial) this.register(a);
  }

  register(action: DocumentAction): this {
    this.actions.set(action.id, action);
    return this;
  }

  unregister(id: string): void {
    this.actions.delete(id);
  }

  get(id: string): DocumentAction | undefined {
    return this.actions.get(id);
  }

  list(): DocumentAction[] {
    return [...this.actions.values()];
  }
}
