/**
 * Prompt template library: built-in office templates plus user templates persisted in a
 * fault-tolerant KeyValueStorage (localStorage by default). Corrupt or partial data is dropped
 * entry-by-entry; quota / disabled storage keeps working in memory and reports `persisted: false`.
 */
import { getDefaultStorage, newProviderId, type KeyValueStorage } from '../providers/configStore';

export type TemplateHost = 'any' | 'word' | 'excel' | 'powerpoint';
export const TEMPLATE_HOSTS: readonly TemplateHost[] = ['any', 'word', 'excel', 'powerpoint'];
export const TEMPLATE_HOST_LABELS: Record<TemplateHost, string> = { any: '通用', word: 'Word', excel: 'Excel', powerpoint: 'PowerPoint' };

export interface PromptTemplate {
  id: string;
  name: string;
  /** Free-form group shown in the picker (润色 / 纪要 / 翻译…). */
  category: string;
  /** Host the template is meant for; `any` shows everywhere. */
  host: TemplateHost;
  /** Optional role / system-style preamble, sent ahead of the instruction. */
  system?: string;
  /** The instruction filled into the chat input. */
  instruction: string;
  builtin?: boolean;
  createdAt: number;
  updatedAt: number;
}

export type PromptTemplateInput = Pick<PromptTemplate, 'name' | 'category' | 'host' | 'instruction'> & { system?: string };

export const PROMPT_TEMPLATES_KEY = 'office-ai-addin.promptTemplates.v1';
export const TEMPLATE_LIMITS = { name: 40, category: 20, system: 2000, instruction: 4000, count: 100 } as const;

export const BUILTIN_TEMPLATES: readonly PromptTemplate[] = Object.freeze(
  [
    {
      id: 'builtin.polish-academic',
      name: '学术/商务润色',
      category: '润色',
      host: 'word',
      system: '你是资深中英文学术与商务写作编辑，熟悉正式书面语、术语一致性与逻辑衔接。',
      instruction: '请润色所附文字：保持原意与专业术语不变，修正语病、冗余与口语化表达，使语气正式、逻辑连贯。只输出润色后的正文，不要解释。',
    },
    {
      id: 'builtin.meeting-minutes',
      name: '会议纪要结构化',
      category: '纪要',
      host: 'any',
      system: '你是专业的会议记录整理助手。',
      instruction:
        '请把所附会议记录整理成结构化纪要，使用 Markdown，包含：\n1. 会议主题与时间\n2. 参会人\n3. 讨论要点（分条）\n4. 决议事项\n5. 待办事项（负责人 / 截止时间，未提及则标注“待定”）\n不要编造原文没有的信息。',
    },
    {
      id: 'builtin.bilingual-translate',
      name: '英汉对照翻译',
      category: '翻译',
      host: 'any',
      instruction: '请逐段翻译所附内容（中文 ↔ 英文自动判断方向），以“原文 / 译文”逐段对照的形式输出，术语前后一致，保留数字、专有名词与格式。',
    },
    {
      id: 'builtin.formula-explain',
      name: '公式解释与排错',
      category: '表格',
      host: 'excel',
      system: '你是 Excel 公式专家，熟悉动态数组、XLOOKUP、LET/LAMBDA 与常见错误值（#N/A、#VALUE!、#REF!、#DIV/0!）。',
      instruction: '请解释所附单元格公式的作用与计算步骤；如存在错误值或潜在问题，说明原因并给出修正后的公式（单独一行，以 = 开头）。',
    },
    {
      id: 'builtin.ppt-speaker-notes',
      name: 'PPT 逐页讲稿',
      category: '演示',
      host: 'powerpoint',
      system: '你是经验丰富的演讲教练。',
      instruction: '请根据所附幻灯片内容，为每一页写一段 60–120 字的口语化讲稿，格式为“第 N 页：……”，包含自然的过渡语，总时长控制在每页约 1 分钟。',
    },
  ].map((t) => Object.freeze({ ...t, host: t.host as TemplateHost, builtin: true, createdAt: 0, updatedAt: 0 })),
);

export type TemplateValidation = { ok: true; value: PromptTemplateInput } | { ok: false; errors: Partial<Record<keyof PromptTemplateInput, string>> };

/** Normalize (trim) and validate user input for a template. */
export function validateTemplateInput(input: Partial<PromptTemplateInput>): TemplateValidation {
  const name = (input.name ?? '').trim();
  const category = (input.category ?? '').trim() || '自定义';
  const host: TemplateHost = TEMPLATE_HOSTS.includes(input.host as TemplateHost) ? (input.host as TemplateHost) : 'any';
  const system = (input.system ?? '').trim();
  const instruction = (input.instruction ?? '').trim();
  const errors: Partial<Record<keyof PromptTemplateInput, string>> = {};
  if (!name) errors.name = '请填写模板名称';
  else if (name.length > TEMPLATE_LIMITS.name) errors.name = `名称最多 ${TEMPLATE_LIMITS.name} 个字符`;
  if (category.length > TEMPLATE_LIMITS.category) errors.category = `分类最多 ${TEMPLATE_LIMITS.category} 个字符`;
  if (input.host !== undefined && !TEMPLATE_HOSTS.includes(input.host)) errors.host = '适用宿主无效';
  if (system.length > TEMPLATE_LIMITS.system) errors.system = `系统模板最多 ${TEMPLATE_LIMITS.system} 个字符`;
  if (!instruction) errors.instruction = '请填写指令模板';
  else if (instruction.length > TEMPLATE_LIMITS.instruction) errors.instruction = `指令最多 ${TEMPLATE_LIMITS.instruction} 个字符`;
  if (Object.keys(errors).length) return { ok: false, errors };
  return { ok: true, value: { name, category, host, instruction, ...(system ? { system } : {}) } };
}

function isStoredTemplate(v: unknown): v is PromptTemplate {
  if (!v || typeof v !== 'object') return false;
  const t = v as Record<string, unknown>;
  return (
    typeof t.id === 'string' &&
    !!t.id &&
    !t.id.startsWith('builtin.') &&
    typeof t.name === 'string' &&
    typeof t.instruction === 'string' &&
    (t.category === undefined || typeof t.category === 'string') &&
    (t.system === undefined || typeof t.system === 'string') &&
    (t.host === undefined || TEMPLATE_HOSTS.includes(t.host as TemplateHost))
  );
}

/** Text placed in the chat input when a template is picked. */
export function templateToInput(t: Pick<PromptTemplate, 'system' | 'instruction'>): string {
  const system = t.system?.trim();
  return system ? `【角色设定】${system}\n\n${t.instruction.trim()}` : t.instruction.trim();
}

// ---------------------------------------------------------------- variables

export type TemplateVariableName = 'selection' | 'host' | 'date' | 'time';
export type TemplateVariables = Partial<Record<TemplateVariableName, string>>;

/** Supported placeholders (shown in the picker). */
export const TEMPLATE_VARIABLES: readonly { name: TemplateVariableName; label: string; missing: string }[] = [
  { name: 'selection', label: '当前选中文本', missing: '【未选中文本】' },
  { name: 'host', label: '宿主（Word / Excel / PowerPoint）', missing: '【未知宿主】' },
  { name: 'date', label: '今天日期 YYYY-MM-DD', missing: '' },
  { name: 'time', label: '当前时间 HH:mm', missing: '' },
];

/** Longest value substituted for one placeholder (a huge selection belongs in an attachment). */
export const TEMPLATE_VARIABLE_MAX_CHARS = 8000;
const PLACEHOLDER = /\{\{\s*([A-Za-z_][\w]*)\s*\}\}/g;

/** Names of the supported placeholders used in a text. */
export function templateVariablesIn(text: string): TemplateVariableName[] {
  const known = new Set<string>(TEMPLATE_VARIABLES.map((v) => v.name));
  return [...new Set([...text.matchAll(PLACEHOLDER)].map((m) => m[1].toLowerCase()).filter((n) => known.has(n)))] as TemplateVariableName[];
}

/** Default values for `{{host}}`, `{{date}}` and `{{time}}` (local time). */
export function defaultTemplateVariables(host?: string, now: Date = new Date()): TemplateVariables {
  const pad = (n: number) => String(n).padStart(2, '0');
  const label = host && host !== 'mock' && host in TEMPLATE_HOST_LABELS ? TEMPLATE_HOST_LABELS[host as TemplateHost] : host === 'mock' ? 'Word' : undefined;
  return {
    ...(label ? { host: label } : {}),
    date: `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`,
    time: `${pad(now.getHours())}:${pad(now.getMinutes())}`,
  };
}

/**
 * Replace `{{selection}}` / `{{host}}` / `{{date}}` / `{{time}}` placeholders (case-insensitive,
 * inner spaces allowed). Plain string substitution in a single pass: values are never re-scanned,
 * evaluated or treated as replacement patterns. Known variables without a value become a clear hint
 * (or nothing, with `missing: 'blank'`); unknown placeholders are left untouched.
 */
export function interpolateTemplate(text: string, vars: TemplateVariables, opts: { missing?: 'hint' | 'blank' } = {}): string {
  const known = new Map(TEMPLATE_VARIABLES.map((v) => [v.name as string, v]));
  return text.replace(PLACEHOLDER, (whole, rawName: string) => {
    const def = known.get(rawName.toLowerCase());
    if (!def) return whole;
    const value = vars[def.name];
    if (value === undefined || !value.trim()) return opts.missing === 'blank' ? '' : def.missing;
    return value.length > TEMPLATE_VARIABLE_MAX_CHARS ? `${value.slice(0, TEMPLATE_VARIABLE_MAX_CHARS)}…[truncated]` : value;
  });
}

/** Does the template apply to the current host? `mock` (browser) shows everything. */
export function templateMatchesHost(t: Pick<PromptTemplate, 'host'>, host?: string): boolean {
  return !host || host === 'mock' || t.host === 'any' || t.host === host;
}

export interface SaveOutcome {
  /** False when the change only lives in memory (quota exceeded / storage disabled). */
  persisted: boolean;
}

export type TemplateListener = (templates: PromptTemplate[]) => void;

export class PromptTemplateStore {
  private custom: PromptTemplate[];
  private listeners = new Set<TemplateListener>();
  private snapshot: PromptTemplate[];
  /** Last storage failure (load or save), for the UI to surface. */
  lastError: string | null = null;

  constructor(
    private readonly storage: KeyValueStorage = getDefaultStorage(),
    private readonly now: () => number = Date.now,
  ) {
    this.custom = this.load();
    this.snapshot = [...BUILTIN_TEMPLATES, ...this.custom];
  }

  private load(): PromptTemplate[] {
    let raw: string | null;
    try {
      raw = this.storage.getItem(PROMPT_TEMPLATES_KEY);
    } catch {
      this.lastError = '无法读取本地模板存储，已使用内置模板';
      return [];
    }
    if (!raw) return [];
    try {
      const parsed: unknown = JSON.parse(raw);
      const list: unknown[] = Array.isArray(parsed) ? parsed : Array.isArray((parsed as { templates?: unknown })?.templates) ? (parsed as { templates: unknown[] }).templates : [];
      const seen = new Set<string>();
      const out: PromptTemplate[] = [];
      for (const item of list) {
        if (!isStoredTemplate(item) || seen.has(item.id)) continue;
        const v = validateTemplateInput(item);
        if (!v.ok) continue;
        seen.add(item.id);
        const createdAt = typeof item.createdAt === 'number' && Number.isFinite(item.createdAt) ? item.createdAt : 0;
        const updatedAt = typeof item.updatedAt === 'number' && Number.isFinite(item.updatedAt) ? item.updatedAt : createdAt;
        out.push({ id: item.id, ...v.value, createdAt, updatedAt });
        if (out.length >= TEMPLATE_LIMITS.count) break;
      }
      return out;
    } catch {
      this.lastError = '本地模板数据已损坏，已忽略';
      return [];
    }
  }

  private persist(): SaveOutcome {
    this.snapshot = [...BUILTIN_TEMPLATES, ...this.custom];
    let persisted = true;
    try {
      this.storage.setItem(PROMPT_TEMPLATES_KEY, JSON.stringify({ version: 1, templates: this.custom }));
      this.lastError = null;
    } catch (e) {
      persisted = false;
      const quota = /quota/i.test(String((e as Error)?.name)) || /quota/i.test(String((e as Error)?.message));
      this.lastError = quota ? '本地存储空间不足：模板仅在本次会话中有效' : '无法写入本地存储：模板仅在本次会话中有效';
    }
    for (const l of this.listeners) l(this.snapshot);
    return { persisted };
  }

  /** All templates (built-ins first). Stable reference until the next change. */
  list(): PromptTemplate[] {
    return this.snapshot;
  }

  listForHost(host?: string): PromptTemplate[] {
    return this.snapshot.filter((t) => templateMatchesHost(t, host));
  }

  customTemplates(): PromptTemplate[] {
    return this.custom;
  }

  get(id: string): PromptTemplate | undefined {
    return this.snapshot.find((t) => t.id === id);
  }

  add(input: Partial<PromptTemplateInput>): { ok: true; template: PromptTemplate; persisted: boolean } | { ok: false; errors: Record<string, string> } {
    const v = validateTemplateInput(input);
    if (!v.ok) return { ok: false, errors: v.errors as Record<string, string> };
    if (this.custom.length >= TEMPLATE_LIMITS.count) return { ok: false, errors: { name: `最多保存 ${TEMPLATE_LIMITS.count} 个自定义模板` } };
    const t = this.now();
    const template: PromptTemplate = { id: `tpl_${newProviderId()}`, ...v.value, createdAt: t, updatedAt: t };
    this.custom = [...this.custom, template];
    return { ok: true, template, ...this.persist() };
  }

  update(id: string, patch: Partial<PromptTemplateInput>): { ok: true; template: PromptTemplate; persisted: boolean } | { ok: false; errors: Record<string, string> } {
    const current = this.custom.find((t) => t.id === id);
    if (!current) return { ok: false, errors: { name: BUILTIN_TEMPLATES.some((t) => t.id === id) ? '内置模板不可编辑' : '模板不存在' } };
    const v = validateTemplateInput({ ...current, ...patch });
    if (!v.ok) return { ok: false, errors: v.errors as Record<string, string> };
    const { system: _old, ...rest } = current;
    const template: PromptTemplate = { ...rest, ...v.value, id, updatedAt: this.now() };
    this.custom = this.custom.map((t) => (t.id === id ? template : t));
    return { ok: true, template, ...this.persist() };
  }

  remove(id: string): { ok: boolean; persisted: boolean } {
    if (!this.custom.some((t) => t.id === id)) return { ok: false, persisted: true };
    this.custom = this.custom.filter((t) => t.id !== id);
    return { ok: true, ...this.persist() };
  }

  subscribe(listener: TemplateListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
}

let shared: PromptTemplateStore | undefined;
/** Lazily created app-wide store (localStorage, falls back to memory). */
export function getPromptTemplateStore(): PromptTemplateStore {
  shared ??= new PromptTemplateStore();
  return shared;
}
