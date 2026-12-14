/**
 * Export a conversation as clean Markdown (title, times, model ids, every user / AI turn and
 * attachment metadata). Attachment text is never exported — only its kind/size/range — and
 * anything that looks like an API key (or matches a configured key) is redacted.
 */
import type { ContextAttachment, Conversation, ChatTurn } from './conversations';

export const REDACTED = '«已脱敏»';

/** Patterns for common provider secrets. Applied to every exported string. */
const SECRET_PATTERNS: RegExp[] = [
  /\bsk-ant-[A-Za-z0-9_-]{10,}/g, // Anthropic
  /\bsk-(?:proj-|or-v1-|live-)?[A-Za-z0-9_-]{16,}/g, // OpenAI / OpenRouter / DeepSeek / DashScope style
  /\bAIza[0-9A-Za-z_-]{20,}/g, // Google
  /\b(?:ghp|gho|ghs|github_pat)_[A-Za-z0-9_]{20,}/g,
  /\bxox[abpr]-[A-Za-z0-9-]{10,}/g,
  /\b(Bearer)\s+[A-Za-z0-9._~+/=-]{16,}/gi,
  /\b((?:x-)?api[-_]?key|access[-_]?token|secret|authorization)(["']?\s*[:=]\s*["']?)([^\s"',;]{8,})/gi,
];

/** Replace secrets: exact known keys first (longest first), then generic patterns. */
export function redactSecrets(text: string, secrets: readonly (string | undefined)[] = []): string {
  let out = text;
  const known = [...new Set(secrets.map((s) => s?.trim()).filter((s): s is string => !!s && s.length >= 6))].sort((a, b) => b.length - a.length);
  for (const k of known) out = out.split(k).join(REDACTED);
  for (const re of SECRET_PATTERNS) {
    out = out.replace(re, (m, a?: string, b?: string, c?: string) => {
      if (c !== undefined && typeof a === 'string' && typeof b === 'string') return `${a}${b}${REDACTED}`;
      if (typeof a === 'string' && /^bearer$/i.test(a)) return `${a} ${REDACTED}`;
      return m.includes(REDACTED) ? m : REDACTED;
    });
  }
  return out;
}

/** Header names whose values are credentials (shared by diagnostics redaction and Markdown export). */
const SECRET_HEADER = /authorization|key|token|secret|cookie/i;

/**
 * Every configured credential for the given connectors: API keys plus credential-like
 * `extraHeaders` values. Longest first so overlapping secrets redact fully.
 */
export function collectProviderSecrets(providers: readonly { apiKey?: string; extraHeaders?: Record<string, string> }[]): string[] {
  return providers
    .flatMap((p) => [p.apiKey ?? '', ...Object.entries(p.extraHeaders ?? {}).filter(([name]) => SECRET_HEADER.test(name)).map(([, value]) => value)])
    .filter(Boolean)
    .sort((a, b) => b.length - a.length);
}

const pad = (n: number) => String(n).padStart(2, '0');

/** Local `YYYY-MM-DD HH:mm` (stable, locale independent). */
export function formatDateTime(t: number): string {
  const d = new Date(t);
  if (Number.isNaN(d.getTime())) return '—';
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

const KIND_LABEL: Record<ContextAttachment['kind'], string> = { selection: '选区', document: '全文' };

export function describeAttachment(a: ContextAttachment): string {
  const parts = [`${KIND_LABEL[a.kind] ?? a.kind}`, `${a.chars} 字`];
  if (a.tokens) parts.push(`≈${a.tokens} tokens`);
  if (a.range?.kind === 'chunk') parts.push(`第 ${a.range.index + 1}/${a.range.total} 段${a.range.heading ? `「${a.range.heading}」` : ''}`);
  if (a.range?.kind === 'headTail') parts.push(`首尾窗口（省略 ${a.range.omittedChars} 字）`);
  if (a.totalChars) parts.push(`原文 ${a.totalChars} 字`);
  if (a.truncated) parts.push('已截断');
  return parts.join(' · ');
}

const STATUS_LABEL: Partial<Record<NonNullable<ChatTurn['status']>, string>> = { error: '出错', aborted: '已停止', streaming: '生成中' };

/** Model label "连接器 · 模型" for an assistant turn. */
export function modelLabel(t: Pick<ChatTurn, 'connectorName' | 'model'>): string | undefined {
  const label = [t.connectorName, t.model].filter((s) => s?.trim()).join(' · ');
  return label || undefined;
}

/** Escape characters that would turn a single-line value into Markdown structure. */
const inline = (s: string) => s.replace(/[\r\n]+/g, ' ').replace(/([\\`*_[\]<>|])/g, '\\$1').trim();

export interface ExportOptions {
  /** Known API keys (from the connector store) to redact verbatim. Never written to the output. */
  secrets?: readonly (string | undefined)[];
  /** Export time (tests). */
  now?: number;
  /** Office host the conversation was exported from. */
  host?: string;
}

export function conversationToMarkdown(conv: Conversation, opts: ExportOptions = {}): string {
  const clean = (s: string) => redactSecrets(s, opts.secrets);
  const models = [...new Set(conv.messages.filter((m) => m.role === 'assistant').map(modelLabel).filter((s): s is string => !!s))];
  const lines: string[] = [`# ${inline(clean(conv.title || '未命名会话'))}`, ''];
  lines.push(`- 创建时间：${formatDateTime(conv.createdAt)}`);
  lines.push(`- 更新时间：${formatDateTime(conv.updatedAt)}`);
  lines.push(`- 导出时间：${formatDateTime(opts.now ?? Date.now())}`);
  if (opts.host) lines.push(`- 宿主：${inline(opts.host)}`);
  lines.push(`- 模型：${models.length ? models.map((m) => inline(clean(m))).join('，') : '—'}`);
  lines.push(`- 消息数：${conv.messages.length}`);
  lines.push('', '---');

  let n = 0;
  for (const m of conv.messages) {
    lines.push('');
    if (m.role === 'user') {
      n++;
      lines.push(`## 🧑 用户 · 第 ${n} 轮 · ${formatDateTime(m.createdAt)}`, '');
      lines.push(clean(m.content.trim()) || '_（仅附件）_');
      if (m.prompt && m.prompt.trim() && m.prompt !== m.content) {
        lines.push('', '<details><summary>实际发送的指令</summary>', '', clean(m.prompt.trim()), '', '</details>');
      }
      if (m.attachments?.length) {
        lines.push('', '**附件**：');
        for (const a of m.attachments) lines.push(`- ${describeAttachment(a)}`);
      }
    } else {
      const label = modelLabel(m);
      lines.push(`## 🤖 AI${label ? `（${inline(clean(label))}）` : ''} · ${formatDateTime(m.createdAt)}`, '');
      lines.push(clean(m.content.trim()) || '_（无内容）_');
      const meta: string[] = [];
      const status = m.status ? STATUS_LABEL[m.status] : undefined;
      if (status) meta.push(`状态：${status}`);
      if (m.error) meta.push(`错误：${inline(clean(m.error))}`);
      if (m.usage && (m.usage.inputTokens || m.usage.outputTokens)) meta.push(`tokens：输入 ${m.usage.inputTokens ?? 0} / 输出 ${m.usage.outputTokens ?? 0}`);
      if (meta.length) lines.push('', `> ${meta.join(' · ')}`);
    }
  }
  lines.push('', '---', '', '_由 AI 文档助手导出。附件仅含元信息，不含原文；不包含任何 API Key。_', '');
  return lines.join('\n');
}

/** File name like `会议纪要-20261214-0930.md` (unsafe characters removed). */
export function exportFileName(conv: Pick<Conversation, 'title'>, now: number = Date.now()): string {
  const d = new Date(now);
  const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}`;
  const base =
    (conv.title || '')
      // eslint-disable-next-line no-control-regex
      .replace(/[\u0000-\u001f\\/:*?"<>|#%{}^~[\]`]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/^\.+/, '')
      .slice(0, 50)
      .trim() || 'conversation';
  return `${base}-${stamp}.md`;
}

/** Trigger a browser download. Returns false when the WebView cannot create downloads. */
export function downloadMarkdown(markdown: string, fileName: string, doc: Document | null = typeof document !== 'undefined' ? document : null): boolean {
  try {
    if (!doc || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function' || typeof Blob === 'undefined') return false;
    const url = URL.createObjectURL(new Blob([markdown], { type: 'text/markdown;charset=utf-8' }));
    const a = doc.createElement('a');
    a.href = url;
    a.download = fileName;
    a.rel = 'noopener';
    a.style.display = 'none';
    doc.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 0);
    return true;
  } catch {
    return false;
  }
}

/** Copy to the clipboard. Returns false when clipboard access is denied / unavailable. */
export async function copyMarkdown(markdown: string, clipboard: Pick<Clipboard, 'writeText'> | undefined = typeof navigator !== 'undefined' ? navigator.clipboard : undefined): Promise<boolean> {
  try {
    if (!clipboard?.writeText) return false;
    await clipboard.writeText(markdown);
    return true;
  } catch {
    return false;
  }
}
