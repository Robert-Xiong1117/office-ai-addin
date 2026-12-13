/**
 * Tiny, dependency-free Markdown parser producing a plain AST.
 *
 * Safety model: the AST only contains text and a fixed set of node types; the UI renders it
 * with React elements (never `innerHTML`), so raw HTML in model output is displayed as text.
 * Link URLs are sanitised by `sanitizeUrl` (http/https/mailto only). `renderMarkdownToHtml`
 * additionally offers an escaped HTML string form (used for clipboard/tests).
 *
 * It is tolerant of incomplete input so it can re-render on every streamed delta
 * (e.g. an unterminated code fence renders as an open code block).
 */

export type Inline =
  | { type: 'text'; text: string }
  | { type: 'strong'; children: Inline[] }
  | { type: 'em'; children: Inline[] }
  | { type: 'del'; children: Inline[] }
  | { type: 'code'; text: string }
  | { type: 'link'; href: string; children: Inline[] }
  | { type: 'br' };

export type Align = 'left' | 'center' | 'right' | null;

export type Block =
  | { type: 'heading'; level: 1 | 2 | 3 | 4 | 5 | 6; children: Inline[] }
  | { type: 'paragraph'; children: Inline[] }
  | { type: 'code'; lang: string; text: string; closed: boolean }
  | { type: 'list'; ordered: boolean; start: number; items: Block[][] }
  | { type: 'blockquote'; children: Block[] }
  | { type: 'table'; align: Align[]; header: Inline[][]; rows: Inline[][][] }
  | { type: 'hr' };

const SAFE_PROTOCOLS = new Set(['http:', 'https:', 'mailto:']);

/** Return the URL if it uses a safe protocol, otherwise undefined. Relative URLs are rejected. */
export function sanitizeUrl(raw: string): string | undefined {
  const url = raw.trim();
  // Strip control characters / whitespace browsers ignore inside schemes ("java\nscript:").
  const compact = url.replace(/[\u0000- \u007f-\u009f]/g, '');
  try {
    const parsed = new URL(compact);
    return SAFE_PROTOCOLS.has(parsed.protocol) ? compact : undefined;
  } catch {
    return undefined;
  }
}

// ---------------------------------------------------------------------------
// Inline
// ---------------------------------------------------------------------------

function pushText(out: Inline[], text: string) {
  if (!text) return;
  const last = out[out.length - 1];
  if (last && last.type === 'text') last.text += text;
  else out.push({ type: 'text', text });
}

/** Find a closing delimiter that is not immediately preceded by whitespace. */
function findClose(src: string, delim: string, from: number): number {
  let i = src.indexOf(delim, from);
  while (i !== -1) {
    if (i > from && !/\s/.test(src[i - 1])) return i;
    i = src.indexOf(delim, i + 1);
  }
  return -1;
}

export function parseInline(src: string): Inline[] {
  const out: Inline[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i];
    const rest = src.slice(i);

    // Backslash escape of punctuation.
    if (ch === '\\' && i + 1 < src.length && /[\\`*_{}[\]()#+\-.!|~>]/.test(src[i + 1])) {
      pushText(out, src[i + 1]);
      i += 2;
      continue;
    }

    // Hard line break (explicit newline inside a paragraph).
    if (ch === '\n') {
      out.push({ type: 'br' });
      i += 1;
      continue;
    }

    // Code span: `code` or ``code``.
    if (ch === '`') {
      const ticks = rest.match(/^`+/)![0];
      const end = src.indexOf(ticks, i + ticks.length);
      if (end !== -1) {
        out.push({ type: 'code', text: src.slice(i + ticks.length, end).replace(/^ (.*) $/, '$1') });
        i = end + ticks.length;
        continue;
      }
      pushText(out, ticks);
      i += ticks.length;
      continue;
    }

    // Strong / em / strikethrough.
    const delim = rest.startsWith('**') ? '**' : rest.startsWith('__') ? '__' : rest.startsWith('~~') ? '~~' : ch === '*' || ch === '_' ? ch : '';
    if (delim && i + delim.length < src.length && !/\s/.test(src[i + delim.length])) {
      // `_` inside words (snake_case) is not emphasis.
      const intraword = delim[0] === '_' && i > 0 && /\w/.test(src[i - 1]);
      const close = intraword ? -1 : findClose(src, delim, i + delim.length);
      if (close !== -1 && !(delim[0] === '_' && /\w/.test(src[close + delim.length] ?? ''))) {
        const inner = parseInline(src.slice(i + delim.length, close));
        out.push(delim === '~~' ? { type: 'del', children: inner } : delim.length === 2 ? { type: 'strong', children: inner } : { type: 'em', children: inner });
        i = close + delim.length;
        continue;
      }
    }

    // Link: [text](url "title")
    if (ch === '[') {
      const m = rest.match(/^\[([^\]\n]*)\]\(\s*<?([^)\s>]*)>?(?:\s+"[^"]*")?\s*\)/);
      if (m) {
        const href = sanitizeUrl(m[2]);
        const children = parseInline(m[1]);
        if (href) out.push({ type: 'link', href, children });
        else for (const c of children) c.type === 'text' ? pushText(out, c.text) : out.push(c);
        i += m[0].length;
        continue;
      }
    }

    // Bare autolink.
    if (ch === 'h' && /^https?:\/\//.test(rest) && (i === 0 || /[\s(（]/.test(src[i - 1]))) {
      const m = rest.match(/^https?:\/\/[^\s<>()（）]+/);
      if (m) {
        const url = m[0].replace(/[.,;:!?。，；：！？]+$/, '');
        const href = sanitizeUrl(url);
        if (href) {
          out.push({ type: 'link', href, children: [{ type: 'text', text: url }] });
          i += url.length;
          continue;
        }
      }
    }

    pushText(out, ch);
    i += 1;
  }
  return out;
}

// ---------------------------------------------------------------------------
// Blocks
// ---------------------------------------------------------------------------

const FENCE = /^ {0,3}(`{3,}|~{3,})\s*([\w+#.-]*)[^\n]*$/;
const HEADING = /^ {0,3}(#{1,6})(?:\s+(.*?))?\s*#*\s*$/;
const HR = /^ {0,3}([-*_])(?:\s*\1){2,}\s*$/;
const QUOTE = /^ {0,3}> ?(.*)$/;
const LIST_ITEM = /^( {0,3})([-*+]|\d{1,9}[.)])\s+(.*)$/;
const TABLE_SEP = /^\s*\|?\s*:?-{1,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$/;

function splitRow(line: string): string[] {
  let s = line.trim();
  if (s.startsWith('|')) s = s.slice(1);
  if (s.endsWith('|') && !s.endsWith('\\|')) s = s.slice(0, -1);
  const cells: string[] = [];
  let cur = '';
  for (let i = 0; i < s.length; i++) {
    if (s[i] === '\\' && s[i + 1] === '|') {
      cur += '|';
      i++;
    } else if (s[i] === '|') {
      cells.push(cur.trim());
      cur = '';
    } else cur += s[i];
  }
  cells.push(cur.trim());
  return cells;
}

function isBlockStart(line: string): boolean {
  return FENCE.test(line) || HEADING.test(line) || HR.test(line) || QUOTE.test(line) || LIST_ITEM.test(line);
}

export function parseMarkdown(src: string): Block[] {
  const lines = src.replace(/\r\n?/g, '\n').split('\n');
  return parseBlocks(lines);
}

function parseBlocks(lines: string[], depth = 0): Block[] {
  // Model output is untrusted: deeply nested quotes/lists must not exhaust the stack.
  if (depth >= 64) return [{ type: 'paragraph', children: [{ type: 'text', text: lines.join('\n') }] }];
  const blocks: Block[] = [];
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (!line.trim()) {
      i++;
      continue;
    }

    // Fenced code block.
    const fence = line.match(FENCE);
    if (fence) {
      const marker = fence[1];
      const indent = line.match(/^ */)![0].length;
      const body: string[] = [];
      let j = i + 1;
      let closed = false;
      for (; j < lines.length; j++) {
        const l = lines[j];
        if (l.trim().startsWith(marker[0].repeat(marker.length)) && /^[`~]+\s*$/.test(l.trim())) {
          closed = true;
          break;
        }
        body.push(indent ? l.replace(new RegExp(`^ {0,${indent}}`), '') : l);
      }
      blocks.push({ type: 'code', lang: fence[2] || '', text: body.join('\n'), closed });
      i = closed ? j + 1 : j;
      continue;
    }

    const heading = line.match(HEADING);
    if (heading) {
      blocks.push({ type: 'heading', level: heading[1].length as 1, children: parseInline(heading[2] ?? '') });
      i++;
      continue;
    }

    if (HR.test(line)) {
      blocks.push({ type: 'hr' });
      i++;
      continue;
    }

    if (QUOTE.test(line)) {
      const inner: string[] = [];
      while (i < lines.length && lines[i].trim() && (QUOTE.test(lines[i]) || !isBlockStart(lines[i]))) {
        const m = lines[i].match(QUOTE);
        inner.push(m ? m[1] : lines[i]);
        i++;
      }
      blocks.push({ type: 'blockquote', children: parseBlocks(inner, depth + 1) });
      continue;
    }

    const li = line.match(LIST_ITEM);
    if (li) {
      const ordered = /\d/.test(li[2]);
      const baseIndent = li[1].length;
      const items: string[][] = [];
      let current: string[] | null = null;
      while (i < lines.length) {
        const l = lines[i];
        const m = l.match(LIST_ITEM);
        if (m && m[1].length <= baseIndent + 1 && /\d/.test(m[2]) === ordered) {
          current = [m[3]];
          items.push(current);
          i++;
          continue;
        }
        if (!l.trim()) {
          // A blank line ends the list unless the next line is indented continuation / another item.
          const next = lines[i + 1];
          const nm = next?.match(LIST_ITEM);
          if (next !== undefined && ((nm && nm[1].length <= baseIndent + 1 && /\d/.test(nm[2]) === ordered) || /^\s{2,}\S/.test(next))) {
            current?.push('');
            i++;
            continue;
          }
          break;
        }
        const indented = /^\s{2,}/.test(l);
        if (current && (indented || !isBlockStart(l))) {
          current.push(indented ? l.replace(/^\s{2,4}/, '') : l);
          i++;
          continue;
        }
        break;
      }
      blocks.push({ type: 'list', ordered, start: ordered ? parseInt(li[2], 10) : 1, items: items.map((it) => parseBlocks(it, depth + 1)) });
      continue;
    }

    // Table: header row followed by a separator row.
    if (line.includes('|') && i + 1 < lines.length && TABLE_SEP.test(lines[i + 1]) && lines[i + 1].includes('-')) {
      const header = splitRow(line);
      const align: Align[] = splitRow(lines[i + 1]).map((c) => {
        const l = c.startsWith(':');
        const r = c.endsWith(':');
        return l && r ? 'center' : r ? 'right' : l ? 'left' : null;
      });
      const rows: Inline[][][] = [];
      i += 2;
      while (i < lines.length && lines[i].trim() && lines[i].includes('|')) {
        const cells = splitRow(lines[i]);
        rows.push(header.map((_, k) => parseInline(cells[k] ?? '')));
        i++;
      }
      blocks.push({ type: 'table', align: header.map((_, k) => align[k] ?? null), header: header.map((h) => parseInline(h)), rows });
      continue;
    }

    // Paragraph: until blank line or another block start.
    const para: string[] = [];
    while (i < lines.length && lines[i].trim() && (para.length === 0 || !isBlockStart(lines[i]))) {
      if (para.length && lines[i].includes('|') && TABLE_SEP.test(lines[i + 1] ?? '') && (lines[i + 1] ?? '').includes('-')) break;
      para.push(lines[i].trim());
      i++;
    }
    blocks.push({ type: 'paragraph', children: parseInline(para.join('\n')) });
  }
  return blocks;
}

// ---------------------------------------------------------------------------
// Serialisers
// ---------------------------------------------------------------------------

export function escapeHtml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function inlineToHtml(nodes: Inline[]): string {
  return nodes
    .map((n) => {
      switch (n.type) {
        case 'text':
          return escapeHtml(n.text);
        case 'strong':
          return `<strong>${inlineToHtml(n.children)}</strong>`;
        case 'em':
          return `<em>${inlineToHtml(n.children)}</em>`;
        case 'del':
          return `<del>${inlineToHtml(n.children)}</del>`;
        case 'code':
          return `<code>${escapeHtml(n.text)}</code>`;
        case 'link':
          return `<a href="${escapeHtml(n.href)}" target="_blank" rel="noopener noreferrer">${inlineToHtml(n.children)}</a>`;
        case 'br':
          return '<br>';
      }
    })
    .join('');
}

function blocksToHtml(blocks: Block[]): string {
  return blocks
    .map((b) => {
      switch (b.type) {
        case 'heading':
          return `<h${b.level}>${inlineToHtml(b.children)}</h${b.level}>`;
        case 'paragraph':
          return `<p>${inlineToHtml(b.children)}</p>`;
        case 'code':
          return `<pre><code${b.lang ? ` class="language-${escapeHtml(b.lang)}"` : ''}>${escapeHtml(b.text)}</code></pre>`;
        case 'list': {
          const tag = b.ordered ? 'ol' : 'ul';
          const start = b.ordered && b.start !== 1 ? ` start="${b.start}"` : '';
          return `<${tag}${start}>${b.items.map((it) => `<li>${blocksToHtml(it)}</li>`).join('')}</${tag}>`;
        }
        case 'blockquote':
          return `<blockquote>${blocksToHtml(b.children)}</blockquote>`;
        case 'table': {
          const cell = (tag: string, c: Inline[], k: number) =>
            `<${tag}${b.align[k] ? ` style="text-align:${b.align[k]}"` : ''}>${inlineToHtml(c)}</${tag}>`;
          const head = `<thead><tr>${b.header.map((c, k) => cell('th', c, k)).join('')}</tr></thead>`;
          const body = `<tbody>${b.rows.map((r) => `<tr>${r.map((c, k) => cell('td', c, k)).join('')}</tr>`).join('')}</tbody>`;
          return `<table>${head}${body}</table>`;
        }
        case 'hr':
          return '<hr>';
      }
    })
    .join('');
}

/** Escaped HTML rendering of the AST (all text escaped, only whitelisted tags emitted). */
export function renderMarkdownToHtml(src: string): string {
  return blocksToHtml(parseMarkdown(src));
}

function inlineToText(nodes: Inline[]): string {
  return nodes
    .map((n) => {
      switch (n.type) {
        case 'text':
        case 'code':
          return n.text;
        case 'br':
          return '\n';
        case 'link': {
          const label = inlineToText(n.children);
          return label === n.href ? label : `${label} (${n.href})`;
        }
        default:
          return inlineToText(n.children);
      }
    })
    .join('');
}

function blocksToText(blocks: Block[], depth = 0): string[] {
  const out: string[] = [];
  for (const b of blocks) {
    switch (b.type) {
      case 'heading':
      case 'paragraph':
        out.push(inlineToText(b.children));
        break;
      case 'code':
        out.push(b.text);
        break;
      case 'list':
        b.items.forEach((item, k) => {
          const marker = b.ordered ? `${b.start + k}. ` : '• ';
          const [first = '', ...rest] = blocksToText(item, depth + 1);
          out.push(`${'  '.repeat(depth)}${marker}${first.trimStart()}`, ...rest);
        });
        break;
      case 'blockquote':
        out.push(...blocksToText(b.children, depth));
        break;
      case 'table':
        out.push([b.header, ...b.rows].map((r) => r.map((c) => inlineToText(c)).join('\t')).join('\n'));
        break;
      case 'hr':
        break;
    }
  }
  return out;
}

/**
 * Convert Markdown to plain text suitable for writing into a document
 * (markers removed, lists kept as `•` / `1.`, tables as TSV).
 */
export function markdownToPlainText(src: string): string {
  return blocksToText(parseMarkdown(src)).join('\n').replace(/\n{3,}/g, '\n\n').trim();
}
