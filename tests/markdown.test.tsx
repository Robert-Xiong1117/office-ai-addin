import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { markdownToPlainText, parseInline, parseMarkdown, renderMarkdownToHtml, sanitizeUrl } from '../src/core/markdown';
import { Markdown } from '../src/ui/components/Markdown';

afterEach(cleanup);

describe('parseMarkdown', () => {
  it('parses headings, paragraphs, emphasis and inline code', () => {
    const blocks = parseMarkdown('# 标题\n\n这是 **粗体**、*斜体*、~~删除~~ 和 `code`。\n第二行');
    expect(blocks[0]).toMatchObject({ type: 'heading', level: 1, children: [{ type: 'text', text: '标题' }] });
    expect(blocks[1].type).toBe('paragraph');
    const inl = (blocks[1] as { children: unknown[] }).children;
    expect(inl).toContainEqual({ type: 'strong', children: [{ type: 'text', text: '粗体' }] });
    expect(inl).toContainEqual({ type: 'em', children: [{ type: 'text', text: '斜体' }] });
    expect(inl).toContainEqual({ type: 'del', children: [{ type: 'text', text: '删除' }] });
    expect(inl).toContainEqual({ type: 'code', text: 'code' });
    expect(inl).toContainEqual({ type: 'br' });
  });

  it('parses ordered/unordered and nested lists', () => {
    const blocks = parseMarkdown('1. 第一\n2. 第二\n   - 子项 A\n   - 子项 B\n3. 第三\n\n- x\n- y');
    expect(blocks).toHaveLength(2);
    const ol = blocks[0] as Extract<(typeof blocks)[number], { type: 'list' }>;
    expect(ol).toMatchObject({ type: 'list', ordered: true, start: 1 });
    expect(ol.items).toHaveLength(3);
    expect(ol.items[1][1]).toMatchObject({ type: 'list', ordered: false });
    expect(blocks[1]).toMatchObject({ type: 'list', ordered: false });
  });

  it('parses blockquotes, fenced code (also unterminated while streaming), hr and tables', () => {
    const blocks = parseMarkdown('> 引用 **重点**\n> 第二行\n\n```ts\nconst a = 1 < 2;\n```\n\n---\n\n| 名称 | 数量 |\n|:---|---:|\n| 苹果 | 3 |\n| 香蕉 \\| 黄 | 5 |\n\n```py\nprint(1)');
    expect(blocks.map((b) => b.type)).toEqual(['blockquote', 'code', 'hr', 'table', 'code']);
    expect(blocks[1]).toEqual({ type: 'code', lang: 'ts', text: 'const a = 1 < 2;', closed: true });
    expect(blocks[4]).toMatchObject({ lang: 'py', text: 'print(1)', closed: false });
    const table = blocks[3] as Extract<(typeof blocks)[number], { type: 'table' }>;
    expect(table.align).toEqual(['left', 'right']);
    expect(table.rows).toHaveLength(2);
    expect(table.rows[1][0]).toEqual([{ type: 'text', text: '香蕉 | 黄' }]);
  });

  it('does not treat snake_case or lone markers as emphasis', () => {
    expect(parseInline('use my_var_name here')).toEqual([{ type: 'text', text: 'use my_var_name here' }]);
    expect(parseInline('2 * 3 = 6')).toEqual([{ type: 'text', text: '2 * 3 = 6' }]);
    expect(parseInline('\\*literal\\*')).toEqual([{ type: 'text', text: '*literal*' }]);
  });
});

describe('XSS safety', () => {
  it('sanitizeUrl only allows http/https/mailto', () => {
    expect(sanitizeUrl('https://example.com/a?b=1')).toBe('https://example.com/a?b=1');
    expect(sanitizeUrl('mailto:a@b.c')).toBe('mailto:a@b.c');
    expect(sanitizeUrl('javascript:alert(1)')).toBeUndefined();
    expect(sanitizeUrl(' JaVaScRiPt:alert(1)')).toBeUndefined();
    expect(sanitizeUrl('java\nscript:alert(1)')).toBeUndefined();
    expect(sanitizeUrl('data:text/html,<script>alert(1)</script>')).toBeUndefined();
    expect(sanitizeUrl('vbscript:x')).toBeUndefined();
    expect(sanitizeUrl('/relative')).toBeUndefined();
  });

  it('escapes raw HTML and drops unsafe links in the HTML serialiser', () => {
    const html = renderMarkdownToHtml('<script>alert(1)</script>\n\n<img src=x onerror=alert(1)> [点我](javascript:alert(1)) [ok](https://a.com/"onmouseover="x)\n\n```html\n<b>x</b>\n```');
    expect(html).not.toContain('<script');
    expect(html).not.toContain('<img');
    expect(html).not.toMatch(/href="javascript/i);
    expect(html).toContain('&lt;script&gt;alert(1)&lt;/script&gt;');
    expect(html).toContain('&lt;b&gt;x&lt;/b&gt;');
    expect(html).not.toMatch(/"onmouseover=/);
  });

  it('renders model HTML as literal text with React (no injected elements or handlers)', () => {
    const evil = [
      '<script>window.__pwned = true</script>',
      '<img src=x onerror="window.__pwned=true">',
      '<a href="javascript:alert(1)">x</a>',
      '[link](javascript:alert(1)) [safe](https://example.com)',
      '| a | b |\n|---|---|\n| <iframe src="https://evil"></iframe> | <svg onload=alert(1)> |',
      '> <style>body{display:none}</style>',
      '`<b>code</b>`',
    ].join('\n\n');
    const { container } = render(<Markdown source={evil} />);
    for (const tag of ['script', 'img', 'iframe', 'svg', 'style', 'b']) {
      expect(container.querySelector(tag)).toBeNull();
    }
    const links = [...container.querySelectorAll('a')];
    expect(links.map((a) => a.getAttribute('href'))).toEqual(['https://example.com']);
    expect(links[0].getAttribute('rel')).toBe('noopener noreferrer');
    expect(links[0].getAttribute('target')).toBe('_blank');
    for (const el of container.querySelectorAll('*')) {
      for (const attr of el.getAttributeNames()) expect(attr.startsWith('on')).toBe(false);
    }
    expect(container.textContent).toContain('<script>window.__pwned = true</script>');
    expect((window as unknown as { __pwned?: boolean }).__pwned).toBeUndefined();
  });

  it('renders structure and a copy button on code blocks', async () => {
    const writeText = vi.fn().mockResolvedValue(undefined);
    Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true });
    const { container } = render(<Markdown source={'## 小节\n\n- **一**\n- 二\n\n```js\nconsole.log(1)\n```\n\n| h |\n|---|\n| c |'} />);
    expect(container.querySelector('h4')?.textContent).toBe('小节');
    expect(container.querySelectorAll('ul > li')).toHaveLength(2);
    expect(container.querySelector('li strong')?.textContent).toBe('一');
    expect(container.querySelector('table td')?.textContent).toBe('c');
    fireEvent.click(screen.getByRole('button', { name: '复制代码' }));
    expect(writeText).toHaveBeenCalledWith('console.log(1)');
    expect(await screen.findByText('已复制')).toBeTruthy();
  });
});

describe('markdownToPlainText', () => {
  it('strips markers for writing into documents', () => {
    const md = '## 要点\n\n1. **第一**点\n2. 第二点\n\n- [链接](https://a.com)\n\n> 引用\n\n| a | b |\n|---|---|\n| 1 | 2 |';
    expect(markdownToPlainText(md)).toBe('要点\n1. 第一点\n2. 第二点\n• 链接 (https://a.com)\n引用\na\tb\n1\t2');
  });
});
