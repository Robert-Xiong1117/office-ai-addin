import { memo, type ReactNode } from 'react';
import { parseMarkdown, type Block, type Inline } from '../../core/markdown';
import { useCopyFeedback } from '../hooks';

/**
 * Renders model Markdown with React elements only (no innerHTML): any HTML in the
 * source is shown as literal text, and links are restricted to http/https/mailto.
 */
export const Markdown = memo(function Markdown({ source }: { source: string }) {
  return <div className="md">{renderBlocks(parseMarkdown(source))}</div>;
});

function CodeBlock({ lang, text }: { lang: string; text: string }) {
  const { copied, copy } = useCopyFeedback();
  return (
    <div className="md-code">
      <div className="md-code-head">
        <span>{lang || 'code'}</span>
        <button type="button" className="btn ghost sm" aria-label="复制代码" onClick={() => void copy(text)}>
          {copied === null ? '复制' : copied ? '已复制' : '复制失败'}
        </button>
      </div>
      <pre>
        <code>{text}</code>
      </pre>
    </div>
  );
}

function renderInline(nodes: Inline[]): ReactNode[] {
  return nodes.map((n, i) => {
    switch (n.type) {
      case 'text':
        return n.text;
      case 'strong':
        return <strong key={i}>{renderInline(n.children)}</strong>;
      case 'em':
        return <em key={i}>{renderInline(n.children)}</em>;
      case 'del':
        return <del key={i}>{renderInline(n.children)}</del>;
      case 'code':
        return <code key={i}>{n.text}</code>;
      case 'link':
        return (
          <a key={i} href={n.href} target="_blank" rel="noopener noreferrer">
            {renderInline(n.children)}
          </a>
        );
      case 'br':
        return <br key={i} />;
    }
  });
}

function renderBlocks(blocks: Block[]): ReactNode[] {
  return blocks.map((b, i) => {
    switch (b.type) {
      case 'heading': {
        const Tag = `h${Math.min(b.level + 2, 6)}` as 'h3';
        return <Tag key={i}>{renderInline(b.children)}</Tag>;
      }
      case 'paragraph':
        return <p key={i}>{renderInline(b.children)}</p>;
      case 'code':
        return <CodeBlock key={i} lang={b.lang} text={b.text} />;
      case 'list': {
        const items = b.items.map((it, k) => <li key={k}>{renderBlocks(it)}</li>);
        return b.ordered ? (
          <ol key={i} start={b.start}>
            {items}
          </ol>
        ) : (
          <ul key={i}>{items}</ul>
        );
      }
      case 'blockquote':
        return <blockquote key={i}>{renderBlocks(b.children)}</blockquote>;
      case 'table':
        return (
          <div key={i} className="md-table">
            <table>
              <thead>
                <tr>
                  {b.header.map((c, k) => (
                    <th key={k} style={b.align[k] ? { textAlign: b.align[k]! } : undefined}>
                      {renderInline(c)}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {b.rows.map((r, ri) => (
                  <tr key={ri}>
                    {r.map((c, k) => (
                      <td key={k} style={b.align[k] ? { textAlign: b.align[k]! } : undefined}>
                        {renderInline(c)}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      case 'hr':
        return <hr key={i} />;
    }
  });
}
