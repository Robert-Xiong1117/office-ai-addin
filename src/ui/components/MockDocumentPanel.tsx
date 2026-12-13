import { useEffect, useRef, useState } from 'react';
import type { MockDocumentAdapter, MockDocumentState } from '../../office/mock';

/** Editable stand-in for the Word canvas when running in a plain browser. */
export function MockDocumentPanel({ adapter }: { adapter: MockDocumentAdapter }) {
  const [state, setState] = useState<MockDocumentState>(() => adapter.getState());
  const [open, setOpen] = useState(true);
  const ref = useRef<HTMLTextAreaElement>(null);

  useEffect(() => adapter.subscribe(setState), [adapter]);

  // Reflect programmatic selection/caret changes (after apply) into the textarea.
  useEffect(() => {
    const el = ref.current;
    if (el && (el.selectionStart !== state.selectionStart || el.selectionEnd !== state.selectionEnd)) {
      el.setSelectionRange(state.selectionStart, state.selectionEnd);
    }
  }, [state.selectionStart, state.selectionEnd, state.text]);

  const syncSelection = () => {
    const el = ref.current;
    if (el) adapter.select(el.selectionStart, el.selectionEnd);
  };

  return (
    <section className="panel mock-doc">
      <div className="panel-head">
        <h2>模拟文档</h2>
        <button className="btn ghost sm" onClick={() => setOpen(!open)}>{open ? '收起' : '展开'}</button>
      </div>
      {open && (
        <>
          <textarea
            ref={ref}
            aria-label="模拟文档"
            className="mock-textarea"
            value={state.text}
            onChange={(e) => {
              adapter.setText(e.target.value);
              syncSelection();
            }}
            onSelect={syncSelection}
            onKeyUp={syncSelection}
            onMouseUp={syncSelection}
          />
          <small className="hint">在上方选中文字即可作为选区；生成结果应用后会直接更新此文档。</small>
          {state.revisions.length > 0 && (
            <div className="revisions" data-testid="mock-revisions">
              <div className="revisions-head">
                <strong>修订记录（{state.revisions.length}）</strong>
                <button type="button" className="btn ghost sm" onClick={() => adapter.clearRevisions()}>
                  清除记录
                </button>
              </div>
              <ol aria-label="修订记录">
                {state.revisions.map((r) => (
                  <li key={r.id}>
                    <button type="button" className="revision" title="在文档中选中该修订插入的文本" onClick={() => adapter.selectRevision(r.id)}>
                      <span className="revision-meta muted">
                        {r.type === 'replace' ? '替换' : r.type === 'delete' ? '删除' : '插入'} · {r.author} · {new Date(r.timestamp).toLocaleTimeString()}
                      </span>
                      <span className="revision-body">
                        {r.deleted && <del className="diff-del">{clip(r.deleted)}</del>}
                        {r.inserted && <ins className="diff-ins">{clip(r.inserted)}</ins>}
                      </span>
                    </button>
                  </li>
                ))}
              </ol>
            </div>
          )}
          {state.comments.length > 0 && (
            <ul className="comments" aria-label="批注">
              {state.comments.map((c) => (
                <li key={c.id}>
                  <q>{c.anchor.length > 40 ? `${c.anchor.slice(0, 40)}…` : c.anchor}</q>
                  <p>{c.text}</p>
                </li>
              ))}
            </ul>
          )}
        </>
      )}
    </section>
  );
}

function clip(text: string, max = 80): string {
  return text.length > max ? `${text.slice(0, max)}…` : text;
}
