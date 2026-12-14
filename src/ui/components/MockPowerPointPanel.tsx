import { useEffect, useState } from 'react';
import type { MockPowerPointDocumentAdapter, MockPowerPointState } from '../../office/mockPowerPoint';

/** Browser stand-in for a PowerPoint deck: switch slides, highlight text and try every write path. */
export function MockPowerPointPanel({ adapter }: { adapter: MockPowerPointDocumentAdapter }) {
  const [state, setState] = useState<MockPowerPointState>(() => adapter.getState());
  const [needle, setNeedle] = useState('');
  const [text, setText] = useState('# 新页面标题\n- 要点一\n- 要点二');
  const [notice, setNotice] = useState<{ text: string; ok: boolean } | null>(null);
  const [output, setOutput] = useState('');
  useEffect(() => {
    setState(adapter.getState());
    return adapter.subscribe(setState);
  }, [adapter]);

  const act = async (fn: () => unknown, done: string) => {
    try {
      await fn();
      setNotice({ text: done, ok: true });
    } catch (e) {
      setNotice({ text: (e as Error).message, ok: false });
    }
  };
  const slide = state.slides[state.current];
  const sel = state.selection;

  return (
    <details className="mock-panel mock-ppt">
      <summary>PowerPoint 模拟演示稿（{state.slides.length} 页）</summary>
      <div className="slide-tabs" role="tablist" aria-label="模拟幻灯片">
        {state.slides.map((s, i) => (
          <button key={s.id} type="button" role="tab" aria-selected={i === state.current} title={s.shapes[0]?.text ?? '(空白页)'} onClick={() => adapter.selectSlide(i)}>
            {i + 1}
          </button>
        ))}
      </div>
      <ol className="slide-shapes" aria-label="当前页文本框">
        {slide?.shapes.length ? (
          slide.shapes.map((sh, i) => (
            <li key={sh.id} className={sel?.shape === i ? 'selected' : ''}>
              <button type="button" className="shape-text" title="选中整个文本框" onClick={() => adapter.selectShape(i)}>
                {sel?.shape === i && sel.end > sel.start ? (
                  <>
                    {sh.text.slice(0, sel.start)}
                    <mark>{sh.text.slice(sel.start, sel.end)}</mark>
                    {sh.text.slice(sel.end)}
                  </>
                ) : (
                  sh.text || '(空文本框)'
                )}
              </button>
            </li>
          ))
        ) : (
          <li className="muted">(空白页)</li>
        )}
      </ol>
      <div className="row">
        <input aria-label="模拟选中文字" className="grow" placeholder="输入当前页中的文字以选中" value={needle} onChange={(e) => setNeedle(e.target.value)} />
        <button type="button" className="btn sm" onClick={() => setNotice(adapter.selectText(needle) ? { text: '已选中', ok: true } : { text: '当前页没有找到这段文字', ok: false })}>
          选中
        </button>
      </div>
      <textarea aria-label="模拟 PowerPoint 内容" rows={3} value={text} onChange={(e) => setText(e.target.value)} />
      <div className="row wrap">
        <button type="button" className="btn sm" onClick={() => void act(() => adapter.replaceSelection(text), '已替换选中文本')}>
          替换选区
        </button>
        <button type="button" className="btn sm" onClick={() => void act(async () => {
          if (!text.trim()) throw new Error('追加内容不能为空');
          // Always a plain text box here, even for heading-like text (insertAfterSelection would create slides).
          await adapter.appendTextBox(text);
        }, '已追加文本框')}>
          追加文本框
        </button>
        <button type="button" className="btn sm" onClick={() => void act(() => adapter.createSlides(text), '已新建幻灯片')}>
          新建幻灯片
        </button>
      </div>
      <div className="row wrap" aria-label="读取演示稿">
        <button type="button" className="btn ghost sm" onClick={() => void act(async () => setOutput((await adapter.getSelectedText()) || '(没有选中文本)'), '已读取选区')}>
          读选区
        </button>
        <button type="button" className="btn ghost sm" onClick={() => void act(async () => {
          const s = await adapter.getCurrentSlide();
          setOutput('第 ' + s.page + ' 页 · ' + s.title + '\n' + s.texts.slice(1).join('\n'));
        }, '已读取当前页')}>
          当前页大纲
        </button>
        <button type="button" className="btn ghost sm" onClick={() => void act(async () => setOutput(await adapter.getDocumentText()), '已读取全部幻灯片')}>
          全部概览
        </button>
      </div>
      {output && <pre className="mock-output">{output}</pre>}
      {notice && (
        <small className={notice.ok ? 'muted' : 'error-text'} role="status">
          {notice.text}
        </small>
      )}
    </details>
  );
}
