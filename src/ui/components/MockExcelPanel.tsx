import { useState } from 'react';
import type { MockExcelDocumentAdapter } from '../../office/mockExcel';

export function MockExcelPanel({ adapter }: { adapter: MockExcelDocumentAdapter }) {
  const [text, setText] = useState('项目\t金额\nA\t10\nB\t20');
  const [selection, setSelection] = useState('1,1,3,2');
  const [output, setOutput] = useState('');
  const act = async (fn: () => Promise<unknown>) => {
    try { await fn(); setOutput(await adapter.getDocumentText()); } catch (e) { setOutput((e as Error).message); }
  };
  return <details className="mock-panel">
    <summary>Excel 模拟表格（公式仅保存，不计算）</summary>
    <label>起始行、列、行数、列数（从 1 开始）<input aria-label="模拟 Excel 选区" value={selection} onChange={(e) => setSelection(e.target.value)} /></label>
    <button className="btn sm" onClick={() => void act(async () => {
      const [r, c, rows, cols] = selection.split(',').map(Number);
      adapter.select(r - 1, c - 1, rows, cols);
    })}>设置选区</button>
    <textarea aria-label="模拟 Excel 数据" value={text} onChange={(e) => setText(e.target.value)} />
    <button className="btn sm" onClick={() => void act(() => adapter.replaceSelection(text))}>写入选区</button>
    <button className="btn sm" onClick={() => void act(async () => {})}>刷新表格</button>
    <pre style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>{output}</pre>
  </details>;
}
