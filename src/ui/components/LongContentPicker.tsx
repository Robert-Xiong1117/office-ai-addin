import { useMemo } from 'react';
import type { LongContent } from '../../core/chat';
import { chunkText, CONTEXT_BUDGET_OPTIONS, headTailWindow, type RangeChoice } from '../../core/chunking';

interface Props {
  long: LongContent;
  budget: number;
  onBudgetChange: (budget: number) => void;
  onPick: (choice: RangeChoice, budget: number) => void;
  onCancel: () => void;
  /** Offer processing the whole text with Map-Reduce instead of attaching one part. */
  onMapReduce?: () => void;
}

const fmt = (n: number) => n.toLocaleString('en-US');

/** Lets the user attach one structure-aware chunk (or a head+tail window) of an over-budget text. */
export function LongContentPicker({ long, budget, onBudgetChange, onPick, onCancel, onMapReduce }: Props) {
  const chunks = useMemo(() => (budget === long.budget ? long.chunks : chunkText(long.text, budget)), [long, budget]);
  const headTail = useMemo(() => headTailWindow(long.text, budget), [long.text, budget]);
  const what = long.kind === 'selection' ? '选区' : '全文';

  return (
    <section className="long-picker" aria-label={`选择${what}挂载范围`} data-testid="long-picker">
      <div className="long-head">
        <strong>{what}过长</strong>
        <span className="muted">
          共 {fmt(long.chars)} 字 · ≈{fmt(long.tokens)} tokens
          {long.truncated ? '（读取已截断）' : ''}
        </span>
      </div>
      <label className="long-budget">
        单次预算
        <select aria-label="单次上下文预算" className="sm-select" value={budget} onChange={(e) => onBudgetChange(Number(e.target.value))}>
          {CONTEXT_BUDGET_OPTIONS.map((b) => (
            <option key={b} value={b}>
              {fmt(b)} 字
            </option>
          ))}
        </select>
        <span className="muted">超出部分请分段挂载</span>
      </label>
      <ol className="chunk-list">
        {chunks.map((c) => (
          <li key={c.index}>
            <button type="button" className="chunk-btn" onClick={() => onPick({ kind: 'chunk', index: c.index }, budget)} title={c.heading ?? c.text.slice(0, 60)}>
              <span className="chunk-no">
                第 {c.index + 1}/{chunks.length} 段
              </span>
              <span className="chunk-title">{c.heading ?? c.text.trim().slice(0, 24)}</span>
              <span className="chunk-size muted">
                {fmt(c.chars)} 字 · ≈{fmt(c.tokens)}
              </span>
            </button>
          </li>
        ))}
      </ol>
      <div className="long-actions">
        <button type="button" className="btn sm" onClick={() => onPick({ kind: 'headTail' }, budget)} title={`开头 ${fmt(headTail.headChars)} 字 + 结尾 ${fmt(headTail.tailChars)} 字`}>
          首尾摘要窗口
        </button>
        {onMapReduce && (
          <button type="button" className="btn sm" onClick={onMapReduce} title="逐段处理全文并自动汇总（Map-Reduce）">
            Map-Reduce 全文汇总
          </button>
        )}
        <button type="button" className="btn ghost sm" onClick={onCancel}>
          取消
        </button>
      </div>
    </section>
  );
}
