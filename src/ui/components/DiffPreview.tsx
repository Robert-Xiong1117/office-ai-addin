import { useMemo, useState } from 'react';
import { diffText, type DiffGranularity } from '../../core/diff';

/** Where the "before" text of the comparison came from. */
export type DiffSource = 'selection' | 'snapshot' | 'empty';

interface Props {
  /** Current text that would be replaced. */
  original: string;
  source: DiffSource;
  /** Text the AI suggests writing. */
  suggested: string;
  trackChangesSupported: boolean;
  /** Highlight the tracked-changes button (user preference). */
  trackChangesPreferred: boolean;
  pending?: boolean;
  onConfirm: (trackChanges: boolean) => void;
  onCancel: () => void;
}

const GRANULARITY_LABELS: Record<DiffGranularity, string> = { word: '词', char: '字', paragraph: '段落' };

const SOURCE_NOTES: Record<DiffSource, string | null> = {
  selection: null,
  snapshot: '当前文档没有选区，以下对比基于该回合挂载的选区原文快照。替换前请先在文档中重新选中原文，否则内容会插入到光标处。',
  empty: '当前文档没有选区，且该回合没有挂载选区快照：确认后内容将插入到光标处（下方全部显示为新增）。',
};

/**
 * Inline before/after comparison shown before writing an answer back. All text is rendered as
 * React text children (never as HTML), so document or model content cannot inject markup.
 */
export function DiffPreview({ original, source, suggested, trackChangesSupported, trackChangesPreferred, pending, onConfirm, onCancel }: Props) {
  const [granularity, setGranularity] = useState<DiffGranularity>('word');
  const result = useMemo(() => diffText(original, suggested, { granularity }), [original, suggested, granularity]);
  const { stats } = result;
  const unchanged = stats.inserted === 0 && stats.deleted === 0;
  const note = SOURCE_NOTES[source];

  return (
    <section className="diff-preview" aria-label="差异对比预览" data-testid="diff-preview">
      <div className="diff-head">
        <strong>对比差异</strong>
        <span className="diff-stats" data-testid="diff-stats">
          <span className="diff-stat-ins">+{stats.inserted}</span> / <span className="diff-stat-del">-{stats.deleted}</span> 字
        </span>
        <span className="diff-gran" role="group" aria-label="对比粒度">
          {(Object.keys(GRANULARITY_LABELS) as DiffGranularity[]).map((g) => (
            <button key={g} type="button" className={`btn chip xs ${granularity === g ? 'on' : ''}`} aria-pressed={granularity === g} onClick={() => setGranularity(g)}>
              {GRANULARITY_LABELS[g]}
            </button>
          ))}
        </span>
      </div>
      {note && (
        <p className="diff-note" role="note">
          {note}
        </p>
      )}
      {(result.coarsened || result.degraded) && (
        <p className="diff-note muted">
          {result.degraded ? '文本过长或差异过大，已改为整体替换对比。' : `文本较长，已自动改用「${GRANULARITY_LABELS[result.granularity]}」级对比。`}
        </p>
      )}
      <div className="diff-body" data-testid="diff-body">
        {unchanged ? (
          <span className="muted">与原文完全相同，无需替换。</span>
        ) : (
          result.ops.map((op, i) =>
            op.type === 'equal' ? (
              <span key={i}>{op.text}</span>
            ) : op.type === 'delete' ? (
              <del key={i} className="diff-del">
                {op.text}
              </del>
            ) : (
              <ins key={i} className="diff-ins">
                {op.text}
              </ins>
            ),
          )
        )}
      </div>
      <div className="diff-actions">
        <button
          type="button"
          className={`btn sm ${trackChangesPreferred && trackChangesSupported ? 'primary' : ''}`}
          disabled={!trackChangesSupported || pending || unchanged}
          title={trackChangesSupported ? '以修订（Track Changes）方式替换，可在 Word 中逐条接受/拒绝' : '当前宿主不支持修订模式（需要 Word 且 WordApi 1.5）'}
          onClick={() => onConfirm(true)}
        >
          修订模式替换
        </button>
        <button
          type="button"
          className={`btn sm ${trackChangesPreferred && trackChangesSupported ? '' : 'primary'}`}
          disabled={pending || unchanged}
          title="直接替换选区，不记录修订"
          onClick={() => onConfirm(false)}
        >
          直接替换
        </button>
        <button type="button" className="btn ghost sm" onClick={onCancel}>
          取消
        </button>
      </div>
    </section>
  );
}
