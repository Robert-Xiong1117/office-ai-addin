import { useCallback, useEffect, useRef, useState } from 'react';
import { MockDocumentAdapter } from '../../office/mock';
import { countRevisions, RevisionsUnsupportedError, supportsRevisions, type DocumentRevision } from '../../office/revisions';
import type { OfficeDocumentAdapter } from '../../office/types';
import '../tools.css';

export interface RevisionPanelProps {
  adapter: OfficeDocumentAdapter;
}

type Feedback = { kind: 'ok' | 'error' | 'pending'; text: string };

const KIND_LABEL: Record<DocumentRevision['type'], string> = { insertion: '新增', deletion: '删除', other: '格式/其他' };

function formatDate(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleString();
}

/** Lists pending revisions (tracked changes) with per-item and bulk accept / reject. */
export function RevisionPanel({ adapter }: RevisionPanelProps) {
  const supported = supportsRevisions(adapter);
  const [revisions, setRevisions] = useState<DocumentRevision[]>([]);
  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const [feedback, setFeedback] = useState<Feedback | null>(null);
  const alive = useRef(true);
  const refreshId = useRef(0);

  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
      refreshId.current++;
    };
  }, []);

  const refresh = useCallback(async () => {
    const id = ++refreshId.current;
    if (!supportsRevisions(adapter)) return;
    setLoading(true);
    try {
      const list = await adapter.listRevisions();
      if (alive.current && id === refreshId.current) setRevisions(list);
    } catch (e) {
      if (alive.current && id === refreshId.current) setFeedback({ kind: 'error', text: `读取修订失败：${(e as Error).message}` });
    } finally {
      if (alive.current && id === refreshId.current) setLoading(false);
    }
  }, [adapter]);

  useEffect(() => {
    void refresh();
    // The browser mock notifies on every document change; keep the list in step with it.
    if (adapter instanceof MockDocumentAdapter) return adapter.subscribe(() => void refresh());
    return undefined;
  }, [adapter, refresh]);

  const perform = async (label: string, fn: () => Promise<number | void>) => {
    setBusy(true);
    setFeedback({ kind: 'pending', text: `正在${label}…` });
    try {
      const n = await fn();
      if (alive.current) setFeedback({ kind: 'ok', text: typeof n === 'number' ? `✓ 已${label}（${n} 条）` : `✓ 已${label}` });
    } catch (e) {
      if (alive.current) setFeedback({ kind: 'error', text: `${label}失败：${(e as Error).message}` });
    } finally {
      if (alive.current) setBusy(false);
      await refresh();
    }
  };

  if (!supported) {
    const err = new RevisionsUnsupportedError(adapter.host);
    return (
      <section className="tool-panel revisions-panel" aria-label="修订审阅" data-testid="revision-panel">
        <div className="tool-head">
          <strong>修订审阅</strong>
        </div>
        <div className="notice error" role="alert" data-testid="revisions-unsupported">
          {err.message}
        </div>
      </section>
    );
  }

  const counts = countRevisions(revisions);
  const empty = !revisions.length;

  return (
    <section className="tool-panel revisions-panel" aria-label="修订审阅" data-testid="revision-panel">
      <div className="tool-head">
        <strong>修订审阅</strong>
        <span className="muted" data-testid="revision-count">
          {loading && empty ? '读取中…' : `${revisions.length} 条待处理 · 新增 ${counts.insertion} · 删除 ${counts.deletion}${counts.other ? ` · 其他 ${counts.other}` : ''}`}
        </span>
      </div>
      <div className="rev-toolbar">
        <button type="button" className="btn sm" disabled={busy || empty} onClick={() => void perform('全部接受', () => adapter.acceptAllRevisions())}>
          全部接受
        </button>
        <button type="button" className="btn sm danger" disabled={busy || empty} onClick={() => void perform('全部拒绝', () => adapter.rejectAllRevisions())}>
          全部拒绝
        </button>
        <button type="button" className="btn ghost sm" disabled={busy || loading} onClick={() => void refresh()}>
          刷新
        </button>
      </div>

      {feedback && (
        <div className={`notice ${feedback.kind === 'error' ? 'error' : feedback.kind === 'ok' ? 'ok' : ''}`} role={feedback.kind === 'error' ? 'alert' : 'status'}>
          {feedback.text}
        </div>
      )}

      {empty ? (
        !loading && <p className="muted">当前文档没有待处理的修订。开启「修订模式写入」后应用 AI 结果，即可在这里逐条审阅。</p>
      ) : (
        <ol className="rev-list" aria-label="修订列表">
          {revisions.map((r) => (
            <li key={r.id} className={`rev-item ${r.type}`} data-testid="revision-item">
              <div className="rev-meta">
                <span className="rev-kind">{KIND_LABEL[r.type]}</span>
                <span>{r.author}</span>
                {r.date && <span>{formatDate(r.date)}</span>}
              </div>
              <div className="rev-text" title={r.text}>
                {r.type === 'insertion' ? <ins>{r.snippet || '（空白）'}</ins> : r.type === 'deletion' ? <del>{r.snippet || '（空白）'}</del> : <span>{r.snippet || '（格式变更）'}</span>}
              </div>
              <div className="rev-actions">
                <button
                  type="button"
                  className="btn sm"
                  aria-label={`接受修订：${r.snippet}`}
                  disabled={busy}
                  onClick={() => void perform('接受修订', () => adapter.acceptRevision(r.id))}
                >
                  接受
                </button>
                <button
                  type="button"
                  className="btn sm danger"
                  aria-label={`拒绝修订：${r.snippet}`}
                  disabled={busy}
                  onClick={() => void perform('拒绝修订', () => adapter.rejectRevision(r.id))}
                >
                  拒绝
                </button>
              </div>
            </li>
          ))}
        </ol>
      )}
    </section>
  );
}
