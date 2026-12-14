import { useEffect, useRef, useState } from 'react';
import { textForApply, type ResolvedConnector } from '../../core/chat';
import { chunkText, CONTEXT_BUDGET_OPTIONS } from '../../core/chunking';
import type { ConversationStore } from '../../core/conversations';
import {
  appendMapReduceToChat,
  DEFAULT_CONCURRENCY,
  isAbortError,
  MAP_REDUCE_TEMPLATES,
  resolveTemplate,
  runMapReduce,
  type MapReduceProgress,
  type MapReduceResult,
  type MapReduceTemplateId,
  type SegmentState,
} from '../../core/mapReduce';
import type { OfficeDocumentAdapter } from '../../office/types';
import { useContextBudgetPref, useTrackChangesPref } from '../preferences';
import { Markdown } from './Markdown';
import '../tools.css';

export interface MapReducePanelProps {
  document: OfficeDocumentAdapter;
  store: ConversationStore;
  resolveConnector: () => ResolvedConnector | undefined;
  /** Switch to the chat view (the result is also appended there). */
  onOpenChat?: () => void;
  onOpenConnectors?: () => void;
  /** Backoff between retries (tests pass 0). */
  retryDelayMs?: number;
  /** Hard cap when reading the document (default 2,000,000). */
  maxReadChars?: number;
}

const fmt = (n: number) => n.toLocaleString('en-US');
const CONCURRENCY_OPTIONS = [1, 2, 3, 4];
const TEMPLATE_IDS: MapReduceTemplateId[] = ['summary', 'keypoints', 'review', 'custom'];

const STATUS_LABEL: Record<SegmentState['status'], string> = {
  pending: '等待',
  running: '处理中',
  retrying: '重试中',
  done: '完成',
  error: '失败',
};

type Feedback = { kind: 'ok' | 'error' | 'pending' | 'info'; text: string };

/** Cross-chunk Map-Reduce over the whole document: template, progress, partial results, cancel, write-back. */
export function MapReducePanel({ document: doc, store, resolveConnector, onOpenChat, onOpenConnectors, retryDelayMs, maxReadChars = 2_000_000 }: MapReducePanelProps) {
  const [templateId, setTemplateId] = useState<MapReduceTemplateId>('summary');
  const [customMap, setCustomMap] = useState('');
  const [customReduce, setCustomReduce] = useState('');
  const [budget, setBudget] = useContextBudgetPref();
  const [trackPref] = useTrackChangesPref();
  const [concurrency, setConcurrency] = useState(DEFAULT_CONCURRENCY);
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<MapReduceProgress | null>(null);
  const [result, setResult] = useState<MapReduceResult | null>(null);
  const [docInfo, setDocInfo] = useState<{ chars: number; segments: number } | null>(null);
  const [notice, setNotice] = useState<Feedback | null>(null);
  const [writeFeedback, setWriteFeedback] = useState<Feedback | null>(null);
  const ctrlRef = useRef<AbortController | null>(null);
  const resultConversation = useRef<string | null>(null);

  // Abort a running job when the panel goes away.
  useEffect(() => () => ctrlRef.current?.abort(), []);

  const start = async () => {
    if (running) return;
    setNotice(null);
    setWriteFeedback(null);
    setResult(null);
    setProgress(null);
    resultConversation.current = null;
    let template;
    try {
      template = resolveTemplate(templateId, { mapPrompt: customMap, reducePrompt: customReduce });
    } catch (e) {
      setNotice({ kind: 'error', text: (e as Error).message });
      return;
    }
    const connector = resolveConnector();
    if (!connector) {
      setNotice({ kind: 'error', text: '请先在「连接器」中添加并启用一个模型连接器' });
      return;
    }
    if (!doc.capabilities.readDocument) {
      setNotice({ kind: 'error', text: '当前宿主不支持读取全文' });
      return;
    }
    const ctrl = new AbortController();
    const conversationId = store.getActive()?.id ?? null;
    ctrlRef.current = ctrl;
    setRunning(true);
    try {
      const text = await doc.getDocumentText({ maxChars: maxReadChars });
      if (!text.trim()) throw new Error('文档为空');
      setDocInfo({ chars: text.length, segments: chunkText(text, budget).length });
      const res = await runMapReduce({
        text,
        provider: connector.provider,
        template,
        budget,
        concurrency,
        retryDelayMs,
        signal: ctrl.signal,
        onProgress: (p) => {
          if (!ctrl.signal.aborted) setProgress(p);
        },
      });
      setResult(res);
      const saved = appendMapReduceToChat(store, res, {
        conversationId,
        connectorId: connector.config.id,
        connectorName: connector.config.name,
        model: connector.config.model,
        totalChars: text.length,
      });
      resultConversation.current = saved.conversationId;
      setNotice({ kind: 'ok', text: res.failedSegments.length ? `已完成（${res.failedSegments.length} 段失败已跳过），结果已写入原会话` : '已完成，结果已写入原会话' });
    } catch (e) {
      if (isAbortError(e) || ctrl.signal.aborted) setNotice({ kind: 'info', text: '已取消，未生成汇总结果' });
      else setNotice({ kind: 'error', text: (e as Error).message });
    } finally {
      if (ctrlRef.current === ctrl) ctrlRef.current = null;
      setRunning(false);
    }
  };

  const cancel = () => ctrlRef.current?.abort();

  const writeBack = async () => {
    if (!result) return;
    const tracked = trackPref && doc.capabilities.trackChanges;
    setWriteFeedback({ kind: 'pending', text: '正在插入到文档…' });
    try {
      await doc.insertAfterSelection(textForApply({ content: result.output }), { trackChanges: tracked });
      setWriteFeedback({ kind: 'ok', text: tracked ? '✓ 已以修订方式插入到文档' : '✓ 已插入到文档' });
    } catch (e) {
      setWriteFeedback({ kind: 'error', text: `插入失败：${(e as Error).message}` });
    }
  };

  const total = progress?.total ?? 0;
  const mapDone = progress?.completed ?? 0;
  const percent = !progress
    ? 0
    : progress.phase === 'done'
      ? 100
      : progress.phase === 'map'
        ? Math.round((mapDone / Math.max(1, total)) * 85)
        : 85 + Math.round((progress.reduceCompleted / Math.max(1, progress.reduceGroups)) * 14);
  const phaseText = !progress
    ? running
      ? '正在读取文档…'
      : ''
    : progress.phase === 'map'
      ? `Map 阶段：已完成 ${mapDone}/${total} 段${progress.failed ? `（失败 ${progress.failed}）` : ''}`
      : progress.phase === 'reduce'
        ? `Reduce 阶段：第 ${progress.reduceRound} 轮 ${progress.reduceCompleted}/${progress.reduceGroups}`
        : `已完成 ${progress.succeeded}/${total} 段并汇总`;

  return (
    <section className="tool-panel mapreduce" aria-label="长文档 Map-Reduce 汇总" data-testid="mapreduce-panel">
      <div className="tool-head">
        <strong>长文档汇总（Map-Reduce）</strong>
        <span className="muted">逐段处理全文，再合成最终结果</span>
      </div>

      <div className="tool-form">
        <label className="tool-field">
          任务
          <select aria-label="Map-Reduce 模板" className="sm-select" value={templateId} disabled={running} onChange={(e) => setTemplateId(e.target.value as MapReduceTemplateId)}>
            {TEMPLATE_IDS.map((id) => (
              <option key={id} value={id}>
                {id === 'custom' ? '自定义提示词' : MAP_REDUCE_TEMPLATES[id].label}
              </option>
            ))}
          </select>
        </label>
        {templateId !== 'custom' ? (
          <small className="muted">{MAP_REDUCE_TEMPLATES[templateId].description}</small>
        ) : (
          <>
            <textarea
              aria-label="Map 提示词"
              rows={2}
              placeholder="Map：对每个分段执行的指令，如「提取本段涉及的所有日期与事件」"
              value={customMap}
              disabled={running}
              onChange={(e) => setCustomMap(e.target.value)}
            />
            <textarea
              aria-label="Reduce 提示词"
              rows={2}
              placeholder="Reduce：汇总各分段结果的指令，如「按时间顺序整理为时间线」"
              value={customReduce}
              disabled={running}
              onChange={(e) => setCustomReduce(e.target.value)}
            />
          </>
        )}
        <div className="tool-row">
          <label className="tool-field">
            分段预算
            <select aria-label="分段预算" className="sm-select" value={budget} disabled={running} onChange={(e) => setBudget(Number(e.target.value))}>
              {CONTEXT_BUDGET_OPTIONS.map((b) => (
                <option key={b} value={b}>
                  {fmt(b)} 字
                </option>
              ))}
            </select>
          </label>
          <label className="tool-field" title="同时发送的分段请求数；遇到限流请调低">
            并发
            <select aria-label="并发度" className="sm-select" value={concurrency} disabled={running} onChange={(e) => setConcurrency(Number(e.target.value))}>
              {CONCURRENCY_OPTIONS.map((c) => (
                <option key={c} value={c}>
                  {c === 1 ? '1（顺序）' : c}
                </option>
              ))}
            </select>
          </label>
        </div>
        <div className="tool-actions">
          {running ? (
            <button type="button" className="btn danger-solid sm" onClick={cancel}>
              取消
            </button>
          ) : (
            <button type="button" className="btn primary sm" onClick={() => void start()}>
              开始处理全文
            </button>
          )}
          {docInfo && (
            <span className="muted" data-testid="mapreduce-docinfo">
              共 {fmt(docInfo.chars)} 字 · {docInfo.segments} 段
            </span>
          )}
        </div>
      </div>

      {notice && (
        <div className={`notice ${notice.kind === 'error' ? 'error' : notice.kind === 'ok' ? 'ok' : ''}`} role={notice.kind === 'error' ? 'alert' : 'status'}>
          {notice.text}
          {notice.kind === 'error' && /连接器/.test(notice.text) && onOpenConnectors && (
            <button type="button" className="link" onClick={onOpenConnectors}>
              去添加
            </button>
          )}
        </div>
      )}

      {(running || progress) && (
        <div className="mr-progress">
          <div className="mr-bar" role="progressbar" aria-label="Map-Reduce 进度" aria-valuemin={0} aria-valuemax={100} aria-valuenow={percent}>
            <span style={{ width: `${percent}%` }} />
          </div>
          <div className="muted" data-testid="mapreduce-phase">
            {phaseText}
          </div>
        </div>
      )}

      {progress && progress.segments.length > 0 && (
        <ol className="mr-segments" aria-label="分段进度">
          {progress.segments.map((s) => (
            <li key={s.index} className={`mr-seg ${s.status}`} data-testid="mapreduce-segment">
              <details>
                <summary>
                  <span className="mr-seg-no">第 {s.index + 1} 段</span>
                  <span className="mr-seg-title">{s.heading ?? `${fmt(s.chars)} 字`}</span>
                  <span className={`mr-status ${s.status}`}>
                    {STATUS_LABEL[s.status]}
                    {s.attempts > 1 ? ` ·${s.attempts}次` : ''}
                  </span>
                </summary>
                {s.output ? <div className="mr-seg-output">{s.output}</div> : s.error ? <div className="notice error">{s.error}</div> : <div className="muted">尚无结果</div>}
              </details>
            </li>
          ))}
        </ol>
      )}

      {result && (
        <div className="mr-result" data-testid="mapreduce-result">
          <div className="tool-head">
            <strong>汇总结果</strong>
            <span className="muted">
              {result.segments.length} 段 · {result.reduceRounds} 轮归约 · {result.requests} 次请求
            </span>
          </div>
          <div className="mr-result-body">
            <Markdown source={result.output} />
          </div>
          <div className="tool-actions">
            <button type="button" className="btn sm" disabled={!doc.capabilities.insertAfterSelection} onClick={() => void writeBack()}>
              插入到文档
            </button>
            {onOpenChat && (
              <button type="button" className="btn ghost sm" onClick={() => {
                const id = resultConversation.current;
                if (id && store.get(id)) store.setActive(id);
                onOpenChat();
              }}>
                在会话中查看
              </button>
            )}
          </div>
          {writeFeedback && (
            <div className={`notice ${writeFeedback.kind === 'error' ? 'error' : writeFeedback.kind === 'ok' ? 'ok' : ''}`} role="status">
              {writeFeedback.text}
            </div>
          )}
        </div>
      )}
    </section>
  );
}
