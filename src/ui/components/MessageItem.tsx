import { memo, useState } from 'react';
import { describeRange } from '../../core/chunking';
import type { ChatTurn, ContextAttachment } from '../../core/conversations';
import type { ApplyMode, DocumentCapabilities, HostKind } from '../../office/types';
import { useCopyFeedback } from '../hooks';
import { DiffPreview, type DiffSource } from './DiffPreview';
import { Markdown } from './Markdown';

/** Chip text for an attachment, e.g. "全文 · 第 2/5 段 · 11,980 / 58,000 字". */
export function attachmentLabel(a: ContextAttachment): string {
  const kind = a.kind === 'selection' ? '选区' : '全文';
  const range = describeRange(a.range);
  const size = a.range && a.totalChars ? `${a.chars.toLocaleString('en-US')} / ${a.totalChars.toLocaleString('en-US')} 字` : `${a.chars} 字`;
  return [kind, range, size].filter(Boolean).join(' · ') + (a.truncated ? '（已截断）' : '');
}

/** State of the "对比差异" panel of one assistant turn. */
export interface PreviewState {
  original: string;
  source: DiffSource;
  suggested: string;
}

export const APPLY_LABELS: Record<ApplyMode, string> = {
  replace: '替换选区',
  insertAfter: '插入后方',
  comment: '添加批注',
};

const CAP_FOR_MODE: Record<ApplyMode, keyof DocumentCapabilities> = {
  replace: 'replaceSelection',
  insertAfter: 'insertAfterSelection',
  comment: 'addComment',
};

const STATUS_LABELS: Record<string, string> = {
  streaming: '生成中…',
  aborted: '已停止',
  error: '出错',
};

export function applyLabel(mode: ApplyMode, trackChanges?: boolean, host?: HostKind): string {
  const labels = host === 'excel' ? { replace: '写入选区', insertAfter: '插入下方', comment: '批注首单元格' }
    : host === 'powerpoint' ? { replace: '替换选中文字', insertAfter: '追加文本 / 新建页', comment: '添加批注' } : APPLY_LABELS;
  return trackChanges && mode !== 'comment' ? `以修订模式${labels[mode]}` : labels[mode];
}

export interface ApplyFeedback {
  kind: 'ok' | 'error' | 'pending';
  text: string;
}

interface Props {
  host?: HostKind;
  turn: ChatTurn;
  /** Last assistant turn of the conversation (regenerate is offered there). */
  isLast: boolean;
  busy: boolean;
  capabilities: DocumentCapabilities;
  feedback?: ApplyFeedback;
  /** Effective "修订模式写入" setting (preference AND host support). */
  trackChanges?: boolean;
  /** Preferred-but-maybe-unsupported switch value, used to highlight the preview's tracked button. */
  trackChangesPreferred?: boolean;
  preview?: PreviewState;
  onApply: (turn: ChatTurn, mode: ApplyMode, trackChanges?: boolean) => void;
  onPreview?: (turn: ChatTurn) => void;
  onClosePreview?: (turn: ChatTurn) => void;
  onRegenerate: (turn: ChatTurn) => void;
  onStop: () => void;
}

export const MessageItem = memo(function MessageItem({
  host,
  turn,
  isLast,
  busy,
  capabilities,
  feedback,
  trackChanges,
  trackChangesPreferred,
  preview,
  onApply,
  onPreview,
  onClosePreview,
  onRegenerate,
  onStop,
}: Props) {
  const { copied, copy } = useCopyFeedback();
  const [expanded, setExpanded] = useState<string | null>(null);

  if (turn.role === 'user') {
    return (
      <li className="msg user" data-testid="message-user">
        <div className="msg-meta">
          <span className="role">我</span>
          {turn.actionId && <span className="tag action-tag">快捷动作</span>}
        </div>
        {turn.attachments?.length ? (
          <div className="attachments">
            {turn.attachments.map((a) => (
              <button
                key={a.id}
                type="button"
                className="attach-chip readonly"
                title="点击展开/收起内容"
                onClick={() => setExpanded(expanded === a.id ? null : a.id)}
              >
                {attachmentLabel(a)}
              </button>
            ))}
            {expanded && <pre className="attach-preview">{turn.attachments.find((a) => a.id === expanded)?.text}</pre>}
          </div>
        ) : null}
        {turn.content && <div className="msg-body plain">{turn.content}</div>}
      </li>
    );
  }

  const streaming = turn.status === 'streaming';
  const hasText = !!turn.content.trim();
  return (
    <li className={`msg assistant ${turn.status ?? ''}`} data-testid="message-assistant" aria-busy={streaming}>
      <div className="msg-meta">
        <span className="role">AI</span>
        {(turn.connectorName || turn.model) && (
          <span className="model-tag" title={`${turn.connectorName ?? ''} · ${turn.model ?? ''}`}>
            {turn.connectorName}
            {turn.model ? ` · ${turn.model}` : ''}
          </span>
        )}
        {turn.status && STATUS_LABELS[turn.status] && <span className={`status-tag ${turn.status}`}>{STATUS_LABELS[turn.status]}</span>}
        {streaming && (
          <button type="button" className="btn ghost sm danger" onClick={onStop}>
            停止生成
          </button>
        )}
      </div>

      {hasText ? <Markdown source={turn.content} /> : streaming ? <div className="typing" aria-label="正在输入">•••</div> : null}

      {turn.status === 'error' && (
        <div className="msg-error" role="alert">
          {turn.error ?? '生成失败'}
        </div>
      )}

      {!streaming && (
        <div className="msg-actions">
          {hasText && (
            <button type="button" className="btn ghost sm" onClick={() => void copy(turn.content)}>
              {copied === null ? '复制' : copied ? '已复制' : '复制失败'}
            </button>
          )}
          {isLast && (
            <button type="button" className="btn ghost sm" disabled={busy} onClick={() => onRegenerate(turn)}>
              {turn.status === 'error' ? '重试' : '重新生成'}
            </button>
          )}
          {hasText && onPreview && capabilities.replaceSelection && (
            <button
              type="button"
              className={`btn ghost sm ${preview ? 'on' : ''}`}
              aria-expanded={!!preview}
              title="对比当前选区与 AI 建议内容，确认后再替换"
              onClick={() => (preview ? onClosePreview?.(turn) : onPreview(turn))}
            >
              对比差异
            </button>
          )}
          {hasText &&
            (Object.keys(APPLY_LABELS) as ApplyMode[]).map((mode) => {
              const supported = capabilities[CAP_FOR_MODE[mode]];
              const tracked = !!trackChanges && mode !== 'comment';
              return (
                <button
                  key={mode}
                  type="button"
                  className={`btn sm ${mode === turn.suggestedApply ? 'primary' : ''} ${tracked ? 'tracked' : ''}`}
                  disabled={!supported || feedback?.kind === 'pending'}
                  title={supported ? `将回答${applyLabel(mode, tracked, host)}` : `当前 Office 宿主不支持${applyLabel(mode, false, host)}`}
                  onClick={() => onApply(turn, mode)}
                >
                  {applyLabel(mode, false, host)}
                  {tracked && <span className="tracked-mark" aria-hidden="true">✎</span>}
                </button>
              );
            })}
        </div>
      )}
      {preview && !streaming && (
        <DiffPreview
          original={preview.original}
          source={preview.source}
          suggested={preview.suggested}
          trackChangesSupported={capabilities.trackChanges}
          trackChangesPreferred={!!trackChangesPreferred}
          pending={feedback?.kind === 'pending'}
          onConfirm={(tracked) => onApply(turn, 'replace', tracked)}
          onCancel={() => onClosePreview?.(turn)}
        />
      )}
      {feedback && (
        <div className={`apply-status ${feedback.kind}`} role={feedback.kind === 'error' ? 'alert' : 'status'}>
          {feedback.text}
        </div>
      )}
      {turn.usage && turn.status === 'done' && (
        <small className="muted usage">
          tokens: in {turn.usage.inputTokens ?? '?'} / out {turn.usage.outputTokens ?? '?'}
        </small>
      )}
    </li>
  );
});
