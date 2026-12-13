import { memo, useState } from 'react';
import type { ChatTurn } from '../../core/conversations';
import type { ApplyMode, DocumentCapabilities } from '../../office/types';
import { useCopyFeedback } from '../hooks';
import { Markdown } from './Markdown';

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

export interface ApplyFeedback {
  kind: 'ok' | 'error' | 'pending';
  text: string;
}

interface Props {
  turn: ChatTurn;
  /** Last assistant turn of the conversation (regenerate is offered there). */
  isLast: boolean;
  busy: boolean;
  capabilities: DocumentCapabilities;
  feedback?: ApplyFeedback;
  onApply: (turn: ChatTurn, mode: ApplyMode) => void;
  onRegenerate: (turn: ChatTurn) => void;
  onStop: () => void;
}

export const MessageItem = memo(function MessageItem({ turn, isLast, busy, capabilities, feedback, onApply, onRegenerate, onStop }: Props) {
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
                {a.kind === 'selection' ? '选区' : '全文'} · {a.chars} 字{a.truncated ? '（已截断）' : ''}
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
          {hasText &&
            (Object.keys(APPLY_LABELS) as ApplyMode[]).map((mode) => {
              const supported = capabilities[CAP_FOR_MODE[mode]];
              return (
                <button
                  key={mode}
                  type="button"
                  className={`btn sm ${mode === turn.suggestedApply ? 'primary' : ''}`}
                  disabled={!supported || feedback?.kind === 'pending'}
                  title={supported ? `将回答${APPLY_LABELS[mode]}` : `当前 Office 宿主不支持${APPLY_LABELS[mode]}`}
                  onClick={() => onApply(turn, mode)}
                >
                  {APPLY_LABELS[mode]}
                </button>
              );
            })}
        </div>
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
