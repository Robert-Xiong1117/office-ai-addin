import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import type { ChatController } from '../../core/chat';
import type { ChatTurn, ContextAttachment } from '../../core/conversations';
import type { ApplyMode } from '../../office/types';
import { useConversations } from '../hooks';
import { ConversationList } from './ConversationList';
import { APPLY_LABELS, MessageItem, type ApplyFeedback } from './MessageItem';

const LANGUAGES = ['英文', '中文', '日文', '韩文', '法文', '德文', '西班牙文'];
/** Distance from the bottom (px) within which streaming output keeps the view pinned. */
const STICK_THRESHOLD = 40;

interface Props {
  controller: ChatController;
  hasConnector: boolean;
  onOpenConnectors: () => void;
}

export function ChatPanel({ controller, hasConnector, onOpenConnectors }: Props) {
  const { store, assistant } = controller;
  const doc = assistant.document;
  const state = useConversations(store);
  const active = state.conversations.find((c) => c.id === state.activeId);
  const messages = active?.messages ?? [];

  const [busy, setBusy] = useState(controller.isBusy());
  const [input, setInput] = useState('');
  const [attachments, setAttachments] = useState<ContextAttachment[]>([]);
  const [language, setLanguage] = useState(LANGUAGES[0]);
  const [notice, setNotice] = useState<string | null>(null);
  const [selectionChars, setSelectionChars] = useState(0);
  const [showHistory, setShowHistory] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);
  const [feedback, setFeedback] = useState<Record<string, ApplyFeedback>>({});

  const listRef = useRef<HTMLDivElement>(null);
  const stickRef = useRef(true);

  useEffect(() => controller.onBusyChange(setBusy), [controller]);

  // Track the live selection size for the "+ 选区" button.
  useEffect(() => {
    let alive = true;
    const refresh = () =>
      doc
        .getSelectedText()
        .then((t) => alive && setSelectionChars(t.trim() ? t.length : 0))
        .catch(() => alive && setSelectionChars(0));
    void refresh();
    const off = doc.onSelectionChanged?.(() => void refresh());
    return () => {
      alive = false;
      off?.();
    };
  }, [doc]);

  // Follow streaming output only while the user is (near) the bottom.
  const onScroll = () => {
    const el = listRef.current;
    if (el) stickRef.current = el.scrollHeight - el.scrollTop - el.clientHeight < STICK_THRESHOLD;
  };
  const lastContent = messages.at(-1)?.content;
  useLayoutEffect(() => {
    const el = listRef.current;
    if (el && stickRef.current) el.scrollTop = el.scrollHeight;
  }, [messages.length, lastContent, state.activeId]);

  // Reset transient UI when switching conversations.
  useEffect(() => {
    setConfirmClear(false);
    stickRef.current = true;
  }, [state.activeId]);

  const guard = async (fn: () => Promise<unknown>) => {
    setNotice(null);
    stickRef.current = true;
    try {
      await fn();
    } catch (e) {
      setNotice((e as Error).message);
    }
  };

  const send = () => {
    if (busy || (!input.trim() && !attachments.length)) return;
    const text = input;
    const atts = attachments;
    setInput('');
    setAttachments([]);
    void guard(async () => {
      try {
        await controller.send(text, atts);
      } catch (e) {
        // Nothing was sent: give the draft back.
        setInput(text);
        setAttachments(atts);
        throw e;
      }
    });
  };

  const runAction = (id: string) => void guard(() => controller.runAction(id, { targetLanguage: language }));

  const attach = (kind: 'selection' | 'document') =>
    void guard(async () => {
      const a = await controller.captureAttachment(kind);
      // One attachment per kind: re-attaching refreshes the snapshot.
      setAttachments((prev) => [...prev.filter((p) => p.kind !== kind), a]);
    });

  const onApply = useCallback(
    async (turn: ChatTurn, mode: ApplyMode) => {
      setFeedback((f) => ({ ...f, [turn.id]: { kind: 'pending', text: `正在${APPLY_LABELS[mode]}…` } }));
      try {
        await controller.apply(turn, mode);
        setFeedback((f) => ({ ...f, [turn.id]: { kind: 'ok', text: `✓ 已${APPLY_LABELS[mode]}` } }));
      } catch (e) {
        setFeedback((f) => ({ ...f, [turn.id]: { kind: 'error', text: `${APPLY_LABELS[mode]}失败：${(e as Error).message}` } }));
      }
    },
    [controller],
  );

  const onRegenerate = useCallback(
    (turn: ChatTurn) => {
      if (!state.activeId) return;
      const convId = state.activeId;
      setNotice(null);
      stickRef.current = true;
      controller.regenerate(convId, turn.id).catch((e: Error) => setNotice(e.message));
    },
    [controller, state.activeId],
  );

  const onStop = useCallback(() => controller.stop(), [controller]);

  const lastAssistantId = [...messages].reverse().find((m) => m.role === 'assistant')?.id;
  const caps = doc.capabilities;
  const quickActions = assistant.actions.list().filter((a) => !a.requiresInput);

  return (
    <section className="chat" aria-label="对话">
      <div className="chat-head">
        <button type="button" className="btn ghost sm" aria-label="历史会话" aria-expanded={showHistory} onClick={() => setShowHistory(!showHistory)}>
          ☰
        </button>
        <span className="chat-title" title={active?.title}>
          {active?.title ?? '新对话'}
        </span>
        <button
          type="button"
          className="btn ghost sm"
          aria-label="新建会话"
          title="新建会话"
          onClick={() => {
            store.create();
            setShowHistory(false);
            setNotice(null);
          }}
        >
          ＋ 新建
        </button>
        {confirmClear ? (
          <button
            type="button"
            className="btn sm danger"
            onClick={() => {
              if (active) store.clearMessages(active.id);
              setConfirmClear(false);
              setFeedback({});
            }}
          >
            确认清空
          </button>
        ) : (
          <button type="button" className="btn ghost sm" aria-label="清空当前会话" disabled={!messages.length || busy} onClick={() => setConfirmClear(true)}>
            清空
          </button>
        )}
      </div>

      {showHistory && (
        <ConversationList store={store} conversations={store.list()} activeId={state.activeId} busy={busy} onClose={() => setShowHistory(false)} />
      )}

      {!hasConnector && (
        <div className="callout">
          尚未启用模型连接器。
          <button type="button" className="link" onClick={onOpenConnectors}>
            去添加
          </button>
        </div>
      )}

      <div className="message-list" ref={listRef} onScroll={onScroll} data-testid="message-list">
        {!messages.length ? (
          <div className="chat-empty muted">
            <p>向 AI 提问，或在文档中选中文字后点击下方快捷动作。</p>
            <p>Enter 发送 · Shift+Enter 换行</p>
          </div>
        ) : (
          <ol className="messages">
            {messages.map((m) => (
              <MessageItem
                key={m.id}
                turn={m}
                isLast={m.id === lastAssistantId}
                busy={busy}
                capabilities={caps}
                feedback={feedback[m.id]}
                onApply={onApply}
                onRegenerate={onRegenerate}
                onStop={onStop}
              />
            ))}
          </ol>
        )}
      </div>

      <div className="composer">
        <div className="quick-actions">
          {quickActions.map((a) => (
            <button key={a.id} type="button" className="btn chip sm" title={a.description} disabled={busy} onClick={() => runAction(a.id)}>
              {a.label}
            </button>
          ))}
          <select aria-label="目标语言" className="sm-select" value={language} onChange={(e) => setLanguage(e.target.value)} title="翻译目标语言">
            {LANGUAGES.map((l) => (
              <option key={l}>{l}</option>
            ))}
          </select>
        </div>

        <div className="attach-row">
          <button type="button" className="btn ghost sm" onClick={() => attach('selection')} title="把当前选区作为上下文附件">
            + 选区{selectionChars ? `（${selectionChars} 字）` : ''}
          </button>
          {caps.readDocument && (
            <button type="button" className="btn ghost sm" onClick={() => attach('document')} title="把文档全文快照作为上下文附件">
              + 全文
            </button>
          )}
          {attachments.map((a) => {
            const label = a.kind === 'selection' ? '选区' : '全文';
            return (
              <span key={a.id} className="attach-chip" data-testid="pending-attachment">
                {label} · {a.chars} 字{a.truncated ? '（已截断）' : ''}
                <button type="button" aria-label={`移除附件 ${label}`} onClick={() => setAttachments((prev) => prev.filter((p) => p.id !== a.id))}>
                  ×
                </button>
              </span>
            );
          })}
        </div>

        {notice && (
          <div className="notice error" role="alert">
            {notice}
          </div>
        )}

        <div className="input-row">
          <textarea
            aria-label="消息输入"
            rows={2}
            placeholder="输入消息，Enter 发送，Shift+Enter 换行"
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey && !e.nativeEvent.isComposing) {
                e.preventDefault();
                send();
              }
            }}
          />
          {busy ? (
            <button type="button" className="btn danger-solid" onClick={onStop}>
              停止
            </button>
          ) : (
            <button type="button" className="btn primary" disabled={!input.trim() && !attachments.length} onClick={send}>
              发送
            </button>
          )}
        </div>
      </div>
    </section>
  );
}
