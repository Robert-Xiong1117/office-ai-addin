import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { attachmentFromRange, textForApply, type ChatController, type LongContent } from '../../core/chat';
import type { RangeChoice } from '../../core/chunking';
import type { ChatTurn, ContextAttachment } from '../../core/conversations';
import { defaultTemplateVariables, getPromptTemplateStore, interpolateTemplate, templateVariablesIn, type PromptTemplateStore } from '../../core/promptTemplates';
import type { ApplyMode } from '../../office/types';
import { useConversations } from '../hooks';
import { useContextBudgetPref, useTrackChangesPref } from '../preferences';
import { ConversationList } from './ConversationList';
import { ExportMenu } from './ExportMenu';
import { LongContentPicker } from './LongContentPicker';
import { applyLabel, attachmentLabel, MessageItem, type ApplyFeedback, type PreviewState } from './MessageItem';
import { hasCustomParams, SessionParamsPanel } from './SessionParamsPanel';
import { TemplatePicker } from './TemplatePicker';

const LANGUAGES = ['英文', '中文', '日文', '韩文', '法文', '德文', '西班牙文'];
/** Distance from the bottom (px) within which streaming output keeps the view pinned. */
const STICK_THRESHOLD = 40;

interface Props {
  controller: ChatController;
  hasConnector: boolean;
  onOpenConnectors: () => void;
  /** Open the Map-Reduce panel (offered when a long document is attached). */
  onOpenMapReduce?: () => void;
  /** Prompt template library (defaults to the shared localStorage-backed store). */
  templateStore?: PromptTemplateStore;
  /** Configured API keys: redacted verbatim from Markdown exports. */
  secrets?: readonly (string | undefined)[];
}

export function ChatPanel({ controller, hasConnector, onOpenConnectors, onOpenMapReduce, templateStore, secrets }: Props) {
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
  const [previews, setPreviews] = useState<Record<string, PreviewState>>({});
  const [longPick, setLongPick] = useState<LongContent | null>(null);
  const [showTemplates, setShowTemplates] = useState(false);
  const [showParams, setShowParams] = useState(false);
  const [exportNotice, setExportNotice] = useState<{ text: string; ok: boolean } | null>(null);
  const templates = useMemo(() => templateStore ?? getPromptTemplateStore(), [templateStore]);
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const [trackPref, setTrackPref] = useTrackChangesPref();
  const [budget, setBudget] = useContextBudgetPref();
  const trackSupported = doc.capabilities.trackChanges;
  const trackChanges = trackPref && trackSupported;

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
    setPreviews({});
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

  /** Put a picked template into the input with `{{selection}}` / `{{host}}` / `{{date}}` filled in. */
  const fillTemplate = async (text: string) => {
    const vars = defaultTemplateVariables(doc.host);
    if (templateVariablesIn(text).includes('selection')) {
      try {
        vars.selection = await doc.getSelectedText();
      } catch {
        /* no selection: the placeholder becomes a hint */
      }
    }
    setInput(interpolateTemplate(text, vars));
    inputRef.current?.focus();
  };

  const runAction = (id: string) => void guard(() => controller.runAction(id, { targetLanguage: language }));

  // One attachment per kind: re-attaching refreshes the snapshot.
  const addAttachment = (a: ContextAttachment) => setAttachments((prev) => [...prev.filter((p) => p.kind !== a.kind), a]);

  const attach = (kind: 'selection' | 'document') =>
    void guard(async () => {
      setLongPick(null);
      const prepared = await controller.prepareAttachment(kind, budget);
      if ('attachment' in prepared) addAttachment(prepared.attachment);
      else setLongPick(prepared.long);
    });

  const pickRange = (choice: RangeChoice, chosenBudget: number) => {
    if (!longPick) return;
    addAttachment(attachmentFromRange({ ...longPick, budget: chosenBudget }, choice));
    setLongPick(null);
  };

  const onApply = useCallback(
    async (turn: ChatTurn, mode: ApplyMode, explicitTrack?: boolean) => {
      const tracked = mode !== 'comment' && (explicitTrack ?? trackChanges);
      const label = applyLabel(mode, tracked, doc.host);
      setFeedback((f) => ({ ...f, [turn.id]: { kind: 'pending', text: `正在${label}…` } }));
      try {
        await controller.apply(turn, mode, { trackChanges: tracked });
        setFeedback((f) => ({ ...f, [turn.id]: { kind: 'ok', text: `✓ 已${label}` } }));
        if (explicitTrack !== undefined) setPreviews(({ [turn.id]: _closed, ...rest }) => rest);
      } catch (e) {
        setFeedback((f) => ({ ...f, [turn.id]: { kind: 'error', text: `${label}失败：${(e as Error).message}` } }));
      }
    },
    [controller, trackChanges, doc.host],
  );

  // Selection snapshot attached to the user turn that produced each assistant turn (diff fallback).
  const snapshots = new Map<string, string>();
  let lastSelection: string | undefined;
  for (const m of messages) {
    if (m.role === 'user') lastSelection = m.attachments?.find((a) => a.kind === 'selection')?.text;
    else if (lastSelection) snapshots.set(m.id, lastSelection);
  }
  const snapshotsRef = useRef(snapshots);
  snapshotsRef.current = snapshots;

  const onPreview = useCallback(
    async (turn: ChatTurn) => {
      let current = '';
      try {
        current = await doc.getSelectedText();
      } catch {
        /* treat as no selection */
      }
      const snapshot = snapshotsRef.current.get(turn.id);
      const preview: PreviewState = current.trim()
        ? { original: current, source: 'selection', suggested: textForApply(turn, doc.host) }
        : snapshot
          ? { original: snapshot, source: 'snapshot', suggested: textForApply(turn, doc.host) }
          : { original: '', source: 'empty', suggested: textForApply(turn, doc.host) };
      setPreviews((p) => ({ ...p, [turn.id]: preview }));
    },
    [doc],
  );

  const onClosePreview = useCallback((turn: ChatTurn) => setPreviews(({ [turn.id]: _closed, ...rest }) => rest), []);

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
        <ExportMenu conversation={active} secrets={secrets} host={doc.host} onResult={(text, ok) => setExportNotice({ text, ok })} />
        {confirmClear ? (
          <button
            type="button"
            className="btn sm danger"
            onClick={() => {
              if (active) store.clearMessages(active.id);
              setConfirmClear(false);
              setFeedback({});
              setPreviews({});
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

      {exportNotice && (
        <div className={`notice ${exportNotice.ok ? 'info' : 'error'}`} role="status" onClick={() => setExportNotice(null)}>
          {exportNotice.text}
        </div>
      )}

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
            <p>{doc.host === 'excel' ? '选择单元格后生成公式、清洗表格或解释数据。' : doc.host === 'powerpoint' ? '选择幻灯片或文字后提炼要点、生成讲稿或扩充大纲。' : '向 AI 提问，或在文档中选中文字后点击下方快捷动作。'}</p>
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
                host={doc.host}
                feedback={feedback[m.id]}
                trackChanges={trackChanges}
                trackChangesPreferred={trackPref}
                preview={previews[m.id]}
                onApply={onApply}
                onPreview={onPreview}
                onClosePreview={onClosePreview}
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
          {quickActions.some((a) => a.id === 'translate') && <select aria-label="目标语言" className="sm-select" value={language} onChange={(e) => setLanguage(e.target.value)} title="翻译目标语言">
            {LANGUAGES.map((l) => (
              <option key={l}>{l}</option>
            ))}
          </select>}
        </div>

        <div className="attach-row">
          <button
            type="button"
            className="btn ghost sm"
            aria-label="Prompt 模板"
            aria-expanded={showTemplates}
            title="选择或管理 Prompt 模板"
            onClick={() => setShowTemplates(!showTemplates)}
          >
            模板
          </button>
          <button
            type="button"
            className={`btn ghost sm ${hasCustomParams(state) ? 'on' : ''}`}
            aria-label="会话参数"
            aria-expanded={showParams}
            title="附加系统提示词 / Temperature / Max Tokens（当前会话或全局默认）"
            onClick={() => setShowParams(!showParams)}
          >
            参数{hasCustomParams(state) ? ' •' : ''}
          </button>
          <button type="button" className="btn ghost sm" onClick={() => attach('selection')} title="把当前选区作为上下文附件">
            + 选区{selectionChars ? `（${selectionChars} 字）` : ''}
          </button>
          {caps.readDocument && (
            <button type="button" className="btn ghost sm" onClick={() => attach('document')} title="把文档全文快照作为上下文附件">
              {doc.host === 'excel' ? '+ 工作表' : doc.host === 'powerpoint' ? '+ 演示稿' : '+ 全文'}
            </button>
          )}
          {attachments.map((a) => {
            const label = a.kind === 'selection' ? '选区' : '全文';
            return (
              <span key={a.id} className="attach-chip" data-testid="pending-attachment" title={a.tokens ? `≈${a.tokens} tokens` : undefined}>
                {attachmentLabel(a)}
                <button type="button" aria-label={`移除附件 ${label}`} onClick={() => setAttachments((prev) => prev.filter((p) => p.id !== a.id))}>
                  ×
                </button>
              </span>
            );
          })}
        </div>

        {showTemplates && (
          <TemplatePicker
            store={templates}
            host={doc.host}
            onPick={(text) => void fillTemplate(text)}
            onClose={() => setShowTemplates(false)}
          />
        )}

        {showParams && <SessionParamsPanel store={store} state={state} onClose={() => setShowParams(false)} />}

        {longPick && (
          <LongContentPicker long={longPick} budget={budget} onBudgetChange={setBudget} onPick={pickRange} onCancel={() => setLongPick(null)}
            onMapReduce={
              onOpenMapReduce && longPick.kind === 'document'
                ? () => {
                    setLongPick(null);
                    onOpenMapReduce();
                  }
                : undefined
            }
          />
        )}

        <div className="writeback-row">
          <label
            className={`switch-chip ${trackSupported ? '' : 'disabled'}`}
            title={
              trackSupported
                ? '开启后，「替换选区 / 插入后方」将以修订（Track Changes）方式写入，可在 Word 中逐条接受或拒绝'
                : '当前宿主不支持修订模式写入（需要 Word 且 WordApi 1.5）'
            }
          >
            <input type="checkbox" role="switch" aria-label="修订模式写入" checked={trackChanges} disabled={!trackSupported} onChange={(e) => setTrackPref(e.target.checked)} />
            修订模式写入
            {!trackSupported && <span className="muted">（不支持）</span>}
          </label>
        </div>
        {doc.host === 'excel' && <small className="muted">支持公式、Markdown / TSV / JSON 表格。写入不超出选区；插入下方需要空白区域。</small>}
        {doc.host === 'powerpoint' && <small className="muted">普通文本追加到当前页；JSON 或分页大纲新建幻灯片。讲稿写入文本框。</small>}

        {notice && (
          <div className="notice error" role="alert">
            {notice}
          </div>
        )}

        <div className="input-row">
          <textarea
            ref={inputRef}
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
