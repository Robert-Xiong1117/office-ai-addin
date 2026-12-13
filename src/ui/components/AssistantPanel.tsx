import { useCallback, useEffect, useRef, useState } from 'react';
import type { ContextScope } from '../../core/actions';
import type { DocumentAssistant, GenerationResult } from '../../core/assistant';
import type { ApplyMode } from '../../office/types';
import type { ChatMessage } from '../../providers/types';

const APPLY_LABELS: Record<ApplyMode, string> = {
  replace: '替换选区',
  insertAfter: '插入后方',
  comment: '添加批注',
};

const LANGUAGES = ['英文', '中文', '日文', '韩文', '法文', '德文', '西班牙文'];

interface Pending {
  label: string;
  streaming: string;
}

interface Props {
  assistant: DocumentAssistant;
  hasProvider: boolean;
  onOpenSettings: () => void;
}

export function AssistantPanel({ assistant, hasProvider, onOpenSettings }: Props) {
  const doc = assistant.document;
  const [scope, setScope] = useState<ContextScope>('auto');
  const [selectionPreview, setSelectionPreview] = useState('');
  const [input, setInput] = useState('');
  const [language, setLanguage] = useState(LANGUAGES[0]);
  const [pending, setPending] = useState<Pending | null>(null);
  const [result, setResult] = useState<(GenerationResult & { label: string }) | null>(null);
  const [draft, setDraft] = useState('');
  const [notice, setNotice] = useState<{ kind: 'error' | 'info'; text: string } | null>(null);
  const [history, setHistory] = useState<ChatMessage[]>([]);
  const abortRef = useRef<AbortController | null>(null);

  const refreshSelection = useCallback(async () => {
    try {
      setSelectionPreview(await doc.getSelectedText());
    } catch {
      setSelectionPreview('');
    }
  }, [doc]);

  useEffect(() => {
    void refreshSelection();
    return doc.onSelectionChanged?.(() => void refreshSelection());
  }, [doc, refreshSelection]);

  const run = async (label: string, exec: (signal: AbortSignal, onDelta: (d: string, acc: string) => void) => Promise<GenerationResult>) => {
    if (!hasProvider) {
      setNotice({ kind: 'error', text: '请先在设置中添加并选择一个模型' });
      return;
    }
    abortRef.current?.abort();
    const ctrl = new AbortController();
    abortRef.current = ctrl;
    setNotice(null);
    setResult(null);
    setPending({ label, streaming: '' });
    try {
      const r = await exec(ctrl.signal, (_d, acc) => setPending({ label, streaming: acc }));
      if (r.status === 'error') setNotice({ kind: 'error', text: r.error ?? '生成失败' });
      if (r.status === 'aborted') setNotice({ kind: 'info', text: '已停止生成' });
      if (r.text) {
        setResult({ ...r, label });
        setDraft(r.output);
      }
      setHistory(assistant.getHistory());
    } catch (e) {
      setNotice({ kind: 'error', text: (e as Error).message });
    } finally {
      if (abortRef.current === ctrl) abortRef.current = null;
      setPending(null);
    }
  };

  const runAction = (id: string) => {
    const action = assistant.actions.get(id);
    if (!action) return;
    void run(action.label, (signal, onDelta) =>
      assistant.runAction(id, { input, targetLanguage: language }, { signal, onDelta }),
    );
  };

  const sendChat = () => {
    const text = input;
    void run('对话', (signal, onDelta) => assistant.chat(text, scope, { signal, onDelta })).then(() => setInput(''));
  };

  const apply = async (mode: ApplyMode) => {
    try {
      await assistant.apply(draft, mode);
      setNotice({ kind: 'info', text: `已${APPLY_LABELS[mode]}` });
      setResult(null);
      void refreshSelection();
    } catch (e) {
      setNotice({ kind: 'error', text: (e as Error).message });
    }
  };

  const caps = doc.capabilities;
  const canApply: Record<ApplyMode, boolean> = {
    replace: caps.replaceSelection,
    insertAfter: caps.insertAfterSelection,
    comment: caps.addComment,
  };

  return (
    <div className="assistant">
      {!hasProvider && (
        <div className="callout">
          尚未配置模型。<button className="link" onClick={onOpenSettings}>去添加</button>
        </div>
      )}

      <section className="panel context">
        <div className="panel-head">
          <h2>上下文</h2>
          <select aria-label="上下文范围" value={scope} onChange={(e) => setScope(e.target.value as ContextScope)}>
            <option value="auto">自动（选区优先）</option>
            <option value="selection">仅选区</option>
            <option value="document">全文</option>
            <option value="none">不附带</option>
          </select>
        </div>
        <div className="selection-preview" data-testid="selection-preview">
          {selectionPreview.trim() ? (
            <>
              <span className="tag">选区 · {selectionPreview.length} 字</span>
              <p>{selectionPreview.length > 160 ? `${selectionPreview.slice(0, 160)}…` : selectionPreview}</p>
            </>
          ) : (
            <span className="muted">未选中文本{caps.readDocument ? '，将使用全文作为上下文' : ''}</span>
          )}
          <button className="btn ghost sm" onClick={() => void refreshSelection()}>刷新</button>
        </div>
      </section>

      <section className="panel actions">
        <div className="action-grid">
          {assistant.actions.list().filter((a) => !a.requiresInput).map((a) => (
            <button key={a.id} className="btn chip" title={a.description} disabled={!!pending} onClick={() => runAction(a.id)}>
              {a.label}
            </button>
          ))}
        </div>
        <label className="inline">
          翻译为
          <select aria-label="目标语言" value={language} onChange={(e) => setLanguage(e.target.value)}>
            {LANGUAGES.map((l) => <option key={l}>{l}</option>)}
          </select>
        </label>
      </section>

      <section className="panel composer">
        <textarea
          aria-label="指令输入"
          rows={3}
          placeholder="输入问题或编辑指令，例如：把这段改得更正式一些"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && (e.metaKey || e.ctrlKey) && input.trim() && !pending) sendChat();
          }}
        />
        <div className="row end">
          <button className="btn ghost" disabled={!input.trim() || !!pending} onClick={() => runAction('custom')}>按指令编辑</button>
          <button className="btn primary" disabled={!input.trim() || !!pending} onClick={sendChat}>发送</button>
        </div>
      </section>

      {notice && (
        <div className={`notice ${notice.kind}`} role={notice.kind === 'error' ? 'alert' : 'status'}>
          {notice.text}
        </div>
      )}

      {pending && (
        <section className="panel result streaming" aria-live="polite">
          <div className="panel-head">
            <h2>{pending.label} · 生成中…</h2>
            <button className="btn ghost sm danger" onClick={() => abortRef.current?.abort()}>停止</button>
          </div>
          <pre className="stream-text" data-testid="stream-text">{pending.streaming || '…'}</pre>
        </section>
      )}

      {result && !pending && (
        <section className="panel result" aria-label="结果预览">
          <div className="panel-head">
            <h2>{result.label} · 预览</h2>
            <button className="btn ghost sm" onClick={() => setResult(null)}>丢弃</button>
          </div>
          <textarea aria-label="结果预览" className="result-text" rows={8} value={draft} onChange={(e) => setDraft(e.target.value)} />
          <div className="apply-bar">
            {(Object.keys(APPLY_LABELS) as ApplyMode[]).map((mode) => (
              <button
                key={mode}
                className={`btn ${mode === result.suggestedApply ? 'primary' : ''}`}
                disabled={!canApply[mode] || !draft.trim()}
                onClick={() => void apply(mode)}
              >
                {APPLY_LABELS[mode]}
              </button>
            ))}
            <button className="btn ghost" onClick={() => void navigator.clipboard?.writeText(draft)}>复制</button>
          </div>
          {result.usage && (
            <small className="muted">
              tokens: in {result.usage.inputTokens ?? '?'} / out {result.usage.outputTokens ?? '?'}
            </small>
          )}
        </section>
      )}

      {history.length > 0 && (
        <section className="panel history">
          <div className="panel-head">
            <h2>对话记录</h2>
            <button className="btn ghost sm" onClick={() => { assistant.resetConversation(); setHistory([]); }}>清空</button>
          </div>
          <ol className="messages">
            {history.map((m, i) => (
              <li key={i} className={`msg ${m.role}`}>
                <span className="role">{m.role === 'user' ? '我' : 'AI'}</span>
                <p>{m.content}</p>
              </li>
            ))}
          </ol>
        </section>
      )}
    </div>
  );
}
