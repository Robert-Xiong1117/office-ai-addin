import { useEffect, useState } from 'react';
import { SETTINGS_LIMITS, sanitizeSettings, type ConversationSettings, type ConversationState, type ConversationStore } from '../../core/conversations';
import '../ux.css';

interface Props {
  store: ConversationStore;
  state: ConversationState;
  onClose: () => void;
}

type Scope = 'session' | 'global';
interface Draft {
  systemPrompt: string;
  temperature: string;
  maxTokens: string;
}

const toDraft = (s: ConversationSettings | undefined): Draft => ({
  systemPrompt: s?.systemPrompt ?? '',
  temperature: s?.temperature === undefined ? '' : String(s.temperature),
  maxTokens: s?.maxTokens === undefined ? '' : String(s.maxTokens),
});

/** Does the conversation (or the global defaults) change any request parameter? */
export function hasCustomParams(state: ConversationState): boolean {
  const own = state.conversations.find((c) => c.id === state.activeId)?.settings;
  return !!(own && Object.keys(own).length) || !!(state.defaults && Object.keys(state.defaults).length);
}

/** Compact popover above the composer: extra system prompt, temperature and max output tokens. */
export function SessionParamsPanel({ store, state, onClose }: Props) {
  const active = state.conversations.find((c) => c.id === state.activeId);
  const [scope, setScope] = useState<Scope>(active?.settings ? 'session' : state.defaults ? 'global' : 'session');
  const stored = scope === 'session' ? active?.settings : state.defaults;
  const [draft, setDraft] = useState<Draft>(() => toDraft(stored));
  const [error, setError] = useState<string | null>(null);
  const [saved, setSaved] = useState<string | null>(null);

  // Reload the form when switching scope or conversation.
  useEffect(() => {
    setDraft(toDraft(scope === 'session' ? store.get(state.activeId ?? '')?.settings : store.getDefaultSettings()));
    setError(null);
    setSaved(null);
  }, [scope, state.activeId, store]);

  const validate = (): ConversationSettings | null => {
    const t = draft.temperature.trim();
    const m = draft.maxTokens.trim();
    if (t && (!Number.isFinite(Number(t)) || Number(t) < SETTINGS_LIMITS.temperatureMin || Number(t) > SETTINGS_LIMITS.temperatureMax)) {
      setError('Temperature 需在 0.0–2.0 之间');
      return null;
    }
    if (m && (!Number.isInteger(Number(m)) || Number(m) < SETTINGS_LIMITS.maxTokensMin || Number(m) > SETTINGS_LIMITS.maxTokensMax)) {
      setError(`Max Tokens 需为 1–${SETTINGS_LIMITS.maxTokensMax} 的整数`);
      return null;
    }
    if (draft.systemPrompt.length > SETTINGS_LIMITS.systemPrompt) {
      setError(`系统提示词最多 ${SETTINGS_LIMITS.systemPrompt} 个字符`);
      return null;
    }
    return sanitizeSettings({ systemPrompt: draft.systemPrompt, temperature: t, maxTokens: m }) ?? {};
  };

  const write = (settings: ConversationSettings | undefined) => {
    if (scope === 'session') store.setConversationSettings(store.ensureActive().id, settings);
    else store.setDefaultSettings(settings);
  };

  const save = () => {
    const v = validate();
    if (!v) return;
    write(Object.keys(v).length ? v : undefined);
    setError(null);
    setSaved(scope === 'session' ? '已保存到当前会话' : '已保存为全局默认');
  };

  const reset = () => {
    write(undefined);
    setDraft(toDraft(undefined));
    setError(null);
    setSaved(scope === 'session' ? '当前会话已恢复为全局默认' : '已清除全局默认');
  };

  const effective = store.getEffectiveSettings(state.activeId);
  const temp = draft.temperature.trim() === '' ? NaN : Number(draft.temperature);

  return (
    <section className="params-panel" aria-label="会话参数">
      <div className="panel-head">
        <div className="seg" role="tablist" aria-label="参数范围">
          <button type="button" role="tab" aria-selected={scope === 'session'} className="btn ghost sm" onClick={() => setScope('session')}>
            当前会话
          </button>
          <button type="button" role="tab" aria-selected={scope === 'global'} className="btn ghost sm" onClick={() => setScope('global')}>
            全局默认
          </button>
        </div>
        <button type="button" className="btn ghost sm" aria-label="关闭参数" onClick={onClose}>
          ×
        </button>
      </div>
      <label>
        附加系统提示词
        <textarea
          aria-label="自定义系统提示词"
          rows={2}
          maxLength={SETTINGS_LIMITS.systemPrompt}
          placeholder="例如：回答使用正式书面语，先给结论"
          value={draft.systemPrompt}
          onChange={(e) => setDraft({ ...draft, systemPrompt: e.target.value })}
        />
      </label>
      <div className="params-row">
        <label className="grow">
          Temperature <small className="muted">{Number.isFinite(temp) ? temp.toFixed(2) : '默认'}</small>
          <input
            type="range"
            aria-label="Temperature 滑块"
            min={0}
            max={2}
            step={0.05}
            value={Number.isFinite(temp) ? Math.min(2, Math.max(0, temp)) : 1}
            onChange={(e) => setDraft({ ...draft, temperature: e.target.value })}
          />
        </label>
        <label className="params-num">
          数值
          <input aria-label="Temperature" inputMode="decimal" placeholder="默认" value={draft.temperature} onChange={(e) => setDraft({ ...draft, temperature: e.target.value })} />
        </label>
        <label className="params-num">
          Max Tokens
          <input aria-label="Max Tokens" inputMode="numeric" placeholder="默认" value={draft.maxTokens} onChange={(e) => setDraft({ ...draft, maxTokens: e.target.value })} />
        </label>
      </div>
      {error && (
        <small className="error-text" role="alert">
          {error}
        </small>
      )}
      <small className="muted" data-testid="params-effective">
        生效：T={effective.temperature ?? '连接器默认'} · Max={effective.maxTokens ?? '连接器默认'}
        {effective.systemPrompt ? ' · 含附加提示词' : ''}
        {saved ? ` · ${saved}` : ''}
      </small>
      <div className="row end">
        <button type="button" className="btn ghost sm" onClick={reset}>
          {scope === 'session' ? '跟随全局' : '清除默认'}
        </button>
        <button type="button" className="btn primary sm" onClick={save}>
          保存参数
        </button>
      </div>
    </section>
  );
}
