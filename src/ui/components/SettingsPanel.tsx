import { useState } from 'react';
import {
  maskKey,
  validateProviderConfig,
  type ProviderConfigStore,
  type ProviderSettings,
} from '../../providers/configStore';
import { PROVIDER_KIND_LABELS, PROVIDER_PRESETS, findPreset } from '../../providers/presets';
import type { ProviderConfig, ProviderKind } from '../../providers/types';

type Draft = Omit<ProviderConfig, 'id' | 'temperature'> & { id?: string; temperature: string };

const emptyDraft = (): Draft => {
  const p = PROVIDER_PRESETS[0];
  return { name: p.label, kind: p.kind, baseUrl: p.baseUrl, apiKey: '', model: p.defaultModel, systemPrompt: '', temperature: '0.7' };
};

interface Props {
  store: ProviderConfigStore;
  settings: ProviderSettings;
  onClose: () => void;
}

export function SettingsPanel({ store, settings, onClose }: Props) {
  const [draft, setDraft] = useState<Draft | null>(settings.providers.length ? null : emptyDraft());
  const [errors, setErrors] = useState<string[]>([]);
  const [showKey, setShowKey] = useState(false);

  const edit = (p: ProviderConfig) => {
    setErrors([]);
    setDraft({ ...p, systemPrompt: p.systemPrompt ?? '', temperature: p.temperature?.toString() ?? '' });
  };

  const applyPreset = (presetId: string) => {
    const p = findPreset(presetId);
    if (!p || !draft) return;
    setDraft({ ...draft, name: p.label, kind: p.kind, baseUrl: p.baseUrl, model: p.defaultModel });
  };

  const save = () => {
    if (!draft) return;
    const temperature = draft.temperature.trim() === '' ? undefined : Number(draft.temperature);
    const candidate = {
      ...draft,
      name: draft.name.trim(),
      baseUrl: draft.baseUrl.trim(),
      apiKey: draft.apiKey.trim(),
      model: draft.model.trim(),
      systemPrompt: draft.systemPrompt?.trim() || undefined,
      temperature,
    };
    const v = validateProviderConfig(candidate);
    if (!v.ok) {
      setErrors(v.errors);
      return;
    }
    const saved = store.upsert(candidate);
    store.setActive(saved.id);
    setDraft(null);
    setErrors([]);
  };

  const set = <K extends keyof Draft>(k: K, v: Draft[K]) => draft && setDraft({ ...draft, [k]: v });

  return (
    <section className="panel settings" aria-label="模型设置">
      <div className="panel-head">
        <h2>模型配置</h2>
        <button className="btn ghost" onClick={onClose}>完成</button>
      </div>

      <ul className="provider-list">
        {settings.providers.map((p) => (
          <li key={p.id} className={p.id === settings.activeId ? 'active' : ''}>
            <button className="provider-main" onClick={() => store.setActive(p.id)} title="设为当前模型">
              <strong>{p.name}</strong>
              <small>
                {PROVIDER_KIND_LABELS[p.kind]} · {p.model} {p.apiKey ? `· ${maskKey(p.apiKey)}` : ''}
              </small>
            </button>
            <button className="btn ghost sm" onClick={() => edit(p)}>编辑</button>
            <button className="btn ghost sm danger" onClick={() => store.remove(p.id)} aria-label={`删除 ${p.name}`}>删除</button>
          </li>
        ))}
        {!settings.providers.length && <li className="empty">尚未配置模型，请先添加一个。</li>}
      </ul>

      {!draft && (
        <button className="btn" onClick={() => { setErrors([]); setDraft(emptyDraft()); }}>
          + 添加模型
        </button>
      )}

      {draft && (
        <form className="form" onSubmit={(e) => { e.preventDefault(); save(); }}>
          {!draft.id && (
            <label>
              预设
              <select aria-label="预设" defaultValue="openai" onChange={(e) => applyPreset(e.target.value)}>
                {PROVIDER_PRESETS.map((p) => <option key={p.id} value={p.id}>{p.label}</option>)}
              </select>
            </label>
          )}
          <label>
            名称
            <input aria-label="名称" value={draft.name} onChange={(e) => set('name', e.target.value)} />
          </label>
          <label>
            协议类型
            <select aria-label="协议类型" value={draft.kind} onChange={(e) => set('kind', e.target.value as ProviderKind)}>
              {(Object.keys(PROVIDER_KIND_LABELS) as ProviderKind[]).map((k) => (
                <option key={k} value={k}>{PROVIDER_KIND_LABELS[k]}</option>
              ))}
            </select>
          </label>
          <label>
            Base URL
            <input aria-label="Base URL" value={draft.baseUrl} onChange={(e) => set('baseUrl', e.target.value)} placeholder="https://..." />
          </label>
          <label>
            API Key
            <div className="row">
              <input
                aria-label="API Key"
                type={showKey ? 'text' : 'password'}
                value={draft.apiKey}
                autoComplete="off"
                onChange={(e) => set('apiKey', e.target.value)}
              />
              <button type="button" className="btn ghost sm" onClick={() => setShowKey(!showKey)}>{showKey ? '隐藏' : '显示'}</button>
            </div>
          </label>
          <label>
            模型 ID
            <input aria-label="模型 ID" value={draft.model} onChange={(e) => set('model', e.target.value)} />
          </label>
          <label>
            温度
            <input aria-label="温度" type="number" step="0.1" min="0" max="2" value={draft.temperature} onChange={(e) => set('temperature', e.target.value)} />
          </label>
          <label>
            系统提示词（可选）
            <textarea aria-label="系统提示词" rows={2} value={draft.systemPrompt} onChange={(e) => set('systemPrompt', e.target.value)} />
          </label>
          {errors.length > 0 && (
            <ul className="errors" role="alert">{errors.map((e) => <li key={e}>{e}</li>)}</ul>
          )}
          <div className="row end">
            <button type="button" className="btn ghost" onClick={() => setDraft(null)}>取消</button>
            <button type="submit" className="btn primary">保存</button>
          </div>
          <p className="hint">API Key 仅保存在本机浏览器存储中，不会被打包或上传到除所选模型服务外的任何地方。</p>
        </form>
      )}
    </section>
  );
}
