import { useMemo, useRef, useState } from 'react';
import { validateProviderConfig } from '../../providers/configStore';
import { ERROR_KIND_LABELS, fetchModels, testConnection, type ModelInfo, type TestConnectionResult } from '../../providers/connectivity';
import { PROVIDER_KIND_LABELS, PROVIDER_PRESETS, findPreset } from '../../providers/presets';
import { fetchForConnector } from '../../providers/proxy';
import type { ConnectionMode, FetchLike, ProviderConfig, ProviderKind } from '../../providers/types';

export type ConnectorDraft = {
  id?: string;
  presetId?: string;
  name: string;
  kind: ProviderKind;
  baseUrl: string;
  apiKey: string;
  ephemeralKey: boolean;
  model: string;
  models: string[];
  connectionMode: ConnectionMode;
  temperature: string;
  maxTokens: string;
  systemPrompt: string;
  enabled: boolean;
};

export function draftFromPreset(presetId = PROVIDER_PRESETS[0].id): ConnectorDraft {
  const p = findPreset(presetId) ?? PROVIDER_PRESETS[0];
  return {
    presetId: p.id,
    name: p.label,
    kind: p.kind,
    baseUrl: p.baseUrl,
    apiKey: '',
    ephemeralKey: false,
    model: p.defaultModel,
    models: [],
    connectionMode: p.connectionMode ?? 'direct',
    temperature: '0.7',
    maxTokens: '',
    systemPrompt: '',
    enabled: true,
  };
}

export function draftFromConfig(c: ProviderConfig): ConnectorDraft {
  return {
    id: c.id,
    presetId: c.presetId,
    name: c.name,
    kind: c.kind,
    baseUrl: c.baseUrl,
    apiKey: c.apiKey,
    ephemeralKey: c.ephemeralKey === true,
    model: c.model,
    models: c.models ?? [],
    connectionMode: c.connectionMode ?? 'direct',
    temperature: c.temperature?.toString() ?? '',
    maxTokens: c.maxTokens?.toString() ?? '',
    systemPrompt: c.systemPrompt ?? '',
    enabled: c.enabled !== false,
  };
}

export function configFromDraft(d: ConnectorDraft): Omit<ProviderConfig, 'id'> & { id?: string } {
  const model = d.model.trim();
  return {
    id: d.id,
    presetId: d.presetId,
    name: d.name.trim(),
    kind: d.kind,
    baseUrl: d.baseUrl.trim(),
    apiKey: d.apiKey.trim(),
    ephemeralKey: d.ephemeralKey,
    model,
    models: [...new Set([...d.models, model].filter(Boolean))],
    connectionMode: d.connectionMode,
    temperature: d.temperature.trim() === '' ? undefined : Number(d.temperature),
    maxTokens: d.maxTokens.trim() === '' ? undefined : Number(d.maxTokens),
    systemPrompt: d.systemPrompt.trim() || undefined,
    enabled: d.enabled,
  };
}

/** Searchable model list: click a model to make it the default. */
export function ModelPicker({ models, value, onPick }: { models: ModelInfo[]; value: string; onPick: (id: string) => void }) {
  const [filter, setFilter] = useState('');
  const shown = useMemo(() => {
    const q = filter.trim().toLowerCase();
    return q ? models.filter((m) => m.id.toLowerCase().includes(q) || m.label?.toLowerCase().includes(q)) : models;
  }, [models, filter]);
  return (
    <div className="model-picker">
      <input aria-label="筛选模型" placeholder={`筛选 ${models.length} 个模型…`} value={filter} onChange={(e) => setFilter(e.target.value)} />
      <ul role="listbox" aria-label="可用模型">
        {shown.slice(0, 200).map((m) => (
          <li key={m.id}>
            <button type="button" role="option" aria-selected={m.id === value} className={m.id === value ? 'selected' : ''} onClick={() => onPick(m.id)} title={m.label}>
              {m.id}
              {m.label && <small className="muted"> {m.label}</small>}
            </button>
          </li>
        ))}
        {!shown.length && <li className="muted empty">无匹配模型，可直接在上方输入模型 ID</li>}
      </ul>
    </div>
  );
}

export function TestResultLine({ result }: { result: TestConnectionResult }) {
  if (result.ok) {
    return (
      <div className="test-result ok" role="status">
        ✓ {result.message}
        {result.warning && <div className="warn">⚠ {result.warning}</div>}
      </div>
    );
  }
  return (
    <div className="test-result error" role="alert">
      ✗ {ERROR_KIND_LABELS[result.kind]}：{result.message}
      {result.hint && <div className="hint">{result.hint}</div>}
    </div>
  );
}

interface Props {
  initial: ConnectorDraft;
  proxyUrl: string;
  fetchImpl?: FetchLike;
  onSave: (config: Omit<ProviderConfig, 'id'> & { id?: string }, test?: TestConnectionResult) => void;
  onCancel: () => void;
}

export function ConnectorEditor({ initial, proxyUrl, fetchImpl, onSave, onCancel }: Props) {
  const [draft, setDraft] = useState<ConnectorDraft>(initial);
  const [errors, setErrors] = useState<string[]>([]);
  const [showKey, setShowKey] = useState(false);
  const [testing, setTesting] = useState<'test' | 'models' | null>(null);
  const [test, setTest] = useState<TestConnectionResult | null>(null);
  const [fetched, setFetched] = useState<ModelInfo[] | null>(null);
  const preset = findPreset(draft.presetId);
  const revision = useRef(0);

  const set = <K extends keyof ConnectorDraft>(k: K, v: ConnectorDraft[K]) => {
    revision.current++;
    setTest(null);
    if (['baseUrl', 'apiKey', 'kind', 'connectionMode'].includes(k)) setFetched(null);
    setDraft((d) => ({ ...d, [k]: v, ...(k === 'kind' && findPreset(d.presetId)?.kind !== v ? { presetId: undefined } : {}) }));
  };

  const candidate = () => ({ ...configFromDraft(draft), id: draft.id ?? 'draft' }) as ProviderConfig;
  const probeFetch = () => fetchForConnector(draft, proxyUrl, fetchImpl);

  const runTest = async () => {
    const startedRevision = revision.current;
    setTesting('test');
    setTest(null);
    try {
      const result = await testConnection(candidate(), { fetchImpl: probeFetch() });
      if (revision.current === startedRevision) setTest(result);
    } finally {
      setTesting(null);
    }
  };

  const loadModels = async () => {
    const startedRevision = revision.current;
    setTesting('models');
    setTest(null);
    try {
      const r = await fetchModels(candidate(), { fetchImpl: probeFetch() });
      if (revision.current !== startedRevision) return;
      if (r.ok) {
        setFetched(r.models);
        set('models', r.models.map((m) => m.id));
      } else {
        setTest(r);
      }
    } finally {
      setTesting(null);
    }
  };

  const save = () => {
    const config = configFromDraft(draft);
    const v = validateProviderConfig(config);
    if (!v.ok) {
      setErrors(v.errors);
      return;
    }
    onSave(config, test ?? undefined);
  };

  const suggestProxy = test && !test.ok && (test.kind === 'cors' || test.kind === 'network') && draft.connectionMode === 'direct';

  return (
    <form
      className="form connector-editor"
      aria-label={draft.id ? '编辑连接器' : '新增连接器'}
      onSubmit={(e) => {
        e.preventDefault();
        save();
      }}
    >
      <h2>{draft.id ? '编辑连接器' : '新增连接器'}</h2>
      {!draft.id && (
        <label>
          预设
          <select
            aria-label="预设"
            value={draft.presetId}
            onChange={(e) => {
              revision.current++;
              setDraft({ ...draftFromPreset(e.target.value), apiKey: draft.apiKey, ephemeralKey: draft.ephemeralKey });
              setFetched(null);
              setTest(null);
              setErrors([]);
            }}
          >
            {PROVIDER_PRESETS.map((p) => (
              <option key={p.id} value={p.id}>
                {p.label}
              </option>
            ))}
          </select>
        </label>
      )}
      {preset?.hint && <p className="hint">{preset.hint}</p>}
      <label>
        名称
        <input aria-label="名称" value={draft.name} onChange={(e) => set('name', e.target.value)} />
      </label>
      <label>
        协议类型
        <select aria-label="协议类型" value={draft.kind} onChange={(e) => set('kind', e.target.value as ProviderKind)}>
          {(Object.keys(PROVIDER_KIND_LABELS) as ProviderKind[]).map((k) => (
            <option key={k} value={k}>
              {PROVIDER_KIND_LABELS[k]}
            </option>
          ))}
        </select>
      </label>
      <label>
        Base URL
        <input aria-label="Base URL" value={draft.baseUrl} onChange={(e) => set('baseUrl', e.target.value)} placeholder="https://..." />
      </label>
      <label>
        API Key{preset && !preset.requiresKey ? '（可选）' : ''}
        <div className="row">
          <input
            aria-label="API Key"
            type={showKey ? 'text' : 'password'}
            value={draft.apiKey}
            autoComplete="off"
            spellCheck={false}
            onChange={(e) => set('apiKey', e.target.value)}
          />
          <button type="button" className="btn ghost sm" onClick={() => setShowKey(!showKey)}>
            {showKey ? '隐藏' : '显示'}
          </button>
        </div>
      </label>
      <label className="inline">
        <input type="checkbox" checked={draft.ephemeralKey} onChange={(e) => set('ephemeralKey', e.target.checked)} />
        仅本次会话保存密钥
      </label>
      <p className="hint">开启后密钥仅保存在内存，刷新或关闭页面后清除；默认关闭，密钥将明文保存在本机浏览器存储中。</p>
      <fieldset className="mode">
        <legend>连接模式</legend>
        <label className="inline">
          <input type="radio" name="mode" aria-label="直连" checked={draft.connectionMode === 'direct'} onChange={() => set('connectionMode', 'direct')} />
          直连
        </label>
        <label className="inline">
          <input type="radio" name="mode" aria-label="经本地代理" checked={draft.connectionMode === 'proxy'} onChange={() => set('connectionMode', 'proxy')} />
          经本地代理
        </label>
      </fieldset>
      <label>
        默认模型
        <div className="row">
          <input aria-label="模型 ID" value={draft.model} onChange={(e) => set('model', e.target.value)} placeholder="手动输入或拉取后选择" />
          <button type="button" className="btn sm" disabled={!!testing} onClick={() => void loadModels()}>
            {testing === 'models' ? '拉取中…' : '拉取模型'}
          </button>
        </div>
      </label>
      {fetched && <ModelPicker models={fetched} value={draft.model} onPick={(id) => set('model', id)} />}
      <div className="row two">
        <label>
          温度
          <input aria-label="温度" type="number" step="0.1" min="0" max="2" value={draft.temperature} onChange={(e) => set('temperature', e.target.value)} />
        </label>
        <label>
          最大输出 Token
          <input aria-label="最大输出 Token" type="number" min="1" step="1" value={draft.maxTokens} onChange={(e) => set('maxTokens', e.target.value)} placeholder="默认" />
        </label>
      </div>
      <label>
        系统提示词（可选）
        <textarea aria-label="系统提示词" rows={2} value={draft.systemPrompt} onChange={(e) => set('systemPrompt', e.target.value)} />
      </label>

      {test && <TestResultLine result={test} />}
      {suggestProxy && (
        <button type="button" className="btn sm" onClick={() => set('connectionMode', 'proxy')}>
          切换为本地代理
        </button>
      )}
      {errors.length > 0 && (
        <ul className="errors" role="alert">
          {errors.map((e) => (
            <li key={e}>{e}</li>
          ))}
        </ul>
      )}
      <div className="row end">
        <button type="button" className="btn ghost" disabled={!!testing} onClick={() => void runTest()}>
          {testing === 'test' ? '测试中…' : '测试连接'}
        </button>
        <button type="button" className="btn ghost" onClick={onCancel}>
          取消
        </button>
        <button type="submit" className="btn primary">
          保存
        </button>
      </div>
      <p className="hint">API Key 按上述选项保存在本机；经本地代理时只转发到你填写的地址，代理不会记录 Key。</p>
    </form>
  );
}
