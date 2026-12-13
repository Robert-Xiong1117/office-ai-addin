import { useState } from 'react';
import { isEnabled, maskKey, type ProviderConfigStore, type ProviderSettings } from '../../providers/configStore';
import { ERROR_KIND_LABELS, fetchModels, testConnection } from '../../providers/connectivity';
import { PROVIDER_KIND_LABELS, findPreset } from '../../providers/presets';
import { checkProxyHealth, fetchForConnector, type ProxyHealth } from '../../providers/proxy';
import type { ConnectorStatus, FetchLike, ProviderConfig } from '../../providers/types';
import { ConnectorEditor, draftFromConfig, draftFromPreset, ModelPicker, type ConnectorDraft } from './ConnectorEditor';

interface Props {
  store: ProviderConfigStore;
  settings: ProviderSettings;
  fetchImpl?: FetchLike;
  onClose: () => void;
}

const STATE_LABEL: Record<ConnectorStatus['state'], string> = { ok: '已连接', error: '异常', untested: '未测试' };

function statusText(s: ConnectorStatus): string {
  if (s.state === 'ok') return `已连接${s.latencyMs !== undefined ? ` · ${s.latencyMs} ms` : ''}${s.message ? ` · ${s.message}` : ''}`;
  if (s.state === 'error') return `${s.errorKind ? ERROR_KIND_LABELS[s.errorKind] : '异常'}${s.message ? `：${s.message}` : ''}`;
  return '未测试';
}

function ProxySettings({ store, settings, fetchImpl }: { store: ProviderConfigStore; settings: ProviderSettings; fetchImpl?: FetchLike }) {
  const [url, setUrl] = useState(settings.proxyUrl);
  const [health, setHealth] = useState<ProxyHealth | null>(null);
  const [checking, setChecking] = useState(false);
  const usedBy = settings.providers.filter((p) => p.connectionMode === 'proxy').length;
  return (
    <details className="proxy-settings" open={usedBy > 0 || undefined}>
      <summary>
        本地 CORS 代理 <small className="muted">（{usedBy} 个连接器使用）</small>
      </summary>
      <p className="hint">
        直连被浏览器跨域（CORS）拦截时，在终端运行 <code>npm run proxy</code>，再把连接器切换为「经本地代理」。代理仅监听本机，不记录 Key。
      </p>
      <div className="row">
        <input aria-label="本地代理地址" value={url} onChange={(e) => setUrl(e.target.value)} onBlur={() => url !== settings.proxyUrl && store.setProxyUrl(url)} />
        <button
          type="button"
          className="btn sm"
          disabled={checking}
          onClick={async () => {
            store.setProxyUrl(url);
            setChecking(true);
            setHealth(await checkProxyHealth(url.trim() || settings.proxyUrl, fetchImpl));
            setChecking(false);
          }}
        >
          {checking ? '检测中…' : '检测代理'}
        </button>
      </div>
      {health && (
        <div className={`test-result ${health.ok ? 'ok' : 'error'}`} role={health.ok ? 'status' : 'alert'}>
          {health.ok ? '✓ ' : '✗ '}
          {health.message}
        </div>
      )}
    </details>
  );
}

function ConnectorCard({
  config,
  status,
  active,
  store,
  proxyUrl,
  fetchImpl,
  onEdit,
}: {
  config: ProviderConfig;
  status: ConnectorStatus;
  active: boolean;
  store: ProviderConfigStore;
  proxyUrl: string;
  fetchImpl?: FetchLike;
  onEdit: () => void;
}) {
  const [busy, setBusy] = useState<'test' | 'models' | null>(null);
  const [confirmDelete, setConfirmDelete] = useState(false);
  const [picker, setPicker] = useState(false);
  const [modelMsg, setModelMsg] = useState<string | null>(null);
  const enabled = isEnabled(config);
  const proxy = config.connectionMode === 'proxy';
  const preset = findPreset(config.presetId);
  const probe = () => ({ fetchImpl: fetchForConnector(config, proxyUrl, fetchImpl) });

  const runTest = async () => {
    setBusy('test');
    const r = await testConnection(config, probe());
    store.setStatus(
      config.id,
      r.ok
        ? { state: 'ok', latencyMs: r.latencyMs, message: r.warning, testedAt: Date.now() }
        : { state: 'error', latencyMs: r.latencyMs, errorKind: r.kind, message: [r.message, r.hint].filter(Boolean).join(' '), testedAt: Date.now() },
    );
    setBusy(null);
  };

  const loadModels = async () => {
    setBusy('models');
    setModelMsg(null);
    const r = await fetchModels(config, probe());
    if (r.ok) {
      store.setModels(config.id, r.models.map((m) => m.id));
      store.setStatus(config.id, { state: 'ok', latencyMs: r.latencyMs, testedAt: Date.now() });
      setModelMsg(`已拉取 ${r.models.length} 个模型`);
      setPicker(r.models.length > 0);
    } else {
      store.setStatus(config.id, { state: 'error', errorKind: r.kind, message: [r.message, r.hint].filter(Boolean).join(' '), latencyMs: r.latencyMs, testedAt: Date.now() });
    }
    setBusy(null);
  };

  const showProxyHint = status.state === 'error' && !proxy && (status.errorKind === 'cors' || status.errorKind === 'network');

  return (
    <article className={`connector-card ${active ? 'active' : ''} ${enabled ? '' : 'disabled'}`} aria-label={`连接器 ${config.name}`}>
      <header>
        <span className={`status-dot ${status.state}`} title={STATE_LABEL[status.state]} />
        <strong className="grow ellipsis" title={config.name}>
          {config.name}
        </strong>
        {active && <span className="badge badge-current">当前</span>}
        <span className={`badge ${proxy ? 'badge-proxy' : 'badge-direct'}`}>{proxy ? '代理' : '直连'}</span>
        {!enabled && <span className="badge badge-disabled">已禁用</span>}
        <label className="switch" title={enabled ? '已启用' : '已禁用'}>
          <input type="checkbox" aria-label={`启用 ${config.name}`} checked={enabled} onChange={(e) => store.setEnabled(config.id, e.target.checked)} />
        </label>
      </header>
      <div className="card-meta muted">
        {preset?.kind === config.kind ? preset.label : PROVIDER_KIND_LABELS[config.kind]} · <span className="mono">{config.model || '未设置模型'}</span>
        {config.apiKey ? ` · ${maskKey(config.apiKey)}` : ''}
      </div>
      <div className={`card-status ${status.state}`} data-testid="connector-status">
        {statusText(status)}
      </div>
      {showProxyHint && (
        <div className="proxy-hint">
          直连受阻？
          <button type="button" className="link" onClick={() => store.upsert({ ...config, connectionMode: 'proxy' })}>
            切换为本地代理
          </button>
        </div>
      )}
      {modelMsg && <div className="muted small">{modelMsg}</div>}
      {picker && config.models?.length ? (
        <ModelPicker
          models={config.models.map((id) => ({ id }))}
          value={config.model}
          onPick={(id) => {
            store.setModel(config.id, id);
            setPicker(false);
          }}
        />
      ) : null}
      <div className="card-actions">
        <button type="button" className="btn sm" disabled={!!busy} onClick={() => void runTest()}>
          {busy === 'test' ? '测试中…' : '测试连接'}
        </button>
        <button type="button" className="btn sm" disabled={!!busy} onClick={() => void loadModels()}>
          {busy === 'models' ? '拉取中…' : '拉取模型'}
        </button>
        {!active &&
          (enabled ? (
            <button type="button" className="btn sm primary" onClick={() => store.setActive(config.id)}>
              设为当前
            </button>
          ) : (
            // A disabled connector is still actionable: one click re-enables it and makes it current.
            <button
              type="button"
              className="btn sm enable-activate"
              title={`启用「${config.name}」并设为当前连接器`}
              onClick={() => store.setActive(config.id)}
            >
              启用并设为当前
            </button>
          ))}
        <span className="card-actions-secondary">
          <button type="button" className="btn ghost sm" onClick={onEdit}>
            编辑
          </button>
          <button type="button" className="btn ghost sm" aria-label={`复制 ${config.name}`} onClick={() => store.duplicate(config.id)}>
            复制
          </button>
          {confirmDelete ? (
            <button type="button" className="btn sm danger" onClick={() => store.remove(config.id)}>
              确认删除
            </button>
          ) : (
            <button type="button" className="btn ghost sm danger" aria-label={`删除 ${config.name}`} onClick={() => setConfirmDelete(true)}>
              删除
            </button>
          )}
        </span>
      </div>
    </article>
  );
}

/** Card-based connector manager: status, test, fetch models, enable/disable, duplicate, proxy settings. */
export function ConnectorPanel({ store, settings, fetchImpl, onClose }: Props) {
  const [editing, setEditing] = useState<ConnectorDraft | null>(() => (settings.providers.length ? null : draftFromPreset()));

  if (editing) {
    return (
      <section className="panel connectors" aria-label="连接器管理">
        <ConnectorEditor
          key={editing.id ?? 'new'}
          initial={editing}
          proxyUrl={settings.proxyUrl}
          fetchImpl={fetchImpl}
          onCancel={() => setEditing(null)}
          onSave={(config, test) => {
            const saved = store.upsert(config);
            if (test) {
              store.setStatus(
                saved.id,
                test.ok
                  ? { state: 'ok', latencyMs: test.latencyMs, message: test.warning, testedAt: Date.now() }
                  : { state: 'error', errorKind: test.kind, message: test.message, latencyMs: test.latencyMs, testedAt: Date.now() },
              );
            }
            if (isEnabled(saved) && (!settings.activeId || !editing.id)) store.setActive(saved.id);
            setEditing(null);
          }}
        />
      </section>
    );
  }

  return (
    <section className="panel connectors" aria-label="连接器管理">
      <div className="panel-head">
        <h2>模型连接器</h2>
        <button type="button" className="btn ghost" onClick={onClose}>
          完成
        </button>
      </div>
      <ProxySettings store={store} settings={settings} fetchImpl={fetchImpl} />
      <div className="connector-list">
        {settings.providers.map((p) => (
          <ConnectorCard
            key={p.id}
            config={p}
            status={settings.statuses[p.id] ?? { state: 'untested' }}
            active={p.id === settings.activeId}
            store={store}
            proxyUrl={settings.proxyUrl}
            fetchImpl={fetchImpl}
            onEdit={() => setEditing(draftFromConfig(p))}
          />
        ))}
        {!settings.providers.length && <p className="muted empty">尚未配置连接器。</p>}
      </div>
      <button type="button" className="btn" onClick={() => setEditing(draftFromPreset())}>
        + 添加连接器
      </button>
    </section>
  );
}
