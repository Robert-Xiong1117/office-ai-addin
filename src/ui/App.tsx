import { useMemo, useState } from 'react';
import { DocumentAssistant } from '../core/assistant';
import { ChatController, type ResolvedConnector } from '../core/chat';
import { ConversationStore } from '../core/conversations';
import type { HostInfo } from '../office/detect';
import { MockDocumentAdapter } from '../office/mock';
import type { OfficeDocumentAdapter } from '../office/types';
import { isEnabled, type ProviderConfigStore } from '../providers/configStore';
import { fetchForConnector } from '../providers/proxy';
import { defaultRegistry, type ProviderRegistry } from '../providers/registry';
import type { FetchLike } from '../providers/types';
import { ChatPanel } from './components/ChatPanel';
import { ConnectorPanel } from './components/ConnectorPanel';
import { HostBadge } from './components/HostBadge';
import { HostDiagnostics } from './components/HostDiagnostics';
import { MockDocumentPanel } from './components/MockDocumentPanel';
import { useProviderSettings } from './hooks';

export interface AppProps {
  adapter: OfficeDocumentAdapter;
  hostInfo: HostInfo;
  store: ProviderConfigStore;
  conversations?: ConversationStore;
  registry?: ProviderRegistry;
  /** Injected in tests to stub network calls (wrapped by the proxy fetch for proxy-mode connectors). */
  fetchImpl?: FetchLike;
}

/** Build the provider for the store's active connector, routed directly or via the local proxy. */
export function resolveActiveConnector(store: ProviderConfigStore, registry: ProviderRegistry, fetchImpl?: FetchLike): ResolvedConnector | undefined {
  const config = store.getActive();
  if (!config || !isEnabled(config)) return undefined;
  const provider = registry.create(config, fetchForConnector(config, store.getSettings().proxyUrl, fetchImpl));
  return { config, provider };
}

export function App({ adapter, hostInfo, store, conversations, registry = defaultRegistry, fetchImpl }: AppProps) {
  const settings = useProviderSettings(store);
  const [view, setView] = useState<'chat' | 'connectors' | 'diagnostics'>(() =>
    settings.providers.length === 0 ? 'connectors' : 'chat',
  );

  const controller = useMemo(() => {
    const assistant = new DocumentAssistant(adapter, () => resolveActiveConnector(store, registry, fetchImpl)?.provider);
    return new ChatController({
      store: conversations ?? new ConversationStore(),
      assistant,
      resolveConnector: () => resolveActiveConnector(store, registry, fetchImpl),
    });
  }, [adapter, store, conversations, registry, fetchImpl]);

  const enabled = settings.providers.filter(isEnabled);
  const active = enabled.find((p) => p.id === settings.activeId);
  const modelOptions = active ? [...new Set([active.model, ...(active.models ?? [])].filter(Boolean))] : [];

  return (
    <div className="app">
      <header className="topbar">
        {enabled.length ? (
          <div className="switcher">
            <select
              className="connector-select"
              aria-label="当前连接器"
              title={active ? `当前连接器：${active.name}` : '选择连接器'}
              value={active?.id ?? ''}
              onChange={(e) => e.target.value && store.setActive(e.target.value)}
            >
              {!active && <option value="">选择连接器</option>}
              {enabled.map((p) => (
                <option key={p.id} value={p.id} title={p.name}>
                  {p.name}
                </option>
              ))}
            </select>
            <select
              className="model-select"
              aria-label="当前模型"
              title={active?.model ? `当前模型：${active.model}` : '当前模型'}
              value={active?.model ?? ''}
              disabled={!active}
              onChange={(e) => active && store.setModel(active.id, e.target.value)}
            >
              {modelOptions.map((m) => (
                <option key={m} value={m} title={m}>
                  {m}
                </option>
              ))}
            </select>
          </div>
        ) : (
          <button type="button" className="btn sm grow" onClick={() => setView('connectors')}>
            添加模型连接器
          </button>
        )}
        <HostBadge info={hostInfo} />
        <button
          type="button"
          className={`btn ghost icon ${view === 'diagnostics' ? 'on' : ''}`}
          aria-label="宿主诊断"
          aria-pressed={view === 'diagnostics'}
          title="宿主诊断"
          onClick={() => setView(view === 'diagnostics' ? 'chat' : 'diagnostics')}
        >
          ⓘ
        </button>
        <button
          type="button"
          className={`btn ghost icon ${view === 'connectors' ? 'on' : ''}`}
          aria-label="连接器"
          title="模型连接器"
          onClick={() => setView(view === 'connectors' ? 'chat' : 'connectors')}
        >
          ⚙
        </button>
      </header>

      <main className="content">
        {view === 'connectors' ? (
          <ConnectorPanel store={store} settings={settings} fetchImpl={fetchImpl} onClose={() => setView('chat')} />
        ) : view === 'diagnostics' ? (
          <HostDiagnostics
            hostInfo={hostInfo}
            adapter={adapter}
            settings={settings}
            fetchImpl={fetchImpl}
            onClose={() => setView('chat')}
          />
        ) : (
          <ChatPanel controller={controller} hasConnector={!!active} onOpenConnectors={() => setView('connectors')} />
        )}
        {adapter instanceof MockDocumentAdapter && <MockDocumentPanel adapter={adapter} />}
      </main>
    </div>
  );
}
