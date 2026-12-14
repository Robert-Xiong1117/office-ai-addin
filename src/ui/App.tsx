import { useMemo, useState } from 'react';
import { DocumentAssistant } from '../core/assistant';
import { ChatController, type ResolvedConnector } from '../core/chat';
import { ConversationStore } from '../core/conversations';
import { collectProviderSecrets } from '../core/exportConversation';
import { mockHostOf, type HostInfo, type MockHostKind } from '../office/detect';
import { MockDocumentAdapter } from '../office/mock';
import { MockExcelDocumentAdapter } from '../office/mockExcel';
import { MockExcelPanel } from './components/MockExcelPanel';
import { MockHostSwitcher } from './components/MockHostSwitcher';
import { MockPowerPointPanel } from './components/MockPowerPointPanel';
import { MockPowerPointDocumentAdapter } from '../office/mockPowerPoint';
import type { OfficeDocumentAdapter } from '../office/types';
import { isEnabled, type ProviderConfigStore } from '../providers/configStore';
import { fetchForConnector } from '../providers/proxy';
import { defaultRegistry, type ProviderRegistry } from '../providers/registry';
import type { FetchLike } from '../providers/types';
import { ChatPanel } from './components/ChatPanel';
import { ConnectorPanel } from './components/ConnectorPanel';
import { HostBadge } from './components/HostBadge';
import { HostDiagnostics } from './components/HostDiagnostics';
import { MapReducePanel } from './components/MapReducePanel';
import { MockDocumentPanel } from './components/MockDocumentPanel';
import { RevisionPanel } from './components/RevisionPanel';
import { useProviderSettings } from './hooks';

export interface AppProps {
  adapter: OfficeDocumentAdapter;
  hostInfo: HostInfo;
  store: ProviderConfigStore;
  conversations?: ConversationStore;
  registry?: ProviderRegistry;
  /** Injected in tests to stub network calls (wrapped by the proxy fetch for proxy-mode connectors). */
  fetchImpl?: FetchLike;
  /** Browser mock only: switch the simulated host (Word / Excel / PowerPoint). */
  onSwitchMockHost?: (kind: MockHostKind) => void;
}

/** Build the provider for the store's active connector, routed directly or via the local proxy. */
export function resolveActiveConnector(store: ProviderConfigStore, registry: ProviderRegistry, fetchImpl?: FetchLike): ResolvedConnector | undefined {
  const config = store.getActive();
  if (!config || !isEnabled(config)) return undefined;
  const provider = registry.create(config, fetchForConnector(config, store.getSettings().proxyUrl, fetchImpl));
  return { config, provider };
}

/** Full-pane views opened from the top bar icons (⚙ / ⓘ) hide the tool tabs; the rest are tool tabs. */
type View = 'chat' | 'connectors' | 'diagnostics' | 'mapreduce' | 'revisions';

const TOOL_TABS: Array<{ id: Exclude<View, 'connectors' | 'diagnostics'>; label: string; title: string }> = [
  { id: 'chat', label: '对话', title: '多轮对话' },
  { id: 'mapreduce', label: '长文汇总', title: '长文档跨分段 Map-Reduce 汇总' },
  { id: 'revisions', label: '修订审阅', title: '逐条查看 / 接受 / 拒绝文档修订' },
];

export function App({ adapter, hostInfo, store, conversations, registry = defaultRegistry, fetchImpl, onSwitchMockHost }: AppProps) {
  const mockHost = mockHostOf(adapter);
  const settings = useProviderSettings(store);
  const [view, setView] = useState<View>(() => (settings.providers.length === 0 ? 'connectors' : 'chat'));
  // The Map-Reduce panel stays mounted once opened so a running job survives tab switches.
  const [mapReduceMounted, setMapReduceMounted] = useState(false);
  const openView = (v: View) => {
    if (v === 'mapreduce') setMapReduceMounted(true);
    setView(v);
  };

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

      {mockHost && onSwitchMockHost && <MockHostSwitcher current={mockHost} onSwitch={onSwitchMockHost} />}

      {view !== 'connectors' && view !== 'diagnostics' && (
        <nav className="view-tabs" role="tablist" aria-label="功能视图">
          {TOOL_TABS.map((t) => (
            <button key={t.id} type="button" role="tab" aria-selected={view === t.id} title={t.title} onClick={() => openView(t.id)}>
              {t.label}
            </button>
          ))}
        </nav>
      )}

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
        ) : view === 'chat' ? (
          <ChatPanel
            controller={controller}
            hasConnector={!!active}
            onOpenConnectors={() => setView('connectors')}
            onOpenMapReduce={() => openView('mapreduce')}
            secrets={collectProviderSecrets(settings.providers)}
          />
        ) : view === 'revisions' ? (
          <RevisionPanel adapter={adapter} />
        ) : null}
        {mapReduceMounted && (
          <div className="tool-host" hidden={view !== 'mapreduce'}>
            <MapReducePanel
              document={adapter}
              store={controller.store}
              resolveConnector={() => resolveActiveConnector(store, registry, fetchImpl)}
              onOpenChat={() => setView('chat')}
              onOpenConnectors={() => setView('connectors')}
            />
          </div>
        )}
        {adapter instanceof MockDocumentAdapter && <MockDocumentPanel adapter={adapter} />}
        {adapter instanceof MockExcelDocumentAdapter && <MockExcelPanel adapter={adapter} />}
        {adapter instanceof MockPowerPointDocumentAdapter && <MockPowerPointPanel adapter={adapter} />}
      </main>
    </div>
  );
}
