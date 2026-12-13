import { useMemo, useRef, useState } from 'react';
import { DocumentAssistant } from '../core/assistant';
import type { HostInfo } from '../office/detect';
import { MockDocumentAdapter } from '../office/mock';
import type { OfficeDocumentAdapter } from '../office/types';
import type { ProviderConfigStore } from '../providers/configStore';
import { defaultRegistry, type ProviderRegistry } from '../providers/registry';
import type { AIProvider, FetchLike } from '../providers/types';
import { AssistantPanel } from './components/AssistantPanel';
import { HostBadge } from './components/HostBadge';
import { MockDocumentPanel } from './components/MockDocumentPanel';
import { SettingsPanel } from './components/SettingsPanel';
import { useProviderStore } from './useProviderStore';

export interface AppProps {
  adapter: OfficeDocumentAdapter;
  hostInfo: HostInfo;
  store: ProviderConfigStore;
  registry?: ProviderRegistry;
  /** Injected in tests to stub network calls. */
  fetchImpl?: FetchLike;
}

export function App({ adapter, hostInfo, store, registry = defaultRegistry, fetchImpl }: AppProps) {
  const { settings, activeProvider } = useProviderStore(store, registry, fetchImpl);
  const [showSettings, setShowSettings] = useState(() => settings.providers.length === 0);

  // The assistant reads the *current* provider lazily so switching models keeps chat history.
  const providerRef = useRef<AIProvider | undefined>(activeProvider);
  providerRef.current = activeProvider;
  const assistant = useMemo(() => new DocumentAssistant(adapter, () => providerRef.current), [adapter]);

  return (
    <div className="app">
      <header className="topbar">
        <select
          aria-label="当前模型"
          className="model-select"
          value={settings.activeId ?? ''}
          onChange={(e) => e.target.value && store.setActive(e.target.value)}
          disabled={!settings.providers.length}
        >
          {!settings.providers.length && <option value="">未配置模型</option>}
          {settings.providers.map((p) => (
            <option key={p.id} value={p.id}>
              {p.name} · {p.model}
            </option>
          ))}
        </select>
        <HostBadge info={hostInfo} />
        <button className="btn ghost icon" aria-label="设置" title="模型设置" onClick={() => setShowSettings(!showSettings)}>
          ⚙
        </button>
      </header>

      <main className="content">
        {showSettings ? (
          <SettingsPanel store={store} settings={settings} onClose={() => setShowSettings(false)} />
        ) : (
          <AssistantPanel assistant={assistant} hasProvider={!!activeProvider} onOpenSettings={() => setShowSettings(true)} />
        )}
        {adapter instanceof MockDocumentAdapter && <MockDocumentPanel adapter={adapter} />}
      </main>
    </div>
  );
}
