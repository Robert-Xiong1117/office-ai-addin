import { StrictMode, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { ConversationStore } from '../core/conversations';
import { createMockHost, initDocumentAdapter, mockHostOf, syncMockHostUrl, type HostInfo, type MockHostKind } from '../office/detect';
import type { OfficeDocumentAdapter } from '../office/types';
import { ProviderConfigStore } from '../providers/configStore';
import { App } from './App';
import './styles.css';

type Session = { info: HostInfo; adapter: OfficeDocumentAdapter };

/** Owns the active adapter so the browser mock can switch hosts without a reload (each mock keeps its state). */
function Root({ initial, store, conversations }: { initial: Session; store: ProviderConfigStore; conversations: ConversationStore }) {
  const [session, setSession] = useState(initial);
  const [cache] = useState(() => new Map<MockHostKind, Session>());
  const kind = mockHostOf(session.adapter);
  if (kind && !cache.has(kind)) cache.set(kind, session);
  const switchHost = (next: MockHostKind) => {
    const target = cache.get(next) ?? createMockHost(next);
    cache.set(next, target);
    setSession(target);
    syncMockHostUrl(next);
  };
  return (
    <App
      key={kind ?? 'live'}
      adapter={session.adapter}
      hostInfo={session.info}
      store={store}
      conversations={conversations}
      onSwitchMockHost={kind ? switchHost : undefined}
    />
  );
}

async function bootstrap() {
  const root = createRoot(document.getElementById('root')!);
  root.render(<div className="boot">正在连接 Office…</div>);
  const initial = await initDocumentAdapter();
  const store = new ProviderConfigStore();
  const conversations = new ConversationStore();
  root.render(
    <StrictMode>
      <Root initial={initial} store={store} conversations={conversations} />
    </StrictMode>,
  );
}

void bootstrap();
