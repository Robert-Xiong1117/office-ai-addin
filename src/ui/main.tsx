import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import { ConversationStore } from '../core/conversations';
import { initDocumentAdapter } from '../office/detect';
import { ProviderConfigStore } from '../providers/configStore';
import { App } from './App';
import './styles.css';

async function bootstrap() {
  const root = createRoot(document.getElementById('root')!);
  root.render(<div className="boot">正在连接 Office…</div>);
  const { info, adapter } = await initDocumentAdapter();
  const store = new ProviderConfigStore();
  const conversations = new ConversationStore();
  root.render(
    <StrictMode>
      <App adapter={adapter} hostInfo={info} store={store} conversations={conversations} />
    </StrictMode>,
  );
}

void bootstrap();
