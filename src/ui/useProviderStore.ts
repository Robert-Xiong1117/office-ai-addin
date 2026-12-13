import { useEffect, useMemo, useState } from 'react';
import { defaultRegistry, type ProviderRegistry } from '../providers/registry';
import type { ProviderConfigStore, ProviderSettings } from '../providers/configStore';
import type { AIProvider, FetchLike } from '../providers/types';

/** Subscribe React to the provider config store and expose the active provider instance. */
export function useProviderStore(store: ProviderConfigStore, registry: ProviderRegistry = defaultRegistry, fetchImpl?: FetchLike) {
  const [settings, setSettings] = useState<ProviderSettings>(() => store.getSettings());
  useEffect(() => store.subscribe(setSettings), [store]);

  const activeConfig = settings.providers.find((p) => p.id === settings.activeId);
  const activeProvider = useMemo<AIProvider | undefined>(
    () => (activeConfig ? registry.create(activeConfig, fetchImpl) : undefined),
    [activeConfig, registry, fetchImpl],
  );
  return { settings, activeConfig, activeProvider };
}
