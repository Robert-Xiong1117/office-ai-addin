import { useCallback, useEffect, useState, useSyncExternalStore } from 'react';
import type { ConversationState, ConversationStore } from '../core/conversations';
import type { ProviderConfigStore, ProviderSettings } from '../providers/configStore';

/** Subscribe to the connector config store. */
export function useProviderSettings(store: ProviderConfigStore): ProviderSettings {
  const [settings, setSettings] = useState<ProviderSettings>(() => store.getSettings());
  useEffect(() => {
    setSettings(store.getSettings());
    return store.subscribe(setSettings);
  }, [store]);
  return settings;
}

/** Subscribe to the conversation store (snapshot identity changes on every update). */
export function useConversations(store: ConversationStore): ConversationState {
  const subscribe = useCallback((cb: () => void) => store.subscribe(cb), [store]);
  return useSyncExternalStore(subscribe, () => store.getState());
}

/** Copy text, falling back to a hidden textarea where the async clipboard API is blocked (Office WebViews). */
export async function copyText(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    /* fall through */
  }
  try {
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', '');
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    const ok = typeof document.execCommand === 'function' && document.execCommand('copy');
    ta.remove();
    return !!ok;
  } catch {
    return false;
  }
}

/** Transient "已复制" feedback for copy buttons. */
export function useCopyFeedback(timeoutMs = 1500) {
  const [copied, setCopied] = useState<boolean | null>(null);
  useEffect(() => {
    if (copied === null) return;
    const t = setTimeout(() => setCopied(null), timeoutMs);
    return () => clearTimeout(t);
  }, [copied, timeoutMs]);
  const copy = useCallback(async (text: string) => setCopied(await copyText(text)), []);
  return { copied, copy };
}
