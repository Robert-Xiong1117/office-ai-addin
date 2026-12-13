import type { ProviderConfig, ProviderKind } from './types';

/** Key/value persistence abstraction so the store works with localStorage, Office roaming settings or memory. */
export interface KeyValueStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

export class MemoryStorage implements KeyValueStorage {
  private map = new Map<string, string>();
  getItem(key: string) {
    return this.map.has(key) ? this.map.get(key)! : null;
  }
  setItem(key: string, value: string) {
    this.map.set(key, value);
  }
  removeItem(key: string) {
    this.map.delete(key);
  }
}

export function getDefaultStorage(): KeyValueStorage {
  try {
    if (typeof localStorage !== 'undefined') {
      const probe = '__office_ai_probe__';
      localStorage.setItem(probe, '1');
      localStorage.removeItem(probe);
      return localStorage;
    }
  } catch {
    /* storage disabled (e.g. some sandboxed webviews) */
  }
  return new MemoryStorage();
}

export interface ProviderSettings {
  version: 1;
  providers: ProviderConfig[];
  activeId: string | null;
}

export const STORAGE_KEY = 'office-ai-addin.providers.v1';
const VALID_KINDS: ProviderKind[] = ['openai-compatible', 'anthropic', 'gemini'];

export type ConfigListener = (settings: ProviderSettings) => void;

export function newProviderId(): string {
  const c = globalThis.crypto as Crypto | undefined;
  if (c?.randomUUID) return c.randomUUID();
  return `p_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`;
}

export interface ValidationResult {
  ok: boolean;
  errors: string[];
}

export function validateProviderConfig(c: Partial<ProviderConfig>, opts: { requireKey?: boolean } = {}): ValidationResult {
  const errors: string[] = [];
  if (!c.name?.trim()) errors.push('名称不能为空');
  if (!c.kind || !VALID_KINDS.includes(c.kind)) errors.push('不支持的协议类型');
  if (!c.baseUrl?.trim()) errors.push('Base URL 不能为空');
  else if (!/^https?:\/\//i.test(c.baseUrl.trim())) errors.push('Base URL 需以 http:// 或 https:// 开头');
  if (!c.model?.trim()) errors.push('模型 ID 不能为空');
  const requireKey = opts.requireKey ?? (c.kind === 'anthropic' || c.kind === 'gemini');
  if (requireKey && !c.apiKey?.trim()) errors.push('API Key 不能为空');
  if (c.temperature !== undefined && (Number.isNaN(c.temperature) || c.temperature < 0 || c.temperature > 2)) {
    errors.push('温度需在 0–2 之间');
  }
  return { ok: errors.length === 0, errors };
}

/**
 * Persists provider configurations locally. Keys stay on the user's machine;
 * nothing is ever bundled into the build.
 */
export class ProviderConfigStore {
  private settings: ProviderSettings;
  private listeners = new Set<ConfigListener>();

  constructor(private readonly storage: KeyValueStorage = getDefaultStorage()) {
    this.settings = this.load();
  }

  private load(): ProviderSettings {
    const raw = this.storage.getItem(STORAGE_KEY);
    if (!raw) return { version: 1, providers: [], activeId: null };
    try {
      const parsed = JSON.parse(raw) as Partial<ProviderSettings>;
      const providers = Array.isArray(parsed.providers)
        ? parsed.providers.filter((p): p is ProviderConfig => !!p && typeof p.id === 'string' && VALID_KINDS.includes(p.kind))
        : [];
      const activeId = providers.some((p) => p.id === parsed.activeId) ? parsed.activeId! : (providers[0]?.id ?? null);
      return { version: 1, providers, activeId };
    } catch {
      return { version: 1, providers: [], activeId: null };
    }
  }

  private persist() {
    this.storage.setItem(STORAGE_KEY, JSON.stringify(this.settings));
    const snapshot = this.getSettings();
    for (const l of this.listeners) l(snapshot);
  }

  subscribe(listener: ConfigListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  getSettings(): ProviderSettings {
    return { ...this.settings, providers: this.settings.providers.map((p) => ({ ...p })) };
  }

  list(): ProviderConfig[] {
    return this.getSettings().providers;
  }

  get(id: string): ProviderConfig | undefined {
    const p = this.settings.providers.find((x) => x.id === id);
    return p ? { ...p } : undefined;
  }

  getActive(): ProviderConfig | undefined {
    return this.settings.activeId ? this.get(this.settings.activeId) : undefined;
  }

  /** Insert or update. Returns the stored config (with an id assigned). */
  upsert(input: Omit<ProviderConfig, 'id'> & { id?: string }): ProviderConfig {
    const config: ProviderConfig = { ...input, id: input.id || newProviderId() };
    const idx = this.settings.providers.findIndex((p) => p.id === config.id);
    if (idx >= 0) this.settings.providers[idx] = config;
    else this.settings.providers.push(config);
    if (!this.settings.activeId) this.settings.activeId = config.id;
    this.persist();
    return { ...config };
  }

  remove(id: string): void {
    this.settings.providers = this.settings.providers.filter((p) => p.id !== id);
    if (this.settings.activeId === id) this.settings.activeId = this.settings.providers[0]?.id ?? null;
    this.persist();
  }

  setActive(id: string): void {
    if (!this.settings.providers.some((p) => p.id === id)) throw new Error(`No provider with id ${id}`);
    this.settings.activeId = id;
    this.persist();
  }

  clear(): void {
    this.settings = { version: 1, providers: [], activeId: null };
    this.storage.removeItem(STORAGE_KEY);
    for (const l of this.listeners) l(this.getSettings());
  }
}

/** Mask a secret for display: `sk-a…9xYz`. */
export function maskKey(key: string): string {
  if (!key) return '';
  if (key.length <= 8) return '•'.repeat(key.length);
  return `${key.slice(0, 4)}…${key.slice(-4)}`;
}
