import { kindRequiresKey } from './presets';
import { DEFAULT_PROXY_URL } from './proxy';
import type { ConnectorStatus, ProviderConfig, ProviderKind } from './types';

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
  /** Address of the local CORS proxy used by connectors in `proxy` mode. */
  proxyUrl: string;
  /** Last connection-test result per connector id. */
  statuses: Record<string, ConnectorStatus>;
}

export const STORAGE_KEY = 'office-ai-addin.providers.v1';
const VALID_KINDS: ProviderKind[] = ['openai-compatible', 'anthropic', 'gemini', 'ollama'];

export const isEnabled = (p: Pick<ProviderConfig, 'enabled'>) => p.enabled !== false;

const emptySettings = (): ProviderSettings => ({ version: 1, providers: [], activeId: null, proxyUrl: DEFAULT_PROXY_URL, statuses: {} });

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
  const requireKey = opts.requireKey ?? (c.kind ? kindRequiresKey(c.kind) : false);
  if (requireKey && !c.apiKey?.trim()) errors.push('API Key 不能为空');
  if (c.temperature !== undefined && (Number.isNaN(c.temperature) || c.temperature < 0 || c.temperature > 2)) {
    errors.push('温度需在 0–2 之间');
  }
  if (c.maxTokens !== undefined && (!Number.isInteger(c.maxTokens) || c.maxTokens <= 0)) errors.push('最大输出 Token 需为正整数');
  if (c.connectionMode !== undefined && c.connectionMode !== 'direct' && c.connectionMode !== 'proxy') errors.push('不支持的连接模式');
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
    try {
      const raw = this.storage.getItem(STORAGE_KEY);
      if (!raw) return emptySettings();
      const parsed = JSON.parse(raw) as Partial<ProviderSettings>;
      const providers = Array.isArray(parsed.providers)
        ? parsed.providers.filter((p): p is ProviderConfig => !!p && typeof p.id === 'string' && VALID_KINDS.includes(p.kind)
          && ['name', 'baseUrl', 'apiKey', 'model'].every((key) => typeof p[key as keyof ProviderConfig] === 'string')
          && (p.ephemeralKey === undefined || typeof p.ephemeralKey === 'boolean')
          && (p.systemPrompt === undefined || typeof p.systemPrompt === 'string')
          && (p.temperature === undefined || typeof p.temperature === 'number')
          && (p.maxTokens === undefined || typeof p.maxTokens === 'number')
          && (p.models === undefined || (Array.isArray(p.models) && p.models.every((m: unknown) => typeof m === 'string'))))
        : [];
      for (const p of providers) if (p.ephemeralKey) p.apiKey = '';
      const activeId = providers.some((p) => p.id === parsed.activeId && isEnabled(p))
        ? parsed.activeId!
        : (providers.find(isEnabled)?.id ?? null);
      const proxyUrl = typeof parsed.proxyUrl === 'string' && /^https?:\/\//i.test(parsed.proxyUrl) ? parsed.proxyUrl : DEFAULT_PROXY_URL;
      const statuses: Record<string, ConnectorStatus> = {};
      if (parsed.statuses && typeof parsed.statuses === 'object') {
        for (const p of providers) {
          const s = parsed.statuses[p.id];
          if (s && ['ok', 'error', 'untested'].includes(s.state)
            && (s.message === undefined || typeof s.message === 'string')
            && (s.latencyMs === undefined || typeof s.latencyMs === 'number')) statuses[p.id] = s;
        }
      }
      return { version: 1, providers, activeId, proxyUrl, statuses };
    } catch {
      return emptySettings();
    }
  }

  private persist() {
    try { this.storage.setItem(STORAGE_KEY, JSON.stringify({ ...this.settings, providers: this.settings.providers.map((p) => p.ephemeralKey ? { ...p, apiKey: '' } : p) })); }
    catch { /* Preserve usable in-memory settings when storage is unavailable/full. */ }
    const snapshot = this.getSettings();
    for (const l of this.listeners) l(snapshot);
  }

  subscribe(listener: ConfigListener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  getSettings(): ProviderSettings {
    return {
      ...this.settings,
      providers: this.settings.providers.map((p) => ({ ...p, models: p.models ? [...p.models] : undefined })),
      statuses: { ...this.settings.statuses },
    };
  }

  list(): ProviderConfig[] {
    return this.getSettings().providers;
  }

  get(id: string): ProviderConfig | undefined {
    const p = this.settings.providers.find((x) => x.id === id);
    return p ? { ...p, models: p.models ? [...p.models] : undefined } : undefined;
  }

  getActive(): ProviderConfig | undefined {
    return this.settings.activeId ? this.get(this.settings.activeId) : undefined;
  }

  /** Insert or update. Returns the stored config (with an id assigned). */
  upsert(input: Omit<ProviderConfig, 'id'> & { id?: string }): ProviderConfig {
    const config: ProviderConfig = { ...input, id: input.id || newProviderId() };
    const idx = this.settings.providers.findIndex((p) => p.id === config.id);
    if (idx >= 0) {
      const prev = this.settings.providers[idx];
      // Endpoint/credential changes invalidate the last connection test.
      if (prev.baseUrl !== config.baseUrl || prev.apiKey !== config.apiKey || prev.kind !== config.kind || prev.connectionMode !== config.connectionMode) {
        delete this.settings.statuses[config.id];
      }
      this.settings.providers[idx] = config;
    } else this.settings.providers.push(config);
    if (!this.settings.activeId && isEnabled(config)) this.settings.activeId = config.id;
    if (this.settings.activeId === config.id && !isEnabled(config)) this.settings.activeId = this.firstEnabledId();
    this.persist();
    return { ...config };
  }

  private firstEnabledId(): string | null {
    return this.settings.providers.find(isEnabled)?.id ?? null;
  }

  remove(id: string): void {
    this.settings.providers = this.settings.providers.filter((p) => p.id !== id);
    delete this.settings.statuses[id];
    if (this.settings.activeId === id) this.settings.activeId = this.firstEnabledId();
    this.persist();
  }

  /** Activate a connector (enabling it if needed); optionally switch its current model too. */
  setActive(id: string, model?: string): void {
    const p = this.settings.providers.find((x) => x.id === id);
    if (!p) throw new Error(`No provider with id ${id}`);
    p.enabled = true;
    if (model?.trim()) p.model = model.trim();
    this.settings.activeId = id;
    this.persist();
  }

  /** Change the connector's current/default model (added to its model list if missing). */
  setModel(id: string, model: string): void {
    const p = this.settings.providers.find((x) => x.id === id);
    if (!p || !model.trim()) return;
    p.model = model.trim();
    this.persist();
  }

  setModels(id: string, models: string[]): void {
    const p = this.settings.providers.find((x) => x.id === id);
    if (!p) return;
    p.models = [...new Set(models.map((m) => m.trim()).filter(Boolean))];
    this.persist();
  }

  setEnabled(id: string, enabled: boolean): void {
    const p = this.settings.providers.find((x) => x.id === id);
    if (!p) return;
    p.enabled = enabled;
    if (!enabled && this.settings.activeId === id) this.settings.activeId = this.firstEnabledId();
    if (enabled && !this.settings.activeId) this.settings.activeId = id;
    this.persist();
  }

  /** Copy a connector (including its key) under a new id and name. */
  duplicate(id: string): ProviderConfig | undefined {
    const p = this.get(id);
    if (!p) return undefined;
    const { id: _old, ...rest } = p;
    void _old;
    return this.upsert({ ...rest, name: `${p.name} 副本` });
  }

  setProxyUrl(url: string): void {
    this.settings.proxyUrl = url.trim() || DEFAULT_PROXY_URL;
    this.persist();
  }

  setStatus(id: string, status: ConnectorStatus): void {
    if (!this.settings.providers.some((p) => p.id === id)) return;
    this.settings.statuses[id] = status;
    this.persist();
  }

  getStatus(id: string): ConnectorStatus {
    return this.settings.statuses[id] ?? { state: 'untested' };
  }

  clear(): void {
    this.settings = emptySettings();
    try { this.storage.removeItem(STORAGE_KEY); } catch { /* in-memory clear still works */ }
    for (const l of this.listeners) l(this.getSettings());
  }
}

/** Mask a secret for display: `sk-a…9xYz`. */
export function maskKey(key: string): string {
  if (!key) return '';
  if (key.length <= 8) return '•'.repeat(key.length);
  return `${key.slice(0, 4)}…${key.slice(-4)}`;
}
