// @vitest-environment node
import { describe, expect, it, vi } from 'vitest';
import {
  maskKey,
  MemoryStorage,
  ProviderConfigStore,
  STORAGE_KEY,
  validateProviderConfig,
} from '../src/providers/configStore';
import { PROVIDER_PRESETS } from '../src/providers/presets';
import { createDefaultRegistry, ProviderRegistry } from '../src/providers/registry';
import { AnthropicProvider } from '../src/providers/anthropic';
import { GeminiProvider } from '../src/providers/gemini';
import { OpenAICompatibleProvider } from '../src/providers/openai';
import type { ProviderConfig } from '../src/providers/types';

const input = (over: Partial<ProviderConfig> = {}) => ({
  name: 'DeepSeek',
  kind: 'openai-compatible' as const,
  baseUrl: 'https://api.deepseek.com/v1',
  apiKey: 'sk-123456789',
  model: 'deepseek-chat',
  ...over,
});

describe('ProviderRegistry', () => {
  it('creates the right adapter per protocol', () => {
    const r = createDefaultRegistry();
    expect(r.kinds().sort()).toEqual(['anthropic', 'gemini', 'ollama', 'openai-compatible']);
    expect(r.create({ id: '4', ...input({ kind: 'ollama', apiKey: '' }) })).toBeInstanceOf(OpenAICompatibleProvider);
    expect(r.create({ id: '1', ...input() })).toBeInstanceOf(OpenAICompatibleProvider);
    expect(r.create({ id: '2', ...input({ kind: 'anthropic' }) })).toBeInstanceOf(AnthropicProvider);
    expect(r.create({ id: '3', ...input({ kind: 'gemini' }) })).toBeInstanceOf(GeminiProvider);
  });

  it('rejects unknown kinds and supports custom registration', () => {
    const r = new ProviderRegistry();
    expect(() => r.create({ id: '1', ...input() })).toThrow(/Unknown provider kind/);
    const factory = vi.fn((c: ProviderConfig) => new OpenAICompatibleProvider(c));
    r.register('openai-compatible', factory);
    r.create({ id: '1', ...input() });
    expect(factory).toHaveBeenCalledOnce();
  });
});

describe('ProviderConfigStore', () => {
  it('keeps ephemeral keys usable in memory but omits them on every persistence path', () => {
    const storage = new MemoryStorage();
    const store = new ProviderConfigStore(storage);
    const p = store.upsert(input());
    expect(storage.getItem(STORAGE_KEY)).toContain(p.apiKey);
    store.upsert({ ...p, ephemeralKey: true });
    store.setModels(p.id, ['a']);
    store.setActive(p.id);
    const copy = store.duplicate(p.id)!;
    expect(copy.ephemeralKey).toBe(true);
    expect(copy.apiKey).toBe(p.apiKey);
    expect(store.getActive()?.apiKey).toBe(p.apiKey);
    expect(storage.getItem(STORAGE_KEY)).not.toContain(p.apiKey);
    const reloaded = new ProviderConfigStore(storage);
    expect(reloaded.get(p.id)).toMatchObject({ apiKey: '', ephemeralKey: true });
    expect(reloaded.list()).toHaveLength(2);
    store.upsert({ ...store.get(p.id)!, ephemeralKey: false });
    expect(new ProviderConfigStore(storage).get(p.id)?.apiKey).toBe(p.apiKey);
  });
  it('persists, reloads, activates and removes configs', () => {
    const storage = new MemoryStorage();
    const store = new ProviderConfigStore(storage);
    const listener = vi.fn();
    store.subscribe(listener);

    const a = store.upsert(input());
    const b = store.upsert(input({ name: 'Claude', kind: 'anthropic', model: 'claude-x' }));
    expect(a.id).toBeTruthy();
    expect(store.getActive()?.id).toBe(a.id); // first one becomes active
    store.setActive(b.id);
    expect(listener).toHaveBeenCalledTimes(3);

    const reloaded = new ProviderConfigStore(storage);
    expect(reloaded.list().map((p) => p.name)).toEqual(['DeepSeek', 'Claude']);
    expect(reloaded.getActive()?.id).toBe(b.id);

    reloaded.upsert({ ...reloaded.get(a.id)!, model: 'deepseek-reasoner' });
    expect(reloaded.get(a.id)?.model).toBe('deepseek-reasoner');

    reloaded.remove(b.id);
    expect(reloaded.getActive()?.id).toBe(a.id);
    expect(() => reloaded.setActive('missing')).toThrow();
  });

  it('returns defensive copies', () => {
    const store = new ProviderConfigStore(new MemoryStorage());
    const a = store.upsert(input());
    store.list()[0].name = 'mutated';
    expect(store.get(a.id)?.name).toBe('DeepSeek');
  });

  it('recovers from corrupt or invalid storage', () => {
    const storage = new MemoryStorage();
    storage.setItem(STORAGE_KEY, '{not json');
    expect(new ProviderConfigStore(storage).list()).toEqual([]);
    storage.setItem(STORAGE_KEY, JSON.stringify({ providers: [{ id: 'x', kind: 'bogus' }, { id: 'y', ...input() }], activeId: 'x' }));
    const s = new ProviderConfigStore(storage);
    expect(s.list().map((p) => p.id)).toEqual(['y']);
    expect(s.getActive()?.id).toBe('y');
  });

  it('clear() wipes storage', () => {
    const storage = new MemoryStorage();
    const s = new ProviderConfigStore(storage);
    s.upsert(input());
    s.clear();
    expect(storage.getItem(STORAGE_KEY)).toBeNull();
    expect(s.list()).toEqual([]);
  });
});

describe('ProviderConfigStore connector management', () => {
  it('enables/disables, keeps the active connector enabled, and duplicates', () => {
    const storage = new MemoryStorage();
    const store = new ProviderConfigStore(storage);
    const a = store.upsert(input());
    const b = store.upsert(input({ name: 'Qwen', model: 'qwen-plus' }));
    expect(store.getActive()?.id).toBe(a.id);

    store.setEnabled(a.id, false);
    expect(store.get(a.id)?.enabled).toBe(false);
    expect(store.getActive()?.id).toBe(b.id); // falls over to the next enabled one
    store.setEnabled(b.id, false);
    expect(store.getActive()).toBeUndefined();
    // activating a disabled connector re-enables it and may switch its model
    store.setActive(a.id, 'deepseek-reasoner');
    expect(store.get(a.id)).toMatchObject({ enabled: true, model: 'deepseek-reasoner' });

    const copy = store.duplicate(a.id)!;
    expect(copy.id).not.toBe(a.id);
    expect(copy.name).toBe('DeepSeek 副本');
    expect(copy.apiKey).toBe(a.apiKey);
    expect(store.list()).toHaveLength(3);
    expect(store.duplicate('missing')).toBeUndefined();
  });

  it('persists models, proxy url and statuses; edits to endpoint reset the status', () => {
    const storage = new MemoryStorage();
    const store = new ProviderConfigStore(storage);
    expect(store.getSettings().proxyUrl).toBe('http://127.0.0.1:8787');
    const a = store.upsert(input());
    store.setModels(a.id, ['m2', 'm1', 'm1', ' ']);
    store.setModel(a.id, 'm2');
    store.setProxyUrl('http://localhost:9999');
    store.setStatus(a.id, { state: 'ok', latencyMs: 42, testedAt: 1 });
    store.setStatus('missing', { state: 'ok' });

    const reloaded = new ProviderConfigStore(storage);
    expect(reloaded.get(a.id)).toMatchObject({ models: ['m2', 'm1'], model: 'm2' });
    expect(reloaded.getSettings().proxyUrl).toBe('http://localhost:9999');
    expect(reloaded.getStatus(a.id)).toEqual({ state: 'ok', latencyMs: 42, testedAt: 1 });
    expect(reloaded.getStatus('missing')).toEqual({ state: 'untested' });

    // changing only the model keeps the status, changing the endpoint drops it
    reloaded.upsert({ ...reloaded.get(a.id)!, temperature: 0.2 });
    expect(reloaded.getStatus(a.id).state).toBe('ok');
    reloaded.upsert({ ...reloaded.get(a.id)!, connectionMode: 'proxy' });
    expect(reloaded.getStatus(a.id).state).toBe('untested');
    reloaded.remove(a.id);
    expect(reloaded.getSettings().statuses).toEqual({});
  });

  it('loads legacy settings without proxy/status fields and rejects bad proxy urls', () => {
    const storage = new MemoryStorage();
    storage.setItem(STORAGE_KEY, JSON.stringify({ version: 1, providers: [{ id: 'y', ...input() }], activeId: 'y', proxyUrl: 'javascript:alert(1)' }));
    const s = new ProviderConfigStore(storage).getSettings();
    expect(s.proxyUrl).toBe('http://127.0.0.1:8787');
    expect(s.statuses).toEqual({});
    expect(s.activeId).toBe('y');
  });
});

describe('validation & helpers', () => {
  it('validates required fields', () => {
    expect(validateProviderConfig(input()).ok).toBe(true);
    const v = validateProviderConfig({ name: '', kind: 'anthropic', baseUrl: 'ftp://x', model: '', apiKey: '', temperature: 3 });
    expect(v.ok).toBe(false);
    expect(v.errors).toHaveLength(5);
    // OpenAI-compatible (e.g. Ollama) may omit the key
    expect(validateProviderConfig(input({ apiKey: '', baseUrl: 'http://localhost:11434/v1' })).ok).toBe(true);
    expect(validateProviderConfig(input({ kind: 'ollama', apiKey: '' })).ok).toBe(true);
    expect(validateProviderConfig(input({ maxTokens: 0 })).errors).toContain('最大输出 Token 需为正整数');
    expect(validateProviderConfig(input({ connectionMode: 'tunnel' as never })).errors).toContain('不支持的连接模式');
  });

  it('masks keys', () => {
    expect(maskKey('sk-abcdefghijkl')).toBe('sk-a…ijkl');
    expect(maskKey('short')).toBe('•••••');
    expect(maskKey('')).toBe('');
  });

  it('presets never ship secrets and cover the major vendors', () => {
    for (const p of PROVIDER_PRESETS) expect(JSON.stringify(p)).not.toMatch(/sk-|apiKey/);
    expect(PROVIDER_PRESETS.map((p) => p.id)).toEqual(['openai', 'anthropic', 'gemini', 'deepseek', 'qwen', 'openrouter', 'ollama', 'custom']);
    expect(PROVIDER_PRESETS.find((p) => p.id === 'ollama')).toMatchObject({ kind: 'ollama', requiresKey: false });
    expect(PROVIDER_PRESETS.find((p) => p.id === 'qwen')?.baseUrl).toBe('https://dashscope.aliyuncs.com/compatible-mode/v1');
  });
});
