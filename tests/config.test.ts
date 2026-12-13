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
    expect(r.kinds().sort()).toEqual(['anthropic', 'gemini', 'openai-compatible']);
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

describe('validation & helpers', () => {
  it('validates required fields', () => {
    expect(validateProviderConfig(input()).ok).toBe(true);
    const v = validateProviderConfig({ name: '', kind: 'anthropic', baseUrl: 'ftp://x', model: '', apiKey: '', temperature: 3 });
    expect(v.ok).toBe(false);
    expect(v.errors).toHaveLength(5);
    // OpenAI-compatible (e.g. Ollama) may omit the key
    expect(validateProviderConfig(input({ apiKey: '', baseUrl: 'http://localhost:11434/v1' })).ok).toBe(true);
  });

  it('masks keys', () => {
    expect(maskKey('sk-abcdefghijkl')).toBe('sk-a…ijkl');
    expect(maskKey('short')).toBe('•••••');
    expect(maskKey('')).toBe('');
  });

  it('presets never ship secrets', () => {
    for (const p of PROVIDER_PRESETS) expect(JSON.stringify(p)).not.toMatch(/sk-|apiKey/);
  });
});
