import { AnthropicProvider } from './anthropic';
import { GeminiProvider } from './gemini';
import { OpenAICompatibleProvider } from './openai';
import type { AIProvider, FetchLike, ProviderConfig, ProviderKind } from './types';

export type ProviderFactory = (config: ProviderConfig, fetchImpl?: FetchLike) => AIProvider;

/**
 * Maps a wire protocol to the class that speaks it. New protocols (Azure OpenAI,
 * Bedrock, ...) can be added at runtime via `register` without touching callers.
 */
export class ProviderRegistry {
  private factories = new Map<string, ProviderFactory>();

  register(kind: ProviderKind | string, factory: ProviderFactory): this {
    this.factories.set(kind, factory);
    return this;
  }

  has(kind: string): boolean {
    return this.factories.has(kind);
  }

  kinds(): string[] {
    return [...this.factories.keys()];
  }

  create(config: ProviderConfig, fetchImpl?: FetchLike): AIProvider {
    const factory = this.factories.get(config.kind);
    if (!factory) throw new Error(`Unknown provider kind: ${config.kind}`);
    return factory(config, fetchImpl);
  }
}

export function createDefaultRegistry(): ProviderRegistry {
  return new ProviderRegistry()
    .register('openai-compatible', (c, f) => new OpenAICompatibleProvider(c, f))
    .register('anthropic', (c, f) => new AnthropicProvider(c, f))
    .register('gemini', (c, f) => new GeminiProvider(c, f))
    // Ollama serves an OpenAI-compatible chat API under /v1.
    .register('ollama', (c, f) => new OpenAICompatibleProvider(c, f));
}

export const defaultRegistry = createDefaultRegistry();
