import { readSSE, type SSEEvent } from './sse';
import {
  ProviderError,
  type TokenUsage,
  type AIProvider,
  type ChatRequest,
  type FetchLike,
  type HttpRequestSpec,
  type ProviderConfig,
  type StreamChunk,
} from './types';

export interface StreamState {
  finishReason?: string;
  usage?: TokenUsage;
  /** Set when the protocol signals end-of-stream (e.g. `[DONE]`, `message_stop`). */
  ended?: boolean;
}

export function joinUrl(base: string, path: string): string {
  return `${base.replace(/\/+$/, '')}/${path.replace(/^\/+/, '')}`;
}

export function isAbortError(e: unknown): boolean {
  return (
    (e instanceof DOMException && e.name === 'AbortError') ||
    (e instanceof Error && e.name === 'AbortError')
  );
}

/**
 * Shared streaming plumbing. Subclasses supply request construction and
 * per-event parsing; the base handles fetch, HTTP errors, SSE and abort.
 */
export abstract class BaseProvider implements AIProvider {
  constructor(
    readonly config: ProviderConfig,
    protected readonly fetchImpl: FetchLike = (i, init) => globalThis.fetch(i, init),
  ) {}

  abstract buildRequest(req: ChatRequest): HttpRequestSpec;

  /**
   * Map one SSE event to zero or more chunks. Finish reason / usage metadata should be
   * written to `state`; they are reported in the final `done` chunk emitted by the base.
   * Emitting an `error` chunk terminates the stream.
   */
  protected abstract parseEvent(ev: SSEEvent, state: StreamState): StreamChunk[];

  protected resolveSystemPrompt(req: ChatRequest): string | undefined {
    const sp = req.systemPrompt ?? this.config.systemPrompt;
    return sp && sp.trim() ? sp : undefined;
  }

  protected resolveTemperature(req: ChatRequest): number | undefined {
    return req.temperature ?? this.config.temperature;
  }

  protected resolveMaxTokens(req: ChatRequest): number | undefined {
    return req.maxTokens ?? this.config.maxTokens;
  }

  async *stream(req: ChatRequest): AsyncGenerator<StreamChunk> {
    const spec = this.buildRequest(req);
    let res: Response;
    try {
      res = await this.fetchImpl(spec.url, {
        method: spec.method,
        headers: spec.headers,
        body: JSON.stringify(spec.body),
        signal: req.signal,
      });
    } catch (e) {
      if (isAbortError(e)) return;
      yield { type: 'error', error: `Network error: ${(e as Error).message}` };
      return;
    }

    if (!res.ok || !res.body) {
      const text = await res.text().catch(() => '');
      yield { type: 'error', error: formatHttpError(res.status, text) };
      return;
    }

    const state: StreamState = {};
    try {
      for await (const ev of readSSE(res.body, req.signal)) {
        for (const item of this.parseEvent(ev, state)) {
          yield item;
          if (item.type === 'error') return;
        }
        if (state.ended) break;
      }
    } catch (e) {
      if (isAbortError(e) || req.signal?.aborted) return;
      yield { type: 'error', error: (e as Error).message };
      return;
    }
    if (req.signal?.aborted) return;
    yield { type: 'done', finishReason: state.finishReason, usage: state.usage };
  }

  async complete(req: ChatRequest): Promise<string> {
    let out = '';
    for await (const chunk of this.stream(req)) {
      if (chunk.type === 'text') out += chunk.text;
      else if (chunk.type === 'error') throw new ProviderError(chunk.error);
    }
    return out;
  }
}

export function formatHttpError(status: number, body: string): string {
  let detail = body;
  try {
    const j = JSON.parse(body);
    detail = j?.error?.message ?? j?.message ?? j?.error ?? body;
    if (typeof detail !== 'string') detail = JSON.stringify(detail);
  } catch {
    /* not json */
  }
  return `HTTP ${status}${detail ? `: ${String(detail).slice(0, 500)}` : ''}`;
}

export function safeJson(data: string): any {
  try {
    return JSON.parse(data);
  } catch {
    return undefined;
  }
}
