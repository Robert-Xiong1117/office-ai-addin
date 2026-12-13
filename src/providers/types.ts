/**
 * Unified, vendor-neutral contracts for chat-style LLM providers.
 * Every protocol adapter (OpenAI-compatible, Anthropic, Gemini, ...) implements `AIProvider`.
 */

export type ChatRole = 'system' | 'user' | 'assistant';

export interface ChatMessage {
  role: ChatRole;
  content: string;
}

/**
 * Wire protocols we know how to speak. One protocol can serve many vendors.
 * `ollama` chats through Ollama's OpenAI-compatible `/v1` API but lists models via `/api/tags`.
 */
export type ProviderKind = 'openai-compatible' | 'anthropic' | 'gemini' | 'ollama';

/** How requests reach the vendor: straight from the taskpane, or through the local CORS proxy. */
export type ConnectionMode = 'direct' | 'proxy';

export interface ProviderConfig {
  /** Stable local id (uuid-ish). */
  id: string;
  /** Human-readable label shown in the UI, e.g. "DeepSeek Chat". */
  name: string;
  kind: ProviderKind;
  /** API root, e.g. https://api.openai.com/v1 . No trailing slash required. */
  baseUrl: string;
  /** User supplied secret. Kept in memory only when ephemeralKey is enabled. */
  apiKey: string;
  /** Keep the key only for this page lifetime; defaults to false. */
  ephemeralKey?: boolean;
  /** Model id passed to the vendor, e.g. gpt-4o-mini / claude-sonnet-4-5 / gemini-2.5-flash. */
  model: string;
  /** Default system prompt prepended to every request (optional). */
  systemPrompt?: string;
  temperature?: number;
  maxTokens?: number;
  /** Extra HTTP headers (e.g. OpenRouter HTTP-Referer). */
  extraHeaders?: Record<string, string>;
  /** Models known to be available (fetched from the vendor or typed by the user). */
  models?: string[];
  /** Disabled connectors are kept but hidden from the chat switcher. Defaults to true. */
  enabled?: boolean;
  /** Defaults to `direct`. */
  connectionMode?: ConnectionMode;
  /** Preset this connector was created from (display only). */
  presetId?: string;
}

/** Classified reason a connection test / request failed. */
export type ConnectionErrorKind =
  | 'auth'
  | 'not_found'
  | 'rate_limit'
  | 'bad_request'
  | 'server'
  | 'cors'
  | 'network'
  | 'proxy_unavailable'
  | 'timeout'
  | 'invalid_config'
  | 'unknown';

/** Last known health of a connector, shown on its card. */
export interface ConnectorStatus {
  state: 'ok' | 'error' | 'untested';
  latencyMs?: number;
  errorKind?: ConnectionErrorKind;
  message?: string;
  testedAt?: number;
}

export interface ChatRequest {
  messages: ChatMessage[];
  /** Overrides config.systemPrompt for this request when provided. */
  systemPrompt?: string;
  temperature?: number;
  maxTokens?: number;
  signal?: AbortSignal;
}

export type StreamChunk =
  | { type: 'text'; text: string }
  | { type: 'done'; finishReason?: string; usage?: TokenUsage }
  | { type: 'error'; error: string };

export interface TokenUsage {
  inputTokens?: number;
  outputTokens?: number;
}

/** Description of an outgoing HTTP call; separated out so it can be unit-tested without network. */
export interface HttpRequestSpec {
  url: string;
  method: 'POST';
  headers: Record<string, string>;
  body: unknown;
}

export interface AIProvider {
  readonly config: ProviderConfig;
  /** Build the HTTP request for a streaming chat call (pure, no I/O). */
  buildRequest(req: ChatRequest): HttpRequestSpec;
  /** Stream response chunks. Always ends with a `done` or `error` chunk unless aborted. */
  stream(req: ChatRequest): AsyncIterable<StreamChunk>;
  /** Convenience: collect the whole streamed answer. */
  complete(req: ChatRequest): Promise<string>;
}

export type FetchLike = (input: string, init?: RequestInit) => Promise<Response>;

export class ProviderError extends Error {
  constructor(
    message: string,
    readonly status?: number,
    readonly body?: string,
  ) {
    super(message);
    this.name = 'ProviderError';
  }
}
