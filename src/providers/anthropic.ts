import { BaseProvider, joinUrl, safeJson, type StreamState } from './base';
import type { SSEEvent } from './sse';
import type { ChatMessage, ChatRequest, HttpRequestSpec, StreamChunk } from './types';

export const ANTHROPIC_VERSION = '2023-06-01';
const DEFAULT_MAX_TOKENS = 4096;

/**
 * Anthropic Messages API (`POST {base}/v1/messages`, `stream: true`).
 * baseUrl is the API root, e.g. https://api.anthropic.com
 */
export class AnthropicProvider extends BaseProvider {
  buildRequest(req: ChatRequest): HttpRequestSpec {
    const { config } = this;
    // The Messages API takes the system prompt as a top-level field; any `system` role
    // messages in the conversation are folded into it.
    const systemParts: string[] = [];
    const base = this.resolveSystemPrompt(req);
    if (base) systemParts.push(base);
    const messages = mergeConsecutive(
      req.messages.filter((m) => {
        if (m.role === 'system') {
          systemParts.push(m.content);
          return false;
        }
        return true;
      }),
    );

    const body: Record<string, unknown> = {
      model: config.model,
      max_tokens: this.resolveMaxTokens(req) ?? DEFAULT_MAX_TOKENS,
      messages: messages.map((m) => ({ role: m.role, content: m.content })),
      stream: true,
    };
    if (systemParts.length) body.system = systemParts.join('\n\n');
    const temperature = this.resolveTemperature(req);
    if (temperature !== undefined) body.temperature = temperature;

    const root = config.baseUrl.replace(/\/+$/, '');
    const url = /\/v1$/.test(root) ? joinUrl(root, 'messages') : joinUrl(root, 'v1/messages');
    return {
      url,
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': config.apiKey,
        'anthropic-version': ANTHROPIC_VERSION,
        // Required for direct browser calls (the taskpane is a browser context).
        'anthropic-dangerous-direct-browser-access': 'true',
        ...config.extraHeaders,
      },
      body,
    };
  }

  protected parseEvent(ev: SSEEvent, state: StreamState): StreamChunk[] {
    const json = safeJson(ev.data);
    if (!json) return [];
    switch (json.type) {
      case 'message_start':
        if (json.message?.usage) {
          state.usage = { ...state.usage, inputTokens: json.message.usage.input_tokens };
        }
        return [];
      case 'content_block_delta':
        if (json.delta?.type === 'text_delta' && json.delta.text) {
          return [{ type: 'text', text: json.delta.text }];
        }
        return [];
      case 'message_delta':
        if (json.delta?.stop_reason) state.finishReason = json.delta.stop_reason;
        if (json.usage?.output_tokens !== undefined) {
          state.usage = { ...state.usage, outputTokens: json.usage.output_tokens };
        }
        return [];
      case 'message_stop':
        state.ended = true;
        return [];
      case 'error':
        return [{ type: 'error', error: json.error?.message ?? 'Anthropic stream error' }];
      default:
        return []; // ping, content_block_start/stop, thinking deltas ...
    }
  }
}

/** Anthropic requires alternating user/assistant turns; merge adjacent same-role messages. */
function mergeConsecutive(messages: ChatMessage[]): ChatMessage[] {
  const out: ChatMessage[] = [];
  for (const m of messages) {
    const last = out[out.length - 1];
    if (last && last.role === m.role) last.content += `\n\n${m.content}`;
    else out.push({ ...m });
  }
  return out;
}
