import { BaseProvider, joinUrl, safeJson, type StreamState } from './base';
import type { SSEEvent } from './sse';
import type { ChatRequest, HttpRequestSpec, StreamChunk } from './types';

/**
 * OpenAI Chat Completions protocol (`POST {base}/chat/completions`, `stream: true`).
 * Works with OpenAI, DeepSeek, Qwen/DashScope compatible-mode, OpenRouter, Moonshot,
 * Zhipu, Groq, vLLM, LM Studio, Ollama (`/v1`) and any other compatible gateway.
 */
export class OpenAICompatibleProvider extends BaseProvider {
  buildRequest(req: ChatRequest): HttpRequestSpec {
    const { config } = this;
    const messages: Array<{ role: string; content: string }> = [];
    const system = this.resolveSystemPrompt(req);
    if (system) messages.push({ role: 'system', content: system });
    for (const m of req.messages) messages.push({ role: m.role, content: m.content });

    const body: Record<string, unknown> = {
      model: config.model,
      messages,
      stream: true,
    };
    const temperature = this.resolveTemperature(req);
    if (temperature !== undefined) body.temperature = temperature;
    const maxTokens = this.resolveMaxTokens(req);
    if (maxTokens !== undefined) body.max_tokens = maxTokens;

    const headers: Record<string, string> = {
      'Content-Type': 'application/json',
      Accept: 'text/event-stream',
      ...config.extraHeaders,
    };
    // Local servers such as Ollama do not require a key.
    if (config.apiKey) headers.Authorization = `Bearer ${config.apiKey}`;

    return { url: joinUrl(config.baseUrl, 'chat/completions'), method: 'POST', headers, body };
  }

  protected parseEvent(ev: SSEEvent, state: StreamState): StreamChunk[] {
    const data = ev.data.trim();
    if (data === '[DONE]') {
      state.ended = true;
      return [];
    }
    const json = safeJson(data);
    if (!json) return [];
    if (json.error) {
      return [{ type: 'error', error: json.error.message ?? JSON.stringify(json.error) }];
    }
    if (json.usage) {
      state.usage = {
        inputTokens: json.usage.prompt_tokens,
        outputTokens: json.usage.completion_tokens,
      };
    }
    const out: StreamChunk[] = [];
    for (const choice of json.choices ?? []) {
      const text = choice?.delta?.content ?? choice?.message?.content;
      if (typeof text === 'string' && text) out.push({ type: 'text', text });
      if (choice?.finish_reason) state.finishReason = choice.finish_reason;
    }
    return out;
  }
}
