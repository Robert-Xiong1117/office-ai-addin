import { BaseProvider, joinUrl, safeJson, type StreamState } from './base';
import type { SSEEvent } from './sse';
import type { ChatRequest, HttpRequestSpec, StreamChunk } from './types';

/**
 * Google Gemini API (`POST {base}/models/{model}:streamGenerateContent?alt=sse`).
 * baseUrl defaults to https://generativelanguage.googleapis.com/v1beta
 */
export class GeminiProvider extends BaseProvider {
  buildRequest(req: ChatRequest): HttpRequestSpec {
    const { config } = this;
    const systemParts: string[] = [];
    const base = this.resolveSystemPrompt(req);
    if (base) systemParts.push(base);

    const contents: Array<{ role: 'user' | 'model'; parts: Array<{ text: string }> }> = [];
    for (const m of req.messages) {
      if (m.role === 'system') {
        systemParts.push(m.content);
        continue;
      }
      const role = m.role === 'assistant' ? 'model' : 'user';
      const last = contents[contents.length - 1];
      if (last && last.role === role) last.parts.push({ text: m.content });
      else contents.push({ role, parts: [{ text: m.content }] });
    }

    const generationConfig: Record<string, unknown> = {};
    const temperature = this.resolveTemperature(req);
    if (temperature !== undefined) generationConfig.temperature = temperature;
    const maxTokens = this.resolveMaxTokens(req);
    if (maxTokens !== undefined) generationConfig.maxOutputTokens = maxTokens;

    const body: Record<string, unknown> = { contents };
    if (systemParts.length) body.systemInstruction = { parts: [{ text: systemParts.join('\n\n') }] };
    if (Object.keys(generationConfig).length) body.generationConfig = generationConfig;

    const model = config.model.replace(/^models\//, '');
    return {
      url: joinUrl(config.baseUrl, `models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`),
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        // Header auth keeps the key out of URLs / logs.
        'x-goog-api-key': config.apiKey,
        ...config.extraHeaders,
      },
      body,
    };
  }

  protected parseEvent(ev: SSEEvent, state: StreamState): StreamChunk[] {
    const json = safeJson(ev.data);
    if (!json) return [];
    if (json.error) return [{ type: 'error', error: json.error.message ?? 'Gemini error' }];
    const out: StreamChunk[] = [];
    const candidate = json.candidates?.[0];
    for (const part of candidate?.content?.parts ?? []) {
      // Skip "thought" parts produced by thinking models.
      if (typeof part.text === 'string' && part.text && !part.thought) {
        out.push({ type: 'text', text: part.text });
      }
    }
    if (candidate?.finishReason) state.finishReason = candidate.finishReason;
    if (json.usageMetadata) {
      state.usage = {
        inputTokens: json.usageMetadata.promptTokenCount,
        outputTokens: json.usageMetadata.candidatesTokenCount,
      };
    }
    if (json.promptFeedback?.blockReason) {
      out.push({ type: 'error', error: `Blocked by Gemini: ${json.promptFeedback.blockReason}` });
    }
    return out;
  }
}
