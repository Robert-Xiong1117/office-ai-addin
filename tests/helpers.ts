import type { FetchLike } from '../src/providers/types';

/** Build a streaming Response whose body yields the given text pieces. */
export function streamResponse(pieces: string[], init: ResponseInit = {}): Response {
  const enc = new TextEncoder();
  const body = new ReadableStream<Uint8Array>({
    start(controller) {
      for (const p of pieces) controller.enqueue(enc.encode(p));
      controller.close();
    },
  });
  return new Response(body, { status: 200, headers: { 'Content-Type': 'text/event-stream' }, ...init });
}

/** SSE `data:` lines for a list of JSON payloads (or raw strings). */
export function sse(events: Array<unknown>, eventNames?: string[]): string {
  return events
    .map((e, i) => `${eventNames?.[i] ? `event: ${eventNames[i]}\n` : ''}data: ${typeof e === 'string' ? e : JSON.stringify(e)}\n\n`)
    .join('');
}

/** Split a string into small chunks to exercise incremental parsing across boundaries. */
export function chop(text: string, size = 7): string[] {
  const out: string[] = [];
  for (let i = 0; i < text.length; i += size) out.push(text.slice(i, i + size));
  return out;
}

export interface RecordedCall {
  url: string;
  init: RequestInit;
  body: any;
}

export function recordingFetch(respond: (call: RecordedCall) => Response | Promise<Response>) {
  const calls: RecordedCall[] = [];
  const fetchImpl: FetchLike = async (url, init = {}) => {
    const call = { url, init, body: init.body ? JSON.parse(String(init.body)) : undefined };
    calls.push(call);
    return respond(call);
  };
  return { fetchImpl, calls };
}

export function openAIStream(texts: string[]): string {
  return (
    sse([
      ...texts.map((t) => ({ choices: [{ index: 0, delta: { content: t } }] })),
      { choices: [{ index: 0, delta: {}, finish_reason: 'stop' }] },
    ]) + 'data: [DONE]\n\n'
  );
}
