/**
 * Minimal, dependency-free Server-Sent-Events parser working on a fetch `ReadableStream`.
 * Also handles NDJSON (one JSON object per line) which some local servers emit.
 */

export interface SSEEvent {
  event?: string;
  data: string;
}

/** Incremental parser: feed arbitrary text chunks, receive complete events. */
export class SSEParser {
  private buffer = '';
  private dataLines: string[] = [];
  private eventName: string | undefined;

  feed(chunk: string): SSEEvent[] {
    this.buffer += chunk;
    const out: SSEEvent[] = [];
    let idx: number;
    while ((idx = this.buffer.search(/\r\n|\r|\n/)) >= 0) {
      // A CR at a chunk boundary may be the first half of CRLF.
      if (this.buffer[idx] === '\r' && idx === this.buffer.length - 1) break;
      const line = this.buffer.slice(0, idx);
      const nlLen = this.buffer.startsWith('\r\n', idx) ? 2 : 1;
      this.buffer = this.buffer.slice(idx + nlLen);
      const ev = this.processLine(line);
      if (ev) out.push(ev);
    }
    return out;
  }

  /** Flush remaining buffered data at end of stream. */
  end(): SSEEvent[] {
    const out: SSEEvent[] = [];
    if (this.buffer.endsWith('\r')) this.buffer = this.buffer.slice(0, -1);
    if (this.buffer.length) {
      const ev = this.processLine(this.buffer);
      this.buffer = '';
      if (ev) out.push(ev);
    }
    const last = this.dispatch();
    if (last) out.push(last);
    return out;
  }

  private processLine(line: string): SSEEvent | undefined {
    if (line === '') return this.dispatch();
    if (line.startsWith(':')) return undefined; // comment / keep-alive
    // NDJSON fallback: a bare JSON line is treated as its own event.
    if (line.startsWith('{')) return { data: line.trim() };
    const colon = line.indexOf(':');
    const field = colon === -1 ? line : line.slice(0, colon);
    let value = colon === -1 ? '' : line.slice(colon + 1);
    if (value.startsWith(' ')) value = value.slice(1);
    if (field === 'data') this.dataLines.push(value);
    else if (field === 'event') this.eventName = value;
    return undefined;
  }

  private dispatch(): SSEEvent | undefined {
    if (!this.dataLines.length) {
      this.eventName = undefined;
      return undefined;
    }
    const ev: SSEEvent = { data: this.dataLines.join('\n') };
    if (this.eventName) ev.event = this.eventName;
    this.dataLines = [];
    this.eventName = undefined;
    return ev;
  }
}

export async function* readSSE(
  body: ReadableStream<Uint8Array>,
  signal?: AbortSignal,
): AsyncGenerator<SSEEvent> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  const parser = new SSEParser();
  // Cancel the pending read on abort so "stop" is immediate even if the fetch
  // implementation does not tear down the body stream itself.
  const onAbort = () => void reader.cancel().catch(() => undefined);
  signal?.addEventListener('abort', onAbort, { once: true });
  try {
    while (true) {
      if (signal?.aborted) return;
      const { value, done } = await reader.read();
      if (signal?.aborted) return;
      if (done) break;
      for (const ev of parser.feed(decoder.decode(value, { stream: true }))) yield ev;
    }
    for (const ev of parser.feed(decoder.decode())) yield ev;
    for (const ev of parser.end()) yield ev;
  } finally {
    signal?.removeEventListener('abort', onAbort);
    // Protocol DONE/error and consumer break must also release the upstream socket.
    await reader.cancel().catch(() => undefined);
    reader.releaseLock();
  }
}
