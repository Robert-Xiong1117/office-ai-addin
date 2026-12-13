import type { AIProvider, ChatRequest, HttpRequestSpec, ProviderConfig, StreamChunk } from '../src/providers/types';

/** Scriptable provider that records requests and streams canned chunks. */
export class FakeProvider implements AIProvider {
  requests: ChatRequest[] = [];
  constructor(
    public script: (req: ChatRequest) => StreamChunk[] | Promise<StreamChunk[]> = () => [
      { type: 'text', text: 'OK' },
      { type: 'done' },
    ],
    readonly config: ProviderConfig = {
      id: 'fake',
      name: 'Fake',
      kind: 'openai-compatible',
      baseUrl: 'http://fake',
      apiKey: '',
      model: 'fake-1',
    },
  ) {}

  buildRequest(): HttpRequestSpec {
    return { url: 'http://fake', method: 'POST', headers: {}, body: {} };
  }

  async *stream(req: ChatRequest): AsyncGenerator<StreamChunk> {
    this.requests.push(req);
    for (const c of await this.script(req)) {
      if (req.signal?.aborted) return;
      await Promise.resolve();
      yield c;
    }
  }

  async complete(req: ChatRequest) {
    let s = '';
    for await (const c of this.stream(req)) if (c.type === 'text') s += c.text;
    return s;
  }
}
