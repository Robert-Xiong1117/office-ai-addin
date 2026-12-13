import { describe, expect, it } from 'vitest';
import { attachmentFromRange, ChatController, describeAttachmentScope, renderUserTurn } from '../src/core/chat';
import { DocumentAssistant } from '../src/core/assistant';
import {
  chunkText,
  DEFAULT_CONTEXT_BUDGET,
  describeRange,
  estimateTokens,
  exceedsBudget,
  headTailWindow,
  isHeading,
  safeCut,
  selectRange,
} from '../src/core/chunking';
import { ConversationStore } from '../src/core/conversations';
import { MockDocumentAdapter } from '../src/office/mock';
import { MemoryStorage } from '../src/providers/configStore';

const isLoneSurrogateEdge = (s: string) => {
  const first = s.charCodeAt(0);
  const last = s.charCodeAt(s.length - 1);
  return (first >= 0xdc00 && first <= 0xdfff) || (last >= 0xd800 && last <= 0xdbff);
};

/** A document with headings and ~`n` paragraphs of ~120 chars. */
function longDoc(sections = 6, parasPerSection = 12): string {
  const out: string[] = [];
  for (let s = 1; s <= sections; s++) {
    out.push(`第${s}章 主题${s}`);
    for (let p = 1; p <= parasPerSection; p++) out.push(`这是第${s}章的第${p}段内容，用于测试结构感知分块。`.repeat(4));
  }
  return out.join('\n');
}

describe('estimateTokens', () => {
  it('counts CJK ≈ 1 token per char and Latin ≈ 4 chars per token', () => {
    expect(estimateTokens('')).toBe(0);
    expect(estimateTokens('中文测试')).toBe(4);
    expect(estimateTokens('abcdefgh')).toBe(2);
    expect(estimateTokens('你好 world')).toBe(2 + Math.ceil(5 / 4 + 1 / 8));
  });
});

describe('isHeading / safeCut', () => {
  it('recognises common heading styles', () => {
    for (const h of ['# 标题', '## Intro', '第三章 方法', '一、背景', '1.2 Results', '（二）结论', 'Chapter 4 Data']) expect(isHeading(h)).toBe(true);
    for (const p of ['这是一个普通的句子。', '', '1. 这是一个列表项但以句号结尾。']) expect(isHeading(p)).toBe(false);
  });

  it('never cuts between surrogates', () => {
    const s = 'ab😀cd';
    expect(safeCut(s, 3)).toBe(2);
    expect(safeCut(s, 4)).toBe(4);
    expect(safeCut(s, 0)).toBe(0);
    expect(safeCut(s, 99)).toBe(s.length);
  });
});

describe('chunkText', () => {
  it('passes short text through as a single chunk', () => {
    const chunks = chunkText('短文本。\n第二行。', 1000);
    expect(chunks).toHaveLength(1);
    expect(chunks[0]).toMatchObject({ index: 0, start: 0, end: 9, chars: 9 });
    expect(chunkText('', 1000)).toEqual([]);
    expect(exceedsBudget('x'.repeat(600), 1000)).toBe(false);
  });

  it('splits on paragraph boundaries, prefers headings and reassembles exactly', () => {
    const doc = longDoc();
    const chunks = chunkText(doc, 2000);
    expect(chunks.length).toBeGreaterThan(3);
    expect(chunks.map((c) => c.text).join('')).toBe(doc);
    for (const c of chunks) {
      expect(c.chars).toBeLessThanOrEqual(2000);
      expect(c.start === 0 || doc[c.start - 1] === '\n').toBe(true);
      expect(c.tokens).toBe(estimateTokens(c.text));
    }
    // each chapter heading begins a chunk (sections are ~1.2k chars, budget 2k)
    const starts = chunks.map((c) => doc.slice(c.start, c.start + 6));
    expect(starts.filter((s) => /^第\d章/.test(s)).length).toBeGreaterThanOrEqual(5);
    expect(chunks[0].heading).toBe('第1章 主题1');
  });

  it('safely splits an oversized single paragraph at sentence ends without breaking surrogate pairs', () => {
    const sentence = '这是一句包含表情😀的测试句子。';
    const para = sentence.repeat(200); // one paragraph, ~3.2k UTF-16 units
    const chunks = chunkText(para, 1000);
    expect(chunks.length).toBeGreaterThan(2);
    expect(chunks.map((c) => c.text).join('')).toBe(para);
    for (const c of chunks) {
      expect(c.chars).toBeLessThanOrEqual(1000);
      expect(c.text.endsWith('。') || c.end === para.length).toBe(true);
      expect(isLoneSurrogateEdge(c.text)).toBe(false);
    }
  });

  it('hard-cuts text without punctuation but never inside a surrogate pair', () => {
    const para = '😀'.repeat(1500); // 3000 code units, all surrogate pairs
    const chunks = chunkText(para, 999); // odd budget forces a cut that would land mid-pair
    expect(chunks.map((c) => c.text).join('')).toBe(para);
    for (const c of chunks) {
      expect(c.chars).toBeLessThanOrEqual(999);
      expect(isLoneSurrogateEdge(c.text)).toBe(false);
    }
  });

  it('enforces a minimum budget', () => {
    const chunks = chunkText('x'.repeat(2000), 10);
    expect(chunks[0].chars).toBe(500);
  });
});

describe('headTailWindow / selectRange', () => {
  it('keeps the head and tail within budget with an omission marker', () => {
    const doc = longDoc(10);
    const w = headTailWindow(doc, 3000);
    expect(w.headChars + w.tailChars).toBeLessThanOrEqual(3000);
    expect(w.omittedChars).toBe(doc.length - w.headChars - w.tailChars);
    expect(w.text.startsWith(doc.slice(0, w.headChars))).toBe(true);
    expect(w.text.endsWith(doc.slice(doc.length - w.tailChars))).toBe(true);
    expect(w.text).toContain(`中间省略 ${w.omittedChars} 字`);
    expect(headTailWindow('短', 3000)).toEqual({ text: '短', headChars: 1, tailChars: 0, omittedChars: 0 });
  });

  it('does not split surrogate pairs at the window edges', () => {
    const doc = '😀'.repeat(5000);
    const w = headTailWindow(doc, 1001);
    expect(isLoneSurrogateEdge(doc.slice(0, w.headChars))).toBe(false);
    expect(isLoneSurrogateEdge(doc.slice(doc.length - w.tailChars))).toBe(false);
  });

  it('selects a chunk or the window and describes it', () => {
    const doc = longDoc();
    const total = chunkText(doc, 2000).length;
    const second = selectRange(doc, { kind: 'chunk', index: 1 }, 2000);
    expect(second.range).toMatchObject({ kind: 'chunk', index: 1, total });
    expect(describeRange(second.range)).toBe(`第 2/${total} 段`);
    expect(() => selectRange(doc, { kind: 'chunk', index: 99 }, 2000)).toThrow(RangeError);
    const ht = selectRange(doc, { kind: 'headTail' }, 2000);
    expect(describeRange(ht.range)).toBe('首尾窗口');
    expect(describeRange(undefined)).toBe('');
  });
});

describe('ChatController long attachments', () => {
  const make = (text: string) => {
    const adapter = new MockDocumentAdapter(text);
    const chat = new ChatController({
      store: new ConversationStore(new MemoryStorage()),
      assistant: new DocumentAssistant(adapter, () => undefined),
      resolveConnector: () => undefined,
    });
    return { adapter, chat };
  };

  it('returns short documents as ready attachments with a token estimate', async () => {
    const { chat } = make('短文档。');
    const prepared = await chat.prepareAttachment('document');
    expect(prepared).toMatchObject({ attachment: { kind: 'document', text: '短文档。', chars: 4, tokens: 4 } });
  });

  it('returns long documents and selections as chunk plans, then attaches a chosen range', async () => {
    const doc = longDoc(30); // ~45k chars: bigger than the 20k legacy cap and the default budget
    const { adapter, chat } = make(doc);
    const prepared = await chat.prepareAttachment('document');
    if (!('long' in prepared)) throw new Error('expected a long plan');
    expect(prepared.long.chars).toBe(doc.length);
    expect(prepared.long.budget).toBe(DEFAULT_CONTEXT_BUDGET);
    expect(prepared.long.chunks.length).toBeGreaterThan(3);

    const a = attachmentFromRange(prepared.long, { kind: 'chunk', index: 2 });
    expect(a).toMatchObject({ kind: 'document', totalChars: doc.length, range: { kind: 'chunk', index: 2, total: prepared.long.chunks.length } });
    expect(a.text).toBe(prepared.long.chunks[2].text);
    const scope = describeAttachmentScope(a)!;
    expect(scope).toContain(`第 3/${prepared.long.chunks.length} 段`);
    const rendered = renderUserTurn({ id: 'u', role: 'user', content: '总结', createdAt: 0, attachments: [a] });
    expect(rendered.startsWith('【挂载范围】文档第 3/')).toBe(true);
    expect(rendered).toContain('<document>');

    const ht = attachmentFromRange({ ...prepared.long, budget: 4000 }, { kind: 'headTail' });
    expect(ht.chars).toBeLessThanOrEqual(4000 + 40);
    expect(describeAttachmentScope(ht)).toContain('首尾窗口');

    adapter.select(0, doc.length);
    const sel = await chat.prepareAttachment('selection', 8000);
    expect('long' in sel && sel.long.kind).toBe('selection');
    await expect(make('x').chat.prepareAttachment('selection')).rejects.toThrow('当前没有选中文本');
  });
});

describe('persisted attachment ranges', () => {
  it('drops malformed ranges when loading conversations', () => {
    const storage = new MemoryStorage();
    const att = (range: unknown) => ({ id: String(Math.random()), kind: 'document', text: 'x', chars: 1, range });
    storage.setItem(
      'office-ai-addin.conversations.v1',
      JSON.stringify({
        activeId: 'c',
        conversations: [
          { id: 'c', title: 't', createdAt: 0, updatedAt: 0, messages: [{ id: 'u', role: 'user', content: 'q', createdAt: 0, attachments: [att({ kind: 'chunk', index: 1, total: 3, start: 0, end: 1 }), att('bogus'), att({ kind: 'chunk', index: -1 })] }] },
        ],
      }),
    );
    const atts = new ConversationStore(storage).get('c')!.messages[0].attachments!;
    expect(atts[0].range).toMatchObject({ kind: 'chunk', index: 1 });
    expect(atts[1].range).toBeUndefined();
    expect(atts[2].range).toBeUndefined();
  });
});
