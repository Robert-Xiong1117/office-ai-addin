import { describe, expect, it } from 'vitest';
import { applyOps, countChars, diffText, tokenize } from '../src/core/diff';

const roundTrip = (a: string, b: string, opts = {}) => {
  const r = diffText(a, b, opts);
  expect(applyOps(r.ops, 'before')).toBe(a);
  expect(applyOps(r.ops, 'after')).toBe(b);
  return r;
};

describe('tokenize', () => {
  it('splits mixed Chinese / English at word level and keeps the text intact', () => {
    const text = '使用 GPT-4o 模型，提升 30% 效率。';
    const tokens = tokenize(text, 'word');
    expect(tokens.join('')).toBe(text);
    expect(tokens).toContain('GPT');
    expect(tokens).toContain('4o');
    expect(tokens).toContain('使');
    expect(tokens).toContain('30');
  });

  it('keeps surrogate pairs whole at character level and splits paragraphs with their newline', () => {
    expect(tokenize('a😀b', 'char')).toEqual(['a', '😀', 'b']);
    expect(tokenize('一\n二\n三', 'paragraph')).toEqual(['一\n', '二\n', '三']);
    expect(tokenize('', 'word')).toEqual([]);
  });

  it('counts code points', () => {
    expect(countChars('ab😀中')).toBe(4);
  });
});

describe('diffText', () => {
  it('handles empty strings', () => {
    expect(diffText('', '')).toMatchObject({ ops: [], stats: { inserted: 0, deleted: 0, unchanged: 0 } });
    expect(roundTrip('', '新增内容').ops).toEqual([{ type: 'insert', text: '新增内容' }]);
    expect(roundTrip('删除内容', '').ops).toEqual([{ type: 'delete', text: '删除内容' }]);
  });

  it('reports identical text as unchanged', () => {
    const r = roundTrip('一样的文字', '一样的文字');
    expect(r.ops).toEqual([{ type: 'equal', text: '一样的文字' }]);
    expect(r.stats).toEqual({ inserted: 0, deleted: 0, unchanged: 5 });
  });

  it('detects pure insertions', () => {
    const r = roundTrip('The fox jumps.', 'The quick fox jumps.');
    expect(r.ops).toEqual([
      { type: 'equal', text: 'The ' },
      { type: 'insert', text: 'quick ' },
      { type: 'equal', text: 'fox jumps.' },
    ]);
    expect(r.stats).toMatchObject({ inserted: 6, deleted: 0 });
  });

  it('detects pure deletions', () => {
    const r = roundTrip('这是一个非常重要的句子。', '这是一个重要的句子。');
    expect(r.ops.filter((o) => o.type !== 'equal')).toEqual([{ type: 'delete', text: '非常' }]);
    expect(r.stats).toMatchObject({ inserted: 0, deleted: 2 });
  });

  it('diffs mixed Chinese and English with deletions before insertions', () => {
    const r = roundTrip('我们使用 React 框架开发插件。', '我们采用 Vue 框架开发 Office 插件。');
    const changed = r.ops.filter((o) => o.type !== 'equal');
    expect(changed).toEqual([
      { type: 'delete', text: '使' },
      { type: 'insert', text: '采' },
      { type: 'delete', text: 'React' },
      { type: 'insert', text: 'Vue' },
      { type: 'insert', text: ' Office ' },
    ]);
    expect(r.stats).toEqual({ inserted: 12, deleted: 6, unchanged: r.stats.unchanged });
    expect(r.granularity).toBe('word');
  });

  it('supports character and paragraph granularity', () => {
    const c = roundTrip('colour', 'color', { granularity: 'char' });
    expect(c.ops).toEqual([
      { type: 'equal', text: 'colo' },
      { type: 'delete', text: 'u' },
      { type: 'equal', text: 'r' },
    ]);
    const p = roundTrip('第一段\n第二段\n第三段', '第一段\n第二段（改）\n第三段', { granularity: 'paragraph' });
    expect(p.ops).toEqual([
      { type: 'equal', text: '第一段\n' },
      { type: 'delete', text: '第二段\n' },
      { type: 'insert', text: '第二段（改）\n' },
      { type: 'equal', text: '第三段' },
    ]);
  });

  it('does not split emoji at character level', () => {
    const r = roundTrip('好😀', '好😃', { granularity: 'char' });
    expect(r.ops).toEqual([
      { type: 'equal', text: '好' },
      { type: 'delete', text: '😀' },
      { type: 'insert', text: '😃' },
    ]);
    expect(r.stats).toMatchObject({ inserted: 1, deleted: 1 });
  });

  it('coarsens granularity when the edit budget is exceeded', () => {
    const a = Array.from({ length: 40 }, (_, i) => `para ${i} alpha beta`).join('\n');
    const b = Array.from({ length: 40 }, (_, i) => (i % 2 ? `para ${i} gamma delta` : `para ${i} alpha beta`)).join('\n');
    const r = roundTrip(a, b, { granularity: 'char', maxEdits: 50 });
    expect(r.coarsened).toBe(true);
    expect(['word', 'paragraph']).toContain(r.granularity);
    expect(r.degraded).toBe(false);
  });

  it('degrades to a whole replacement under the complexity guard', () => {
    const a = Array.from({ length: 300 }, (_, i) => `a${i}\n`).join('');
    const b = Array.from({ length: 300 }, (_, i) => `b${i}\n`).join('');
    const r = roundTrip(a, b, { maxEdits: 20 });
    expect(r.degraded).toBe(true);
    expect(r.ops).toEqual([
      { type: 'delete', text: a },
      { type: 'insert', text: b },
    ]);
  });

  it('stays fast and recursion-free on large texts', () => {
    const para = '人工智能正在改变人们撰写和编辑文档的方式，The quick brown fox jumps over the lazy dog. ';
    const a = Array.from({ length: 2000 }, (_, i) => `${i}. ${para}\n`).join(''); // ~150k chars
    const b = a.replace('500. ', '500. 新增句子。').replace(/1500\. [^\n]*\n/, '');
    const t0 = performance.now();
    const r = roundTrip(a, b);
    const ms = performance.now() - t0;
    expect(r.granularity).toBe('paragraph'); // over maxFineChars → paragraph level directly
    expect(r.stats.inserted).toBeGreaterThan(0);
    expect(r.stats.deleted).toBeGreaterThan(0);
    expect(ms).toBeLessThan(2000);

    // completely different large inputs: bounded work, degraded result
    const x = 'x\n'.repeat(50_000);
    const y = 'y\n'.repeat(50_000);
    const t1 = performance.now();
    const big = diffText(x, y);
    expect(performance.now() - t1).toBeLessThan(3000);
    expect(big.degraded).toBe(true);
  });
});
