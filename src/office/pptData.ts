import { unfence } from './excelData';
export interface SlideDraft { title: string; bullets: string[] }
/** JSON array (or {slides: []}), or # headings / --- page breaks. */
export function parseSlideOutline(input: string): SlideDraft[] {
  const text = unfence(input);
  let slides: unknown;
  if (/^[\[{]/.test(text)) {
    try { const data = JSON.parse(text); slides = Array.isArray(data) ? data : data.slides; }
    catch { throw new Error('幻灯片 JSON 格式无效'); }
  } else {
    const result: SlideDraft[] = [];
    let current: SlideDraft | undefined;
    for (const raw of text.split(/\r?\n/)) {
      const line = raw.trim();
      if (!line) continue;
      if (/^---+$/.test(line)) { current = undefined; continue; }
      if (/^#{1,2}\s+/.test(line) || !current) {
        current = { title: line.replace(/^#{1,2}\s+/, ''), bullets: [] };
        result.push(current);
      } else current.bullets.push(line.replace(/^(?:[-*•]|\d+[.)])\s+/, ''));
    }
    slides = result;
  }
  if (!Array.isArray(slides) || !slides.length || slides.length > 30) throw new Error('请提供 1–30 页幻灯片大纲');
  return slides.map((s) => {
    if (!s || typeof s.title !== 'string' || !s.title.trim() || !Array.isArray(s.bullets) || s.bullets.some((b: unknown) => typeof b !== 'string')) throw new Error('每页需要 title 文本和 bullets 文本数组');
    if (s.title.length > 500 || s.bullets.length > 20 || s.bullets.some((b: string) => b.length > 2000)) throw new Error('单页内容过长，请精简标题和要点');
    return { title: s.title.trim(), bullets: [...s.bullets] };
  });
}
