import type { CellValue, ExcelRangeData } from './types';

export const MAX_CELLS = 10000;
export function unfence(text: string): string {
  return text.trim().replace(/^```[^\n]*\n([\s\S]*?)\n```$/, '$1').trim();
}
export function fromTsv(text: string): string[][] {
  return text.replace(/\r\n?/g, '\n').replace(/\n+$/, '').split('\n').map((line) => line.split('\t'));
}
function markdownRow(line: string): string[] {
  return line.trim().replace(/^\|/, '').replace(/(?<!\\)\|$/, '').split(/(?<!\\)\|/).map((v) => v.trim().replace(/\\\|/g, '|'));
}
/** Tables are literal data by default; only a standalone = expression is executable. */
export function parseExcelData(input: string, allowFormulas = false): { grid: CellValue[][]; formula: boolean } {
  const text = input.trim().startsWith('```') ? unfence(input) : input.replace(/\r\n?/g, '\n').replace(/\n+$/, '');
  if (!text.trim()) throw new Error('没有可写入的表格或公式');
  const formula = text.trim().startsWith('=') && !/[\n\t]/.test(text);
  let rows: unknown;
  if (text.trim().startsWith('[')) {
    try { rows = JSON.parse(text); } catch { throw new Error('JSON 表格格式无效，需要二维数组'); }
  } else {
    const lines = text.split(/\r?\n/);
    if (lines.length > 1 && markdownRow(lines[1]).every((c) => /^:?-{3,}:?$/.test(c))) {
      rows = [markdownRow(lines[0]), ...lines.slice(2).map(markdownRow)];
    } else rows = fromTsv(formula ? text.trim() : text);
  }
  if (!Array.isArray(rows) || !rows.length || rows.some((r) => !Array.isArray(r) || !r.length)) throw new Error('表格必须是非空二维数组');
  if (rows.length > MAX_CELLS) throw new Error('单次最多写入 10000 个单元格');
  const width = rows.reduce((max: number, r: unknown[]) => Math.max(max, r.length), 0);
  if (rows.length * width > MAX_CELLS) throw new Error('单次最多写入 10000 个单元格');
  const grid = rows.map((row: unknown[]) => Array.from({ length: width }, (_, i): CellValue => {
    const v = row[i] ?? '';
    if (!['string', 'number', 'boolean'].includes(typeof v) || (typeof v === 'number' && !Number.isFinite(v))) throw new Error('单元格仅支持文本、有限数字、布尔值或 null');
    if (typeof v === 'string') {
      if (v.length > 32767) throw new Error('单元格文本超过 Excel 的 32767 字符限制');
      if ((formula || allowFormulas) && v.startsWith('=')) {
        if (/[\[\]|]|\b(?:WEBSERVICE|HYPERLINK|RTD|IMAGE|STOCKHISTORY|CALL|REGISTER\.ID|EXEC|EVALUATE)\s*\(/i.test(v)) throw new Error('公式包含外部引用或外部数据函数，请在 Excel 中手动确认');
        return v;
      }
      return /^\s*[=+@-]/.test(v) ? "'" + v : v;
    }
    return v as CellValue;
  }));
  return { grid, formula: formula || allowFormulas };
}
export function serializeExcelRange(data: ExcelRangeData): string {
  const escape = (v: CellValue) => String(v).replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
  const width = data.values[0]?.length ?? 0;
  const table = [Array.from({ length: width }, (_, i) => '列 ' + (i + 1)), Array(width).fill('---'), ...data.values]
    .map((r) => '| ' + r.map(escape).join(' | ') + ' |').join('\n');
  return '工作表: ' + data.worksheet + '\n区域: ' + data.address + ' (' + data.rowCount + ' 行 × ' + data.columnCount + ' 列)' +
    (data.truncated ? '\n[仅显示前 100 行、前 50 列]' : '') + '\n' + table + '\nvalues: ' + JSON.stringify(data.values) + '\nformulas: ' + JSON.stringify(data.formulas);
}
