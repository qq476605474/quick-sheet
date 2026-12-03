import type { CellModel } from './types';
import { cellText } from './utils';

function field(value: string, delimiter: string): string {
  const needsQuote =
    value.includes(delimiter) || value.includes('"') || value.includes('\n') || value.includes('\r');
  if (!needsQuote) return value;
  return `"${value.replace(/"/g, '""')}"`;
}

/** 内部单元格矩形 → TSV 文本，供系统剪贴板与其他程序交换 */
export function serializeCellsToTsv(cells: Array<Array<CellModel | null>>): string {
  return cells
    .map((row) => row.map((cell) => field(cellText(cell), '\t')).join('\t'))
    .join('\n');
}

/** 解析剪贴板文本（TSV/CSV 风格，支持双引号转义）；返回纯文本单元格矩阵 */
export function parseClipboardText(text: string): CellModel[][] {
  const clean = text.replace(/\r\n?/g, '\n');
  const rows: CellModel[][] = [];
  let row: CellModel[] = [];
  let value = '';
  let quoted = false;
  let i = 0;
  const pushCell = () => {
    row.push({ v: value, t: 's', w: value });
    value = '';
  };
  const pushRow = () => {
    pushCell();
    rows.push(row);
    row = [];
  };
  while (i < clean.length) {
    const ch = clean[i];
    if (quoted) {
      if (ch === '"') {
        if (clean[i + 1] === '"') {
          value += '"';
          i += 2;
          continue;
        }
        quoted = false;
        i += 1;
        continue;
      }
      value += ch;
      i += 1;
      continue;
    }
    if (ch === '"' && value === '') {
      quoted = true;
      i += 1;
      continue;
    }
    if (ch === '\t') {
      pushCell();
      i += 1;
      continue;
    }
    if (ch === '\n') {
      pushRow();
      i += 1;
      continue;
    }
    value += ch;
    i += 1;
  }
  if (value !== '' || row.length) pushRow();
  // 去掉末尾换行造成的空行
  while (rows.length > 0 && rows[rows.length - 1].length === 1 && String(rows[rows.length - 1][0].v) === '') {
    rows.pop();
  }
  return rows;
}