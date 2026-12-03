import type { CellModel, FilterCond, FilterOp, SheetModel, SortState, ViewState } from '../types';
import { cellName, cellText, columnName, isEmptyCell, isDateFormat, parseDateInput } from '../utils';
import { getCell } from './workbook';
import { styleToCss } from './styles';

const collator = new Intl.Collator('zh-CN', { numeric: true, sensitivity: 'base' });

const MAX_STYLE_CELLS = 20000;

export const FILTER_OP_LABELS: Record<FilterOp, string> = {
  contains: '包含',
  notContains: '不包含',
  eq: '等于',
  neq: '不等于',
  gt: '大于',
  gte: '大于等于',
  lt: '小于',
  lte: '小于等于',
  empty: '为空',
  notEmpty: '非空',
};

export interface ViewBuild {
  data: string[][];
  viewRows: number[] | null;
  rows: number;
  cols: number;
  merges: Record<string, [number, number]>;
  styles: Record<string, string>;
  stylesTruncated: boolean;
  hasView: boolean;
  headerRows: number;
  emptyResult: boolean;
}

export function hasActiveView(view: ViewState): boolean {
  return !!view.sort || view.filters.length > 0;
}

interface SortKey {
  blank: boolean;
  num: number | null;
  text: string;
}

function sortKey(cell: CellModel | null): SortKey {
  if (isEmptyCell(cell) || cellText(cell) === '') {
    return { blank: true, num: null, text: '' };
  }
  const text = cellText(cell);
  if (cell && (cell.t === 'n' || cell.t === 'b')) {
    let n = NaN;
    if (typeof cell.v === 'number') n = cell.v;
    else if (cell.v === true) n = 1;
    else if (cell.v === false) n = 0;
    if (Number.isFinite(n)) return { blank: false, num: n, text };
  }
  return { blank: false, num: null, text };
}

function numericForFilter(cell: CellModel | null): number | null {
  if (!cell) return null;
  if (cell.t === 'n' && typeof cell.v === 'number') return cell.v;
  if (cell.t === 'b') return cell.v === true ? 1 : 0;
  const text = cellText(cell).trim();
  if (!text) return null;
  const n = Number(text.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}

function queryNumberForCell(cell: CellModel | null, q: string): number | null {
  const s = q.trim();
  if (!s) return null;
  if (cell && cell.t === 'n' && isDateFormat(cell.z)) {
    const serial = parseDateInput(s);
    if (serial != null) return serial;
    const n = Number(s);
    return Number.isFinite(n) ? n : null;
  }
  const n = Number(s.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}

export function matchesFilter(cell: CellModel | null, cond: FilterCond): boolean {
  const text = cellText(cell);
  const q = cond.value;
  const lowerText = text.trim().toLowerCase();
  const lowerQ = q.trim().toLowerCase();
  switch (cond.op) {
    case 'contains':
      return lowerQ === '' ? true : lowerText.includes(lowerQ);
    case 'notContains':
      return lowerQ === '' ? true : !lowerText.includes(lowerQ);
    case 'empty':
      return isEmptyCell(cell) || text === '';
    case 'notEmpty':
      return !isEmptyCell(cell) && text !== '';
    case 'eq':
    case 'neq': {
      let equal = lowerText === lowerQ;
      const a = numericForFilter(cell);
      const b = queryNumberForCell(cell, q);
      if (a != null && b != null) equal = a === b;
      return cond.op === 'eq' ? equal : !equal;
    }
    case 'gt':
    case 'gte':
    case 'lt':
    case 'lte': {
      const a = numericForFilter(cell);
      const b = queryNumberForCell(cell, q);
      if (a != null && b != null) {
        if (cond.op === 'gt') return a > b;
        if (cond.op === 'gte') return a >= b;
        if (cond.op === 'lt') return a < b;
        return a <= b;
      }
      if (a != null || b != null) return false;
      const cmp = collator.compare(lowerText, lowerQ);
      if (cond.op === 'gt') return cmp > 0;
      if (cond.op === 'gte') return cmp >= 0;
      if (cond.op === 'lt') return cmp < 0;
      return cmp <= 0;
    }
    default:
      return true;
  }
}

function sortRows(sheet: SheetModel, rows: number[], sort: SortState): number[] {
  const keyed = rows.map((row, i) => ({
    row,
    i,
    key: sortKey(getCell(sheet, row, sort.col)),
  }));
  keyed.sort((a, b) => {
    if (a.key.blank && b.key.blank) return a.i - b.i;
    if (a.key.blank) return 1;
    if (b.key.blank) return -1;
    let cmp = 0;
    if (a.key.num != null && b.key.num != null) cmp = a.key.num - b.key.num;
    else cmp = collator.compare(a.key.text, b.key.text);
    if (cmp === 0) cmp = a.i - b.i;
    return sort.dir === 'asc' ? cmp : -cmp;
  });
  return keyed.map((k) => k.row);
}

/** 计算视图行映射；null 表示原序 */
export function computeViewRows(sheet: SheetModel): number[] | null {
  const view = sheet.view;
  if (!hasActiveView(view)) return null;
  const fixed = Math.max(0, Math.min(view.headerRows, sheet.maxRow + 1));
  const rows: number[] = [];
  for (let r = fixed; r <= sheet.maxRow; r += 1) {
    const ok = view.filters.every((f) => matchesFilter(getCell(sheet, r, f.col), f));
    if (ok) rows.push(r);
  }
  const sorted = view.sort ? sortRows(sheet, rows, view.sort) : rows;
  const fixedRows: number[] = [];
  for (let r = 0; r < fixed; r += 1) fixedRows.push(r);
  return fixedRows.concat(sorted);
}

export function refreshViewRows(sheet: SheetModel): void {
  sheet.view.viewRows = computeViewRows(sheet);
}

export function modelRowAt(sheet: SheetModel, viewRow: number): number {
  const rows = sheet.view.viewRows;
  if (!rows) return viewRow;
  return rows[viewRow] ?? -1;
}

function displayValue(cell: CellModel | null, showFormulas: boolean): string {
  if (!cell) return '';
  // 不输出前导 '='，否则 jspreadsheet 会把它当作公式重新计算
  if (showFormulas && cell.f) return cell.f;
  if (cell.w != null) return cell.w;
  if (cell.v == null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

export interface BuildViewOptions {
  showFormulas?: boolean;
  maxStyleCells?: number;
}

export function buildView(sheet: SheetModel, options: BuildViewOptions = {}): ViewBuild {
  const showFormulas = options.showFormulas ?? false;
  const hasView = hasActiveView(sheet.view);
  const viewRows = hasView ? computeViewRows(sheet) : null;
  const headerRows = sheet.view.headerRows;
  const cols = Math.max(1, sheet.maxCol + 1);

  const modelRows: number[] = [];
  if (viewRows) {
    if (viewRows.length) modelRows.push(...viewRows);
    else modelRows.push(-1); // 空结果仍给网格一行空白，配合遮罩提示
  } else {
    const count = Math.max(1, sheet.maxRow + 1);
    for (let r = 0; r < count; r += 1) modelRows.push(r);
  }

  const data: string[][] = modelRows.map((r) => {
    const out: string[] = new Array(cols);
    for (let c = 0; c < cols; c += 1) {
      out[c] = r < 0 ? '' : displayValue(getCell(sheet, r, c), showFormulas);
    }
    return out;
  });

  const merges: Record<string, [number, number]> = {};
  if (!hasView) {
    for (const [addr, span] of sheet.merges) {
      merges[addr] = [span[0], span[1]];
    }
  }

  let styled = 0;
  for (const row of sheet.cells.values()) {
    for (const cell of row.values()) if (cell.s) styled += 1;
  }
  const limit = options.maxStyleCells ?? MAX_STYLE_CELLS;
  const stylesTruncated = styled > limit;
  const styles: Record<string, string> = {};
  if (!stylesTruncated) {
    if (viewRows) {
      const yByModel = new Map<number, number>();
      viewRows.forEach((r, y) => yByModel.set(r, y));
      for (const [r, row] of sheet.cells) {
        const y = yByModel.get(r);
        if (y == null) continue;
        for (const [c, cell] of row) {
          if (c > sheet.maxCol) continue;
          const css = styleToCss(cell.s);
          if (css) styles[cellName(y, c)] = css;
        }
      }
    } else {
      for (const [r, row] of sheet.cells) {
        for (const [c, cell] of row) {
          const css = styleToCss(cell.s);
          if (css) styles[cellName(r, c)] = css;
        }
      }
    }
  }

  return {
    data,
    viewRows,
    rows: data.length,
    cols,
    merges,
    styles,
    stylesTruncated,
    hasView,
    headerRows,
    emptyResult:
      hasView &&
      viewRows != null &&
      viewRows.length === Math.min(Math.max(0, headerRows), sheet.maxRow + 1),
  };
}

interface RowStats {
  nonEmpty: number;
  text: number;
  other: number;
}

function rowStats(sheet: SheetModel, row: number): RowStats {
  const stats: RowStats = { nonEmpty: 0, text: 0, other: 0 };
  for (let c = 0; c <= sheet.maxCol; c += 1) {
    const cell = getCell(sheet, row, c);
    if (isEmptyCell(cell) || cellText(cell) === '') continue;
    stats.nonEmpty += 1;
    if (cell!.t === 's') stats.text += 1;
    else stats.other += 1;
  }
  return stats;
}

/** 该行是否像表头：非空单元格全为文本，且下方出现数字/日期或文本明显更多 */
function isHeaderLike(sheet: SheetModel, row: number): boolean {
  if (row < 0 || row >= sheet.maxRow) return false; // 下方必须有数据
  const head = rowStats(sheet, row);
  if (head.nonEmpty === 0 || head.other > 0) return false;
  if (sheet.maxCol > 0 && head.nonEmpty < 2) return false;

  const limit = Math.min(sheet.maxRow, row + 10);
  let bodyNumeric = 0;
  let bodyText = 0;
  for (let r = row + 1; r <= limit; r += 1) {
    const body = rowStats(sheet, r);
    bodyNumeric += body.other;
    bodyText += body.text;
  }
  return bodyNumeric > 0 || bodyText >= head.nonEmpty * 2;
}

/**
 * 自动判断前几行是标题：报表标题行（整行只有一处内容）+ 表头行；
 * 返回固定行数（0 = 无标题，1 = 只有表头或标题，2 = 标题 + 表头）。
 */
export function detectHeaderRows(sheet: SheetModel): number {
  if (sheet.maxRow < 1) return 0;
  let row = 0;
  const first = rowStats(sheet, 0);
  const titleMerge = sheet.merges.get(cellName(0, 0));
  // 合并的报表标题行，或整行只有一处内容
  const isTitle = !!titleMerge && titleMerge[0] >= 2;
  if (sheet.maxCol >= 1 && (isTitle || first.nonEmpty <= 1)) row = 1;
  if (isHeaderLike(sheet, row)) return row + 1;
  return row;
}

export function columnLabel(sheet: SheetModel, col: number, headerRows: number): string {
  if (headerRows > 0 && sheet.maxRow >= 0) {
    const row = Math.min(headerRows - 1, sheet.maxRow);
    const text = cellText(getCell(sheet, row, col)).trim();
    if (text) return text;
  }
  return columnName(col);
}

export function columnOptions(sheet: SheetModel, headerRows: number): Array<{ label: string; value: number }> {
  const count = Math.max(1, sheet.maxCol + 1);
  const out: Array<{ label: string; value: number }> = [];
  for (let c = 0; c < count; c += 1) {
    out.push({ label: `${columnName(c)} · ${columnLabel(sheet, c, headerRows)}`, value: c });
  }
  return out;
}

export function activeFilterCount(sheet: SheetModel): number {
  return sheet.view.filters.length + (sheet.view.sort ? 1 : 0);
}