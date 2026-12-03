import { columnName } from '../utils';

/**
 * 行列结构变化时同步调整公式中的 A1 引用。
 *
 * 只处理同一工作表内的引用；带工作表名的跨表引用（Sheet1!A1、'表 1'!A1）
 * 会被原样保留，结构操作不会改动它们。Excel 在插入/删除行列时对
 * 引用的处理规则：
 * - 插入位置在引用之前：引用整体后移；
 * - 插入位置落在引用范围内部（含起点）：范围扩展，包含新行/列；
 * - 删除位置覆盖引用：单个引用变为 #REF!，范围则收缩或整体变为 #REF!。
 */

type Axis = 'row' | 'col';
type Mode = 'insert' | 'delete';

const MAX_COL = 16384;
const MAX_ROW = 1048576;
const REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/;

function columnIndex(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col - 1;
}

function singleIndex(value: number, mode: Mode, index: number, count: number): number | null {
  if (mode === 'insert') return value >= index ? value + count : value;
  if (value < index) return value;
  if (value < index + count) return null;
  return value - count;
}

function rangeIndices(
  start: number,
  end: number,
  mode: Mode,
  index: number,
  count: number,
): [number, number] | null {
  if (mode === 'insert') {
    if (start >= index) return [start + count, end + count];
    if (end >= index) return [start, end + count];
    return [start, end];
  }
  if (end < index) return [start, end];
  if (start >= index + count) return [start - count, end - count];
  const nextStart = start < index ? start : index;
  const nextEnd = end < index + count ? index - 1 : end - count;
  if (nextEnd < nextStart) return null;
  return [nextStart, nextEnd];
}

function translateToken(raw: string, axis: Axis, mode: Mode, index: number, count: number): string {
  const m = REF_RE.exec(raw);
  if (!m) return raw;
  const dcol1 = m[1];
  const col1 = columnIndex(m[2]);
  const drow1 = m[3];
  const row1 = Number(m[4]) - 1;
  if (col1 < 0 || col1 >= MAX_COL || row1 < 0 || row1 >= MAX_ROW) return raw;

  if (!m[6]) {
    if (axis === 'row') {
      const row = singleIndex(row1, mode, index, count);
      if (row == null) return '#REF!';
      return `${dcol1}${columnName(col1)}${drow1}${row + 1}`;
    }
    const col = singleIndex(col1, mode, index, count);
    if (col == null) return '#REF!';
    return `${dcol1}${columnName(col)}${drow1}${row1 + 1}`;
  }

  const dcol2 = m[5];
  const col2 = columnIndex(m[6]);
  const drow2 = m[7];
  const row2 = Number(m[8]) - 1;
  if (col2 < 0 || col2 >= MAX_COL || row2 < 0 || row2 >= MAX_ROW) return raw;

  if (axis === 'row') {
    const rows = rangeIndices(row1, row2, mode, index, count);
    if (!rows) return '#REF!';
    return `${dcol1}${columnName(col1)}${drow1}${rows[0] + 1}` +
      `:${dcol2}${columnName(col2)}${drow2}${rows[1] + 1}`;
  }
  const cols = rangeIndices(col1, col2, mode, index, count);
  if (!cols) return '#REF!';
  return `${dcol1}${columnName(cols[0])}${drow1}${row1 + 1}` +
    `:${dcol2}${columnName(cols[1])}${drow2}${row2 + 1}`;
}

/** 复制公式中的引号字符串（支持 "") 或工作表名（支持 ''） */
function copyQuoted(formula: string, start: number, quote: string): number {
  let i = start + 1;
  while (i < formula.length) {
    if (formula[i] === quote) {
      if (formula[i + 1] === quote) {
        i += 2;
        continue;
      }
      return i + 1;
    }
    i += 1;
  }
  return formula.length;
}

function isRefBoundary(prev: string | undefined): boolean {
  return !prev || !/[A-Za-z0-9_.$!]/.test(prev);
}

function isRefTail(next: string | undefined): boolean {
  return !next || !/[A-Za-z0-9_.(]/.test(next);
}

const COL_RANGE_RE = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9(])/;

function offsetCellToken(raw: string, rowDelta: number, colDelta: number): string {
  const m = REF_RE.exec(raw);
  if (!m) return raw;
  const dcol1 = m[1];
  const col1 = columnIndex(m[2]);
  const drow1 = m[3];
  const row1 = Number(m[4]) - 1;
  if (col1 < 0 || col1 >= MAX_COL || row1 < 0 || row1 >= MAX_ROW) return raw;

  const shiftCol = (col: number, abs: string): string | null => {
    const next = abs ? col : col + colDelta;
    if (next < 0 || next >= MAX_COL) return null;
    return `${abs}${columnName(next)}`;
  };
  const shiftRow = (row: number, abs: string): string | null => {
    const next = abs ? row : row + rowDelta;
    if (next < 0 || next >= MAX_ROW) return null;
    return `${abs}${next + 1}`;
  };

  const c1 = shiftCol(col1, dcol1);
  const r1 = shiftRow(row1, drow1);
  if (!c1 || !r1) return '#REF!';
  if (!m[6]) return `${c1}${r1}`;

  const col2 = columnIndex(m[6]);
  const row2 = Number(m[8]) - 1;
  if (col2 < 0 || col2 >= MAX_COL || row2 < 0 || row2 >= MAX_ROW) return raw;
  const c2 = shiftCol(col2, m[5]);
  const r2 = shiftRow(row2, m[7]);
  if (!c2 || !r2) return '#REF!';
  return `${c1}${r1}:${c2}${r2}`;
}

function offsetColumnRange(raw: string, colDelta: number): string {
  const m = COL_RANGE_RE.exec(raw);
  if (!m) return raw;
  const shift = (letters: string, abs: string): string | null => {
    const col = columnIndex(letters);
    if (col < 0 || col >= MAX_COL) return null;
    const next = abs ? col : col + colDelta;
    if (next < 0 || next >= MAX_COL) return null;
    return `${abs}${columnName(next)}`;
  };
  const a = shift(m[2], m[1]);
  const b = shift(m[4], m[3]);
  if (!a || !b) return '#REF!';
  return `${a}:${b}`;
}

/**
 * 复制/填充公式时平移相对引用：
 * - 带 $ 的行号/列标保持不动；
 * - 同一工作表内的 A1、A1:B2、A:A 引用按行列偏移；
 * - 引号字符串与跨工作表引用（Sheet1!A1、'表 1'!A1）原样保留。
 */
export function offsetFormula(formula: string, rowDelta: number, colDelta: number): string {
  if (!rowDelta && !colDelta) return formula;
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      const end = copyQuoted(formula, i, '"');
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "'") {
      const end = copyQuoted(formula, i, "'");
      out += formula.slice(i, end);
      i = end;
      if (formula[i] === '!') {
        out += '!';
        i += 1;
        const m = REF_RE.exec(formula.slice(i));
        if (m && isRefTail(formula.slice(i)[m[0].length])) {
          out += m[0];
          i += m[0].length;
        }
      }
      continue;
    }
    if (ch === '!') {
      out += ch;
      i += 1;
      const rest = formula.slice(i);
      const m = REF_RE.exec(rest);
      if (m && isRefTail(rest[m[0].length])) {
        out += m[0];
        i += m[0].length;
      }
      continue;
    }
    if (isRefBoundary(formula[i - 1])) {
      const rest = formula.slice(i);
      const m = REF_RE.exec(rest);
      if (m && isRefTail(rest[m[0].length])) {
        out += offsetCellToken(m[0], rowDelta, colDelta);
        i += m[0].length;
        continue;
      }
      const cm = COL_RANGE_RE.exec(rest);
      if (cm) {
        out += offsetColumnRange(cm[0], colDelta);
        i += cm[0].length;
        continue;
      }
    }
    out += ch;
    i += 1;
  }
  return out;
}

export function translateFormula(
  formula: string,
  axis: Axis,
  mode: Mode,
  index: number,
  count: number,
): string {
  let out = '';
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i];
    if (ch === '"') {
      const end = copyQuoted(formula, i, '"');
      out += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "'") {
      const end = copyQuoted(formula, i, "'");
      out += formula.slice(i, end);
      i = end;
      if (formula[i] === '!') {
        out += '!';
        i += 1;
        const rest = formula.slice(i);
        const m = REF_RE.exec(rest);
        if (m && isRefTail(rest[m[0].length])) {
          out += m[0];
          i += m[0].length;
        }
      }
      continue;
    }
    if (ch === '!') {
      out += ch;
      i += 1;
      const rest = formula.slice(i);
      const m = REF_RE.exec(rest);
      if (m && isRefTail(rest[m[0].length])) {
        out += m[0];
        i += m[0].length;
      }
      continue;
    }
    if (isRefBoundary(formula[i - 1])) {
      const rest = formula.slice(i);
      const m = REF_RE.exec(rest);
      if (m && isRefTail(rest[m[0].length])) {
        out += translateToken(m[0], axis, mode, index, count);
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i += 1;
  }
  return out;
}