import type { CellModel } from './types';
import { cloneStyle } from './model/styles';

export function columnName(index: number): string {
  let n = index + 1;
  let out = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    out = String.fromCharCode(65 + m) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function cellName(row: number, col: number): string {
  return `${columnName(col)}${row + 1}`;
}

export interface CellCoord {
  row: number;
  col: number;
}

export function decodeCellName(addr: string): CellCoord | null {
  const m = /^([A-Za-z]+)(\d+)$/.exec(addr.trim());
  if (!m) return null;
  const letters = m[1].toUpperCase();
  let col = 0;
  for (const ch of letters) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { row: Number(m[2]) - 1, col: col - 1 };
}

const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);
const DAY_MS = 86400000;

/** Excel 日期序列号（1900 日期系统）→ JS Date；使用 UTC 避免夏令时干扰 */
export function serialToDate(serial: number): Date {
  return new Date(EXCEL_EPOCH_UTC + Math.round(serial * DAY_MS));
}

/** JS Date 的“墙上时间” → Excel 日期序列号 */
export function dateToSerial(date: Date): number {
  const utc = Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate(),
    date.getHours(),
    date.getMinutes(),
    date.getSeconds(),
    date.getMilliseconds(),
  );
  return (utc - EXCEL_EPOCH_UTC) / DAY_MS;
}

export function isDateFormat(z?: string): boolean {
  if (!z) return false;
  const clean = z
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/\\./g, '');
  if (!/[ymdhs]/i.test(clean)) return false;
  // 纯数字格式（如 0.00、#,##0）不算日期
  if (/^[0#?,.%E+\-\s/]+$/i.test(clean)) return false;
  return true;
}

/** 识别用户输入的日期；只接受明确的年月日形式，避免把普通数字当日期 */
export function parseDateInput(raw: string): number | null {
  const s = raw.trim();
  const m =
    /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s) ||
    /^(\d{4})年(\d{1,2})月(\d{1,2})日$/.exec(s);
  if (!m) return null;
  const date = new Date(
    Number(m[1]),
    Number(m[2]) - 1,
    Number(m[3]),
    Number(m[4] ?? 0),
    Number(m[5] ?? 0),
    Number(m[6] ?? 0),
  );
  if (Number.isNaN(date.getTime())) return null;
  if (date.getFullYear() !== Number(m[1]) || date.getMonth() !== Number(m[2]) - 1 || date.getDate() !== Number(m[3])) {
    return null;
  }
  return dateToSerial(date);
}

export function looksNumeric(raw: string): boolean {
  const s = raw.trim();
  if (!s) return false;
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(s)) return false;
  // 前导零（如工号 00123）按文本处理
  if (/^[-+]?0\d+$/.test(s)) return false;
  return Number.isFinite(Number(s));
}

export function cellText(cell: CellModel | null | undefined): string {
  if (!cell) return '';
  if (cell.w != null && cell.w !== '') return cell.w;
  if (cell.v == null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

export function isEmptyCell(cell: CellModel | null | undefined): boolean {
  if (!cell) return true;
  if (cell.f) return false;
  if (cell.v == null) return true;
  return typeof cell.v === 'string' && cell.v === '';
}

export function cloneCell(cell: CellModel | null): CellModel | null {
  if (!cell) return null;
  return {
    ...cell,
    s: cloneStyle(cell.s),
  };
}

export function cellsEqual(a: CellModel | null, b: CellModel | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.v === b.v &&
    a.t === b.t &&
    (a.w ?? '') === (b.w ?? '') &&
    (a.f ?? '') === (b.f ?? '') &&
    (a.z ?? '') === (b.z ?? '') &&
    JSON.stringify(a.s ?? null) === JSON.stringify(b.s ?? null)
  );
}

export function extensionOf(path: string): string {
  const name = path.split(/[\\/]/).pop() ?? '';
  const i = name.lastIndexOf('.');
  return i >= 0 ? name.slice(i + 1).toLowerCase() : '';
}

export function fileBaseName(path: string): string {
  const name = path.split(/[\\/]/).pop() ?? path;
  const i = name.lastIndexOf('.');
  return i > 0 ? name.slice(0, i) : name;
}

export function fileNameOf(path: string): string {
  return path.split(/[\\/]/).pop() ?? path;
}

export function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

/** Excel 工作表命名规则；返回错误文案或 null */
export function validateSheetName(name: string, existing: string[], editingId?: string, currentName?: string): string | null {
  const trimmed = name.trim();
  if (!trimmed) return '工作表名称不能为空';
  if (trimmed.length > 31) return '工作表名称不能超过 31 个字符';
  if (/[\[\]:*?/\\]/.test(trimmed)) return '工作表名称不能包含 [ ] : * ? / \\';
  if (trimmed.startsWith("'") || trimmed.endsWith("'")) return "工作表名称不能以单引号开头或结尾";
  const lower = trimmed.toLowerCase();
  const clash = existing.some(
    (n) => n.toLowerCase() === lower && !(editingId && currentName && n === currentName),
  );
  if (clash) return '已存在同名工作表';
  return null;
}

export function pxToChars(px: number): number {
  return Math.max(2, Math.round(((px - 5) / 7) * 100) / 100);
}

export function charsToPx(chars: number): number {
  return Math.max(24, Math.round(chars * 7 + 5));
}