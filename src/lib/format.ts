import * as XLSX from 'xlsx';
import type { CellModel, FileFormat } from './types';
import { isDateFormat, looksNumeric, parseDateInput, serialToDate } from './utils';

function ssfFormat(z: string | undefined, value: number): string | null {
  if (!z) return null;
  try {
    const out = XLSX.SSF.format(z, value);
    return typeof out === 'string' ? out : null;
  } catch {
    return null;
  }
}

export function formatNumber(value: number, z?: string): string {
  return ssfFormat(z, value) ?? String(value);
}

/** 供“自定义格式”校验：能被 SSF 解析且不抛错的格式才允许应用 */
export function isValidNumberFormat(z: string): boolean {
  const code = z.trim();
  if (!code || code.length > 255) return false;
  try {
    XLSX.SSF.format(code, 1234.5678);
    return true;
  } catch {
    return false;
  }
}

export function displayForCell(cell: CellModel | null | undefined): string {
  if (!cell) return '';
  if (cell.w != null && cell.w !== '') return cell.w;
  if (cell.v == null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  if (cell.t === 'n' && typeof cell.v === 'number') return formatNumber(cell.v, cell.z);
  return String(cell.v);
}

function defaultDateFormat(serial: number): string {
  const d = serialToDate(serial);
  const hasTime = d.getUTCHours() || d.getUTCMinutes() || d.getUTCSeconds();
  return hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd';
}

function makeDateCell(serial: number, before: CellModel | null): CellModel {
  const z = isDateFormat(before?.z) ? before!.z : defaultDateFormat(serial);
  return {
    v: serial,
    t: 'n',
    z,
    w: ssfFormat(z, serial) ?? String(serial),
    s: before?.s,
  };
}

function makeNumberCell(value: number, before: CellModel | null): CellModel {
  return {
    v: value,
    t: 'n',
    z: before?.z,
    w: ssfFormat(before?.z, value) ?? String(value),
    s: before?.s,
  };
}

function makeStringCell(raw: string, before: CellModel | null): CellModel {
  return {
    v: raw,
    t: 's',
    w: raw,
    z: before?.z,
    s: before?.s,
  };
}

function makeBoolCell(value: boolean, before: CellModel | null): CellModel {
  return {
    v: value,
    t: 'b',
    w: value ? 'TRUE' : 'FALSE',
    z: before?.z,
    s: before?.s,
  };
}

function parseBoolean(raw: string): boolean | null {
  const s = raw.trim().toLowerCase();
  if (['true', '1', '是', 'yes', 'y'].includes(s)) return true;
  if (['false', '0', '否', 'no', 'n'].includes(s)) return false;
  return null;
}

/**
 * 把用户在网格里输入的文本转换为单元格模型。
 * 数字列保持数字；日期格式列尝试解析日期；CSV/TSV 一律保持文本。
 */
export function coerceInput(raw: string, before: CellModel | null, format: FileFormat): CellModel | null {
  if (raw === '') {
    // 清空内容时保留原有数字格式与样式，和 Excel 一致
    if (before && (before.s || before.z)) {
      return { v: null, t: before.t, w: '', z: before.z, s: before.s };
    }
    return null;
  }
  if (format === 'csv' || format === 'tsv') {
    return { v: raw, t: 's', w: raw, s: before?.s, z: before?.z };
  }

  const trimmed = raw.trim();

  // 文本格式：输入一律按文本保存，避免工号、长编号被转成数值
  if (before?.z === '@') return makeStringCell(raw, before);

  if (before && (isDateFormat(before.z) || before.t === 'd')) {
    const serial = parseDateInput(trimmed);
    if (serial != null) return makeDateCell(serial, before);
    if (looksNumeric(trimmed)) return makeNumberCell(Number(trimmed), before);
    return makeStringCell(raw, before);
  }

  if (before?.t === 'n' || (before && before.v == null && !before.f)) {
    if (before.z && before.z.includes('%') && /^[-+]?\d+(\.\d+)?\s*%$/.test(trimmed)) {
      const base = Number(trimmed.replace('%', '').trim());
      if (Number.isFinite(base)) return makeNumberCell(base / 100, before);
    }
    if (looksNumeric(trimmed)) return makeNumberCell(Number(trimmed), before);
    return makeStringCell(raw, before);
  }

  if (before?.t === 'b') {
    const b = parseBoolean(trimmed);
    if (b != null) return makeBoolCell(b, before);
    return makeStringCell(raw, before);
  }

  if (before?.t === 's' || before?.t === 'e') {
    return makeStringCell(raw, before);
  }

  // 空单元格 / 公式单元格被替换：按输入内容推断
  if (looksNumeric(trimmed)) return makeNumberCell(Number(trimmed), before);
  const serial = parseDateInput(trimmed);
  if (serial != null) {
    const hasTime = Number(/[ T]\d{1,2}:\d{2}/.test(trimmed));
    return {
      v: serial,
      t: 'n',
      z: hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd',
      w: ssfFormat(hasTime ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd', serial) ?? String(serial),
      s: before?.s,
    };
  }
  return makeStringCell(raw, before);
}

export function rawValueText(cell: CellModel | null): string {
  if (!cell) return '';
  if (cell.v == null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

/**
 * 把单元格转换为指定 Excel 数字格式后的模型（纯函数）。
 * - '@'：文本格式，可选把现有值按当前显示内容转为文本；
 * - 'General'：清除格式；
 * - 其他：写入 z 并重新计算显示文本 w，可选把文本数字/日期转为数值。
 */
export function applyNumberFormat(
  before: CellModel | null,
  code: string,
  opts: { convertToText?: boolean; convertToNumber?: boolean } = {},
): CellModel {
  const base: CellModel = before ? { ...before, s: before.s ? { ...before.s } : undefined } : { v: null, t: 's', w: '' };
  const shown =
    base.t === 'n' && typeof base.v === 'number'
      ? formatNumber(base.v, base.z)
      : displayForCell(base);

  if (code === '@') {
    if (opts.convertToText && !base.f && base.t !== 'e' && base.v != null) {
      // 按当前显示内容转为文本，避免长数字/编号在后续编辑时再次被转成数值
      base.v = shown;
      base.t = 's';
      base.w = shown;
    } else if (base.v == null) {
      base.w = '';
    } else {
      base.w = shown;
    }
    base.z = '@';
    return base;
  }

  if (code === 'General') {
    base.z = 'General';
    base.w = base.t === 'n' && typeof base.v === 'number' ? String(base.v) : shown;
    return base;
  }

  if (opts.convertToNumber && !base.f && base.t === 's' && typeof base.v === 'string') {
    const text = base.v.trim();
    const serial = isDateFormat(code) ? parseDateInput(text) : null;
    if (serial != null) {
      base.v = serial;
      base.t = 'n';
    } else if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(text)) {
      // 用户明确勾选“转为数值”时才接受前导零等纯数字文本
      const num = Number(text);
      if (Number.isFinite(num)) {
        base.v = num;
        base.t = 'n';
      }
    }
  }

  base.z = code;
  if (base.t === 'n' && typeof base.v === 'number') {
    base.w = formatNumber(base.v, code);
  } else if (base.v != null) {
    base.w = typeof base.v === 'boolean' ? (base.v ? 'TRUE' : 'FALSE') : String(base.v);
  }
  return base;
}