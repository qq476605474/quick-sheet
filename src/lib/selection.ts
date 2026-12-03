import type { Selection, SelectionKind, SheetModel } from './types';
import { columnName, decodeCellName } from './utils';

export interface SelectionRect {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export function selectionRect(sel: Selection): SelectionRect {
  return {
    top: Math.min(sel.y1, sel.y2),
    bottom: Math.max(sel.y1, sel.y2),
    left: Math.min(sel.x1, sel.x2),
    right: Math.max(sel.x1, sel.x2),
  };
}

export function selectionKindOf(sel: Selection): SelectionKind {
  if (sel.kind) return sel.kind;
  const rect = selectionRect(sel);
  if (rect.left === 0 && rect.right === 0 && rect.top === 0 && rect.bottom === 0) return 'cell';
  return 'cell';
}

/** 名称框显示：整列 B:B / B:D，整行 2:5，全表“全选”，否则 A1 / A1:C3 */
export function selectionLabel(sel: Selection | null, sheet?: SheetModel | null): string {
  if (!sel) return '';
  const rect = selectionRect(sel);
  const kind = sel.kind ?? 'cell';
  if (kind === 'all') return '全选';
  if (kind === 'column') {
    const a = columnName(rect.left);
    const b = columnName(rect.right);
    return a === b ? `${a}:${a}` : `${a}:${b}`;
  }
  if (kind === 'row') {
    const a = rect.top + 1;
    const b = rect.bottom + 1;
    return a === b ? `${a}:${a}` : `${a}:${b}`;
  }
  const top = rect.top;
  const left = rect.left;
  if (top === rect.bottom && left === rect.right) return `${columnName(left)}${top + 1}`;
  return `${columnName(left)}${top + 1}:${columnName(rect.right)}${rect.bottom + 1}`;
}

export interface ParsedSelection {
  selection: Selection;
  error?: string;
}

/**
 * 解析名称框输入：A1、A1:C3、B:B、B:D、2:5、全选。
 * 行列范围限制由调用方结合当前表尺寸再校验。
 */
export function parseSelectionInput(input: string, sheet: SheetModel): ParsedSelection | null {
  const text = input.trim().replace(/\$/g, '');
  if (!text) return null;
  if (/^(全选|全表|all)$/i.test(text)) {
    return {
      selection: {
        x1: 0,
        y1: 0,
        x2: Math.max(0, sheet.maxCol),
        y2: viewRowCount(sheet) - 1,
        kind: 'all',
      },
    };
  }
  const colMatch = /^([A-Za-z]{1,3})(?::([A-Za-z]{1,3}))?$/.exec(text);
  if (colMatch) {
    const a = decodeCellName(`${colMatch[1]}1`);
    const b = decodeCellName(`${colMatch[2] ?? colMatch[1]}1`);
    if (!a || !b) return { selection: { x1: 0, y1: 0, x2: 0, y2: 0 }, error: '列地址无效' };
    return {
      selection: {
        x1: Math.min(a.col, b.col),
        y1: 0,
        x2: Math.max(a.col, b.col),
        y2: Math.max(0, viewRowCount(sheet) - 1),
        kind: 'column',
      },
    };
  }
  const rowMatch = /^(\d+)(?::(\d+))?$/.exec(text);
  if (rowMatch) {
    const a = Number(rowMatch[1]);
    const b = Number(rowMatch[2] ?? rowMatch[1]);
    if (a < 1 || b < 1) return { selection: { x1: 0, y1: 0, x2: 0, y2: 0 }, error: '行地址无效' };
    return {
      selection: {
        x1: 0,
        y1: Math.min(a, b) - 1,
        x2: Math.max(0, sheet.maxCol),
        y2: Math.max(a, b) - 1,
        kind: 'row',
      },
    };
  }
  const parts = text.split(':');
  if (parts.length > 2) return { selection: { x1: 0, y1: 0, x2: 0, y2: 0 }, error: '地址格式无效' };
  const a = decodeCellName(parts[0]);
  const b = decodeCellName(parts[1] ?? parts[0]);
  if (!a || !b) {
    return { selection: { x1: 0, y1: 0, x2: 0, y2: 0 }, error: '请输入有效的单元格地址，例如 B12' };
  }
  return {
    selection: {
      x1: Math.min(a.col, b.col),
      y1: Math.min(a.row, b.row),
      x2: Math.max(a.col, b.col),
      y2: Math.max(a.row, b.row),
      kind: 'cell',
    },
  };
}

export function viewRowCount(sheet: SheetModel): number {
  return sheet.view.viewRows ? sheet.view.viewRows.length : Math.max(1, sheet.maxRow + 1);
}