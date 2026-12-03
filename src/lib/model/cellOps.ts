import type { CellModel, SheetModel } from '../types';
import { cellName } from '../utils';
import { mergesInRange, type CellRange, type OpAction } from './ops';

interface CellSnapshot {
  cells: Map<number, Map<number, CellModel>>;
  maxRow: number;
  maxCol: number;
}

function snapshot(sheet: SheetModel): CellSnapshot {
  const cells = new Map<number, Map<number, CellModel>>();
  for (const [row, rowMap] of sheet.cells) cells.set(row, new Map(rowMap));
  return { cells, maxRow: sheet.maxRow, maxCol: sheet.maxCol };
}

function restore(sheet: SheetModel, snap: CellSnapshot): void {
  const cells = new Map<number, Map<number, CellModel>>();
  for (const [row, rowMap] of snap.cells) cells.set(row, new Map(rowMap));
  sheet.cells = cells;
  sheet.maxRow = snap.maxRow;
  sheet.maxCol = snap.maxCol;
  sheet.structural = true;
}

function getRow(sheet: SheetModel, row: number): Map<number, CellModel> {
  let rowMap = sheet.cells.get(row);
  if (!rowMap) {
    rowMap = new Map();
    sheet.cells.set(row, rowMap);
  }
  return rowMap;
}

function prune(sheet: SheetModel): void {
  for (const [row, rowMap] of [...sheet.cells]) {
    if (!rowMap.size) sheet.cells.delete(row);
  }
  let maxRow = -1;
  let maxCol = -1;
  for (const [row, rowMap] of sheet.cells) {
    maxRow = Math.max(maxRow, row);
    for (const col of rowMap.keys()) maxCol = Math.max(maxCol, col);
  }
  sheet.maxRow = Math.max(maxRow, 0);
  sheet.maxCol = Math.max(maxCol, 0);
}

/** 插入单元格：活动区域右移或下移 */
export function insertCells(
  sheet: SheetModel,
  range: CellRange,
  shift: 'right' | 'down',
): OpAction | null {
  if (mergesInRange(sheet, range).length) return null;
  const width = range.right - range.left + 1;
  const height = range.bottom - range.top + 1;
  const before = snapshot(sheet);

  if (shift === 'down') {
    for (let row = sheet.maxRow; row >= range.top; row -= 1) {
      const source = sheet.cells.get(row);
      if (!source) continue;
      const target = getRow(sheet, row + height);
      for (let col = range.left; col <= range.right; col += 1) {
        const cell = source.get(col);
        if (!cell) continue;
        target.set(col, cell);
        source.delete(col);
      }
    }
    for (let row = range.top; row < range.top + height; row += 1) {
      const rowMap = sheet.cells.get(row);
      if (!rowMap) continue;
      for (let col = range.left; col <= range.right; col += 1) rowMap.delete(col);
    }
    sheet.maxRow += height;
  } else {
    for (let row = range.top; row <= range.bottom; row += 1) {
      const rowMap = sheet.cells.get(row);
      if (!rowMap) continue;
      for (let col = sheet.maxCol; col >= range.left; col -= 1) {
        const cell = rowMap.get(col);
        if (!cell) continue;
        rowMap.set(col + width, cell);
        rowMap.delete(col);
      }
    }
    sheet.maxCol += width;
  }

  prune(sheet);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: shift === 'down' ? '插入单元格（下移）' : '插入单元格（右移）',
    undo() {
      restore(sheet, before);
    },
    redo() {
      restore(sheet, after);
    },
  };
}

/** 删除单元格：下方单元格上移或右侧单元格左移 */
export function deleteCells(
  sheet: SheetModel,
  range: CellRange,
  shift: 'up' | 'left',
): OpAction | null {
  if (mergesInRange(sheet, range).length) return null;
  const width = range.right - range.left + 1;
  const height = range.bottom - range.top + 1;
  const before = snapshot(sheet);

  if (shift === 'up') {
    for (let row = range.top; row <= sheet.maxRow; row += 1) {
      const target = sheet.cells.get(row);
      const source = sheet.cells.get(row + height);
      if (!target && !source) continue;
      const out = target ?? new Map<number, CellModel>();
      for (let col = range.left; col <= range.right; col += 1) {
        const cell = source?.get(col);
        if (cell) out.set(col, cell);
        else out.delete(col);
      }
      if (out.size) sheet.cells.set(row, out);
      else sheet.cells.delete(row);
    }
    sheet.maxRow = Math.max(0, sheet.maxRow - height);
  } else {
    for (let row = range.top; row <= range.bottom; row += 1) {
      const rowMap = sheet.cells.get(row);
      if (!rowMap) continue;
      for (let col = range.left; col <= sheet.maxCol; col += 1) {
        const cell = rowMap.get(col + width);
        if (cell) rowMap.set(col, cell);
        else rowMap.delete(col);
      }
    }
    sheet.maxCol = Math.max(0, sheet.maxCol - width);
  }

  prune(sheet);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: shift === 'up' ? '删除单元格（上移）' : '删除单元格（左移）',
    undo() {
      restore(sheet, before);
    },
    redo() {
      restore(sheet, after);
    },
  };
}

export function cellRangeLabel(range: CellRange): string {
  const start = cellName(range.top, range.left);
  const end = cellName(range.bottom, range.right);
  return start === end ? start : `${start}:${end}`;
}