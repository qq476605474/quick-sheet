import type { CellModel, SheetModel } from '../types';
import { cellName, decodeCellName } from '../utils';
import { translateFormula } from './formula';

export interface OpAction {
  label: string;
  undo(): void;
  redo(): void;
}

/** 从 0 开始的闭区间矩形范围 */
export interface CellRange {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface MergeHit {
  address: string;
  row: number;
  col: number;
  colspan: number;
  rowspan: number;
}

interface Snapshot {
  cells: Map<number, Map<number, CellModel>>;
  merges: Map<string, [number, number]>;
  rowHeights: Map<number, number>;
  colWidths: Map<number, number>;
  maxRow: number;
  maxCol: number;
  mergesChanged: boolean;
}

/** 复制行 Map 的外层结构，单元格对象仍共享（只读使用） */
function cloneCells(cells: Map<number, Map<number, CellModel>>): Map<number, Map<number, CellModel>> {
  const next = new Map<number, Map<number, CellModel>>();
  for (const [row, rowMap] of cells) next.set(row, new Map(rowMap));
  return next;
}

function snapshot(sheet: SheetModel): Snapshot {
  return {
    cells: cloneCells(sheet.cells),
    merges: new Map(sheet.merges),
    rowHeights: new Map(sheet.rowHeights),
    colWidths: new Map(sheet.colWidths),
    maxRow: sheet.maxRow,
    maxCol: sheet.maxCol,
    mergesChanged: !!sheet.mergesChanged,
  };
}

function restore(sheet: SheetModel, snap: Snapshot): void {
  sheet.cells = cloneCells(snap.cells);
  sheet.merges = new Map(snap.merges);
  sheet.rowHeights = new Map(snap.rowHeights);
  sheet.colWidths = new Map(snap.colWidths);
  sheet.maxRow = snap.maxRow;
  sheet.maxCol = snap.maxCol;
  sheet.mergesChanged = snap.mergesChanged;
}

/** 结构变化后调整所有公式引用；返回是否有公式被改动 */
function shiftFormulas(
  sheet: SheetModel,
  axis: 'row' | 'col',
  mode: 'insert' | 'delete',
  index: number,
  count: number,
): void {
  for (const [r, row] of sheet.cells) {
    let nextRow: Map<number, CellModel> | null = null;
    for (const [c, cell] of row) {
      if (!cell.f) continue;
      const translated = translateFormula(cell.f, axis, mode, index, count);
      if (translated === cell.f) continue;
      if (!nextRow) {
        nextRow = new Map(row);
        sheet.cells.set(r, nextRow);
      }
      nextRow.set(c, { ...cell, f: translated });
    }
  }
}

/* ---------------- 单元格坐标平移 ---------------- */

function shiftCellsRows(sheet: SheetModel, index: number, delta: number): void {
  const next = new Map<number, Map<number, CellModel>>();
  for (const [r, row] of sheet.cells) {
    if (delta > 0) {
      next.set(r >= index ? r + delta : r, row);
    } else {
      const count = -delta;
      if (r >= index && r < index + count) continue;
      next.set(r >= index + count ? r - count : r, row);
    }
  }
  sheet.cells = next;
}

function extractRows(sheet: SheetModel, index: number, count: number): Map<number, Map<number, CellModel>> {
  const removed = new Map<number, Map<number, CellModel>>();
  for (let r = index; r < index + count; r += 1) {
    const row = sheet.cells.get(r);
    if (row) {
      removed.set(r - index, row);
      sheet.cells.delete(r);
    }
  }
  return removed;
}

function shiftCellsCols(sheet: SheetModel, index: number, delta: number): void {
  const count = delta < 0 ? -delta : 0;
  for (const [r, row] of [...sheet.cells.entries()]) {
    const next = new Map<number, CellModel>();
    for (const [c, cell] of row) {
      if (delta > 0) {
        next.set(c >= index ? c + delta : c, cell);
      } else {
        if (c >= index && c < index + count) continue;
        next.set(c >= index + count ? c - count : c, cell);
      }
    }
    if (next.size) sheet.cells.set(r, next);
    else sheet.cells.delete(r);
  }
}

function extractCols(sheet: SheetModel, index: number, count: number): Map<number, Map<number, CellModel>> {
  const removed = new Map<number, Map<number, CellModel>>();
  for (const [r, row] of sheet.cells) {
    for (let c = index; c < index + count; c += 1) {
      const cell = row.get(c);
      if (!cell) continue;
      let bucket = removed.get(r);
      if (!bucket) {
        bucket = new Map();
        removed.set(r, bucket);
      }
      bucket.set(c - index, cell);
      row.delete(c);
    }
  }
  return removed;
}

/* ---------------- 行高 / 列宽 ---------------- */

function shiftNumberMap(map: Map<number, number>, index: number, delta: number): Map<number, number> {
  const next = new Map<number, number>();
  const count = delta < 0 ? -delta : 0;
  for (const [k, v] of map) {
    if (delta > 0) {
      next.set(k >= index ? k + delta : k, v);
    } else {
      if (k >= index && k < index + count) continue;
      next.set(k >= index + count ? k - count : k, v);
    }
  }
  return next;
}

function deleteNumberMap(map: Map<number, number>, index: number, count: number): Map<number, number> {
  const next = new Map<number, number>();
  for (const [k, v] of map) {
    if (k >= index && k < index + count) continue;
    next.set(k >= index + count ? k - count : k, v);
  }
  return next;
}

/* ---------------- 合并单元格随动 ---------------- */

function mapMerges(
  sheet: SheetModel,
  mapper: (row: number, col: number, colspan: number, rowspan: number) => [number, number, number, number] | null,
): void {
  const next = new Map<string, [number, number]>();
  for (const [addr, [colspan, rowspan]] of sheet.merges) {
    const coord = decodeCellName(addr);
    if (!coord) continue;
    const mapped = mapper(coord.row, coord.col, colspan, rowspan);
    if (!mapped) continue;
    const [r0, c0, cs, rs] = mapped;
    if (cs <= 0 || rs <= 0) continue;
    next.set(cellName(r0, c0), [cs, rs]);
  }
  sheet.merges = next;
}

function insertAxisMerges(
  sheet: SheetModel,
  axis: 'row' | 'col',
  index: number,
  count: number,
): void {
  mapMerges(sheet, (row, col, colspan, rowspan) => {
    let r0 = row;
    let c0 = col;
    let cs = colspan;
    let rs = rowspan;
    if (axis === 'row') {
      const end = row + rowspan - 1;
      if (row >= index) r0 = row + count;
      else if (end >= index) rs = rowspan + count;
    } else {
      const end = col + colspan - 1;
      if (col >= index) c0 = col + count;
      else if (end >= index) cs = colspan + count;
    }
    return [r0, c0, cs, rs];
  });
}

function deleteAxisMerges(
  sheet: SheetModel,
  axis: 'row' | 'col',
  index: number,
  count: number,
): void {
  const endExcl = index + count;
  mapMerges(sheet, (row, col, colspan, rowspan) => {
    const start = axis === 'row' ? row : col;
    const span = axis === 'row' ? rowspan : colspan;
    const end = start + span - 1;
    let newStart = start;
    let newEnd = end;
    if (end < index) {
      // 完全在删除区之前
    } else if (start >= endExcl) {
      newStart = start - count;
      newEnd = end - count;
    } else {
      newStart = start < index ? start : index;
      newEnd = end >= endExcl ? end - count : index - 1;
      if (newEnd < newStart) return null;
    }
    let r0 = row;
    let c0 = col;
    let cs = colspan;
    let rs = rowspan;
    if (axis === 'row') {
      r0 = newStart;
      rs = newEnd - newStart + 1;
    } else {
      c0 = newStart;
      cs = newEnd - newStart + 1;
    }
    return [r0, c0, cs, rs];
  });
}

/* ---------------- 合并 / 拆分单元格 ---------------- */

/** 返回与矩形范围相交的所有合并区域（含完全包含的） */
export function mergesInRange(sheet: SheetModel, range: CellRange): MergeHit[] {
  const hits: MergeHit[] = [];
  for (const [addr, [colspan, rowspan]] of sheet.merges) {
    if (colspan <= 1 && rowspan <= 1) continue;
    const coord = decodeCellName(addr);
    if (!coord) continue;
    const bottom = coord.row + rowspan - 1;
    const right = coord.col + colspan - 1;
    const intersects =
      coord.row <= range.bottom &&
      bottom >= range.top &&
      coord.col <= range.right &&
      right >= range.left;
    if (!intersects) continue;
    hits.push({
      address: addr,
      row: coord.row,
      col: coord.col,
      colspan,
      rowspan,
    });
  }
  return hits;
}

/**
 * 合并矩形区域：只保留左上角单元格，其余单元格内容按 Excel 语义丢弃。
 * 调用方需先确认区域内没有既有合并区域。
 */
export function mergeCellsRange(sheet: SheetModel, range: CellRange): OpAction | null {
  const colspan = range.right - range.left + 1;
  const rowspan = range.bottom - range.top + 1;
  if (colspan <= 1 && rowspan <= 1) return null;

  const before = snapshot(sheet);
  for (let row = range.top; row <= range.bottom; row += 1) {
    const rowMap = sheet.cells.get(row);
    if (!rowMap) continue;
    for (let col = range.left; col <= range.right; col += 1) {
      if (row === range.top && col === range.left) continue;
      rowMap.delete(col);
    }
    if (!rowMap.size) sheet.cells.delete(row);
  }
  sheet.merges.set(cellName(range.top, range.left), [colspan, rowspan]);
  sheet.mergesChanged = true;
  const after = snapshot(sheet);

  return {
    label: '合并单元格',
    undo() {
      restore(sheet, before);
    },
    redo() {
      restore(sheet, after);
    },
  };
}

/** 拆分与矩形范围相交的所有合并区域 */
export function unmergeCellsRange(sheet: SheetModel, range: CellRange): OpAction | null {
  const hits = mergesInRange(sheet, range);
  if (!hits.length) return null;

  const before = snapshot(sheet);
  for (const hit of hits) sheet.merges.delete(hit.address);
  sheet.mergesChanged = true;
  const after = snapshot(sheet);

  return {
    label: '拆分单元格',
    undo() {
      restore(sheet, before);
    },
    redo() {
      restore(sheet, after);
    },
  };
}

/* ---------------- 行操作 ---------------- */

export function insertRows(sheet: SheetModel, at: number, count = 1): OpAction | null {
  const n = Math.max(1, count | 0);
  const index = Math.max(0, Math.min(at, sheet.maxRow + 1));

  const before = snapshot(sheet);
  shiftCellsRows(sheet, index, n);
  shiftFormulas(sheet, 'row', 'insert', index, n);
  sheet.rowHeights = shiftNumberMap(sheet.rowHeights, index, n);
  insertAxisMerges(sheet, 'row', index, n);
  sheet.maxRow = Math.max(before.maxRow + n, index + n - 1);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: `插入 ${n} 行`,
    undo() {
      restore(sheet, before);
      sheet.structural = true;
    },
    redo() {
      restore(sheet, after);
      sheet.structural = true;
    },
  };
}

export function deleteRows(sheet: SheetModel, at: number, count = 1): OpAction | null {
  if (sheet.maxRow < 0 || at < 0 || at > sheet.maxRow) return null;
  const n = Math.min(Math.max(1, count | 0), sheet.maxRow - at + 1);
  const index = at;

  const before = snapshot(sheet);
  extractRows(sheet, index, n);
  shiftCellsRows(sheet, index, -n);
  shiftFormulas(sheet, 'row', 'delete', index, n);
  deleteAxisMerges(sheet, 'row', index, n);
  sheet.rowHeights = deleteNumberMap(sheet.rowHeights, index, n);
  sheet.maxRow = Math.max(-1, before.maxRow - n);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: `删除 ${n} 行`,
    undo() {
      restore(sheet, before);
      sheet.structural = true;
    },
    redo() {
      restore(sheet, after);
      sheet.structural = true;
    },
  };
}

/* ---------------- 列操作 ---------------- */

export function insertCols(sheet: SheetModel, at: number, count = 1): OpAction | null {
  const n = Math.max(1, count | 0);
  const index = Math.max(0, Math.min(at, sheet.maxCol + 1));

  const before = snapshot(sheet);
  shiftCellsCols(sheet, index, n);
  shiftFormulas(sheet, 'col', 'insert', index, n);
  sheet.colWidths = shiftNumberMap(sheet.colWidths, index, n);
  insertAxisMerges(sheet, 'col', index, n);
  sheet.maxCol = Math.max(before.maxCol + n, index + n - 1);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: `插入 ${n} 列`,
    undo() {
      restore(sheet, before);
      sheet.structural = true;
    },
    redo() {
      restore(sheet, after);
      sheet.structural = true;
    },
  };
}

export function deleteCols(sheet: SheetModel, at: number, count = 1): OpAction | null {
  if (sheet.maxCol < 0 || at < 0 || at > sheet.maxCol) return null;
  const n = Math.min(Math.max(1, count | 0), sheet.maxCol - at + 1);
  const index = at;

  const before = snapshot(sheet);
  extractCols(sheet, index, n);
  shiftCellsCols(sheet, index, -n);
  shiftFormulas(sheet, 'col', 'delete', index, n);
  deleteAxisMerges(sheet, 'col', index, n);
  sheet.colWidths = deleteNumberMap(sheet.colWidths, index, n);
  sheet.maxCol = Math.max(-1, before.maxCol - n);
  sheet.structural = true;
  const after = snapshot(sheet);

  return {
    label: `删除 ${n} 列`,
    undo() {
      restore(sheet, before);
      sheet.structural = true;
    },
    redo() {
      restore(sheet, after);
      sheet.structural = true;
    },
  };
}