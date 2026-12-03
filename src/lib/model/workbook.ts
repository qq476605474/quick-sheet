import type { CellModel, SheetModel, WorkbookModel } from '../types';
import { cloneCell, decodeCellName } from '../utils';

let idCounter = 0;

export function newSheetId(): string {
  const rand = typeof crypto !== 'undefined' && 'randomUUID' in crypto
    ? crypto.randomUUID().slice(0, 8)
    : Math.random().toString(36).slice(2, 10);
  idCounter += 1;
  return `s_${idCounter}_${rand}`;
}

export function createSheet(name: string, originalName = ''): SheetModel {
  return {
    id: newSheetId(),
    name,
    originalName,
    cells: new Map(),
    merges: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    maxRow: -1,
    maxCol: -1,
    view: { filters: [], headerRows: 0, viewRows: null },
    state: 'visible',
    protection: null,
  };
}

export function getCell(sheet: SheetModel, row: number, col: number): CellModel | null {
  return sheet.cells.get(row)?.get(col) ?? null;
}

export function setCellRaw(sheet: SheetModel, row: number, col: number, cell: CellModel | null): void {
  if (row < 0 || col < 0) return;
  if (!cell || (cell.v == null && !cell.f && !cell.s && !cell.w && !cell.z)) {
    const rowMap = sheet.cells.get(row);
    if (rowMap) {
      rowMap.delete(col);
      if (!rowMap.size) sheet.cells.delete(row);
    }
    return;
  }
  let rowMap = sheet.cells.get(row);
  if (!rowMap) {
    rowMap = new Map();
    sheet.cells.set(row, rowMap);
  }
  rowMap.set(col, cell);
  if (row > sheet.maxRow) sheet.maxRow = row;
  if (col > sheet.maxCol) sheet.maxCol = col;
}

export function recomputeDimensions(sheet: SheetModel): void {
  let maxRow = -1;
  let maxCol = -1;
  for (const [r, row] of sheet.cells) {
    if (!row.size) continue;
    if (r > maxRow) maxRow = r;
    for (const c of row.keys()) if (c > maxCol) maxCol = c;
  }
  for (const [addr, [cs, rs]] of sheet.merges) {
    const coord = decodeCellName(addr);
    if (!coord) continue;
    maxRow = Math.max(maxRow, coord.row + rs - 1);
    maxCol = Math.max(maxCol, coord.col + cs - 1);
  }
  sheet.maxRow = maxRow;
  sheet.maxCol = maxCol;
}

export function forEachCell(sheet: SheetModel, fn: (row: number, col: number, cell: CellModel) => void): void {
  for (const [r, rowMap] of sheet.cells) {
    for (const [c, cell] of rowMap) fn(r, c, cell);
  }
}

export function cellCount(sheet: SheetModel): number {
  let n = 0;
  for (const row of sheet.cells.values()) n += row.size;
  return n;
}

export function cloneSheet(sheet: SheetModel): SheetModel {
  const cells = new Map<number, Map<number, CellModel>>();
  for (const [r, row] of sheet.cells) {
    const copy = new Map<number, CellModel>();
    for (const [c, cell] of row) copy.set(c, cloneCell(cell)!);
    cells.set(r, copy);
  }
  return {
    ...sheet,
    cells,
    merges: new Map(sheet.merges),
    colWidths: new Map(sheet.colWidths),
    rowHeights: new Map(sheet.rowHeights),
    view: {
      ...sheet.view,
      filters: sheet.view.filters.map((f) => ({ ...f })),
      sort: sheet.view.sort ? { ...sheet.view.sort } : undefined,
      viewRows: sheet.view.viewRows ? [...sheet.view.viewRows] : null,
    },
    protection: sheet.protection
      ? {
          ...sheet.protection,
          raw: sheet.protection.raw ? { ...sheet.protection.raw } : undefined,
          options: sheet.protection.options ? { ...sheet.protection.options } : undefined,
        }
      : sheet.protection,
  };
}

export function activeSheet(wb: WorkbookModel | null): SheetModel | null {
  if (!wb) return null;
  return wb.sheets.find((s) => s.id === wb.activeSheetId) ?? wb.sheets[0] ?? null;
}

export function findSheet(wb: WorkbookModel, id: string): SheetModel | null {
  return wb.sheets.find((s) => s.id === id) ?? null;
}

export function sheetNames(wb: WorkbookModel): string[] {
  return wb.sheets.map((s) => s.name);
}