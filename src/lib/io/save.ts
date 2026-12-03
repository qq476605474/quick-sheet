import type {
  CellModel,
  DirtyDimensionRef,
  DirtyStyleRef,
  FileFormat,
  SavePatch,
  SaveSheetPayload,
  SaveXlsxRequest,
  SheetModel,
  WorkbookModel,
} from '../types';
import { getCell } from '../model/workbook';

export interface DirtyCellRef {
  sheetId: string;
  row: number;
  col: number;
}

export function pathDir(path: string): string {
  const i = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return i >= 0 ? path.slice(0, i) : '';
}

function pathSep(dir: string): string {
  return dir.includes('\\') && !dir.includes('/') ? '\\' : '/';
}

export function pathJoin(dir: string, name: string): string {
  if (!dir) return name;
  const sep = pathSep(dir);
  return dir.endsWith('/') || dir.endsWith('\\') ? `${dir}${name}` : `${dir}${sep}${name}`;
}

export function ensureExtension(path: string, ext: string): string {
  const lower = path.toLowerCase();
  const suffix = `.${ext.toLowerCase()}`;
  return lower.endsWith(suffix) ? path : `${path}${suffix}`;
}

export function suggestedSavePath(wb: WorkbookModel, forceXlsx: boolean): string {
  const dir = pathDir(wb.filePath);
  const base = wb.fileName.replace(/\.[^.]+$/, '');
  if (forceXlsx || wb.format === 'xls') {
    return pathJoin(dir, `${base}.xlsx`);
  }
  return wb.filePath;
}

function collectCells(sheet: SheetModel): Array<[number, number, CellModel]> {
  const out: Array<[number, number, CellModel]> = [];
  for (const [row, rowMap] of sheet.cells) {
    for (const [col, cell] of rowMap) out.push([row, col, cell]);
  }
  out.sort((a, b) => (a[0] === b[0] ? a[1] - b[1] : a[0] - b[0]));
  return out;
}

export function buildSaveXlsxRequest(
  wb: WorkbookModel,
  sourceBytes: Uint8Array | null,
  dirtyCells: DirtyCellRef[],
  dirtyDimensions: DirtyDimensionRef[] = [],
  dirtyStyles: DirtyStyleRef[] = [],
  forceConversion = false,
): SaveXlsxRequest {
  const isConversion = forceConversion || wb.format === 'xls' || !sourceBytes;
  const dimsBySheet = new Map<string, DirtyDimensionRef[]>();
  for (const ref of dirtyDimensions) {
    const list = dimsBySheet.get(ref.sheetId) ?? [];
    list.push(ref);
    dimsBySheet.set(ref.sheetId, list);
  }

  const sheets: SaveSheetPayload[] = wb.sheets.map((sheet) => {
    const rebuild = isConversion || !!sheet.isNew || !!sheet.structural || !sheet.originalName;
    const base: SaveSheetPayload = {
      id: sheet.id,
      name: sheet.name,
      originalName: sheet.originalName,
      kind: rebuild ? 'rebuild' : 'patch',
      isNew: !!sheet.isNew,
      maxRow: sheet.maxRow,
      maxCol: sheet.maxCol,
    };
    if (rebuild) {
      base.cells = collectCells(sheet);
      base.merges = [...sheet.merges.entries()];
      base.colWidths = [...sheet.colWidths.entries()];
      base.rowHeights = [...sheet.rowHeights.entries()];
      base.state = sheet.state ?? 'visible';
      base.protection = sheet.protection ?? null;
    } else {
      if (sheet.stateChanged) {
        base.state = sheet.state ?? 'visible';
        base.stateChanged = true;
      }
      if (sheet.protectionChanged) {
        base.protection = sheet.protection ?? null;
        base.protectionChanged = true;
      }
      // 合并/拆分过的表需要替换合并区域；其余补丁表不触碰原文件合并信息
      if (sheet.mergesChanged) {
        base.merges = [...sheet.merges.entries()];
        base.replaceMerges = true;
      }
      // 普通补丁只提交本次拖拽调整过的尺寸，避免把解析时的换算误差写回整表
      const changed = dimsBySheet.get(sheet.id) ?? [];
      const cols: Array<[number, number]> = [];
      const rows: Array<[number, number]> = [];
      for (const ref of changed) {
        if (ref.kind === 'col') {
          const px = sheet.colWidths.get(ref.index);
          if (px != null) cols.push([ref.index, px]);
        } else {
          const px = sheet.rowHeights.get(ref.index);
          if (px != null) rows.push([ref.index, px]);
        }
      }
      if (cols.length) base.colWidths = cols;
      if (rows.length) base.rowHeights = rows;
    }
    return base;
  });

  const kindById = new Map(sheets.map((s) => [s.id, s.kind]));
  const patches: SavePatch[] = [];
  const patchKeys = new Map<string, SavePatch>();
  const pushPatch = (ref: { sheetId: string; row: number; col: number }): SavePatch | null => {
    const sheet = wb.sheets.find((s) => s.id === ref.sheetId);
    if (!sheet || kindById.get(sheet.id) !== 'patch') return null;
    const key = `${ref.sheetId}\x1f${ref.row}\x1f${ref.col}`;
    const existing = patchKeys.get(key);
    if (existing) return existing;
    const patch: SavePatch = {
      sheetId: sheet.id,
      row: ref.row,
      col: ref.col,
      cell: getCell(sheet, ref.row, ref.col),
    };
    patchKeys.set(key, patch);
    patches.push(patch);
    return patch;
  };
  for (const ref of dirtyCells) pushPatch(ref);
  for (const ref of dirtyStyles) {
    const patch = pushPatch(ref);
    if (!patch) continue;
    patch.styleFacets = [...ref.facets];
    patch.numFmtChanged = ref.numFmtChanged;
  }
  // 仅样式/数字格式变化、没有值变化的单元格：cell 可能为只带 s/z 的模型

  const deletedSheetNames = [...new Set(wb.removedSheets.map((r) => r.name).filter(Boolean))];

  let source: ArrayBuffer | null = null;
  if (!isConversion && sourceBytes) {
    source = sourceBytes.buffer.slice(
      sourceBytes.byteOffset,
      sourceBytes.byteOffset + sourceBytes.byteLength,
    ) as ArrayBuffer;
  }

  return {
    mode: wb.format === 'xls' ? 'xls-to-xlsx' : 'xlsx',
    source,
    sheets,
    deletedSheetNames,
    patches,
  };
}

function csvField(cell: CellModel | null, delimiter: string): string {
  if (!cell || cell.v == null) return '';
  let text: string;
  if (typeof cell.v === 'string') text = cell.v;
  else if (typeof cell.v === 'boolean') text = cell.v ? 'TRUE' : 'FALSE';
  else text = String(cell.v);
  const needsQuote =
    text.includes(delimiter) || text.includes('"') || text.includes('\n') || text.includes('\r');
  if (!needsQuote) return text;
  return `"${text.replace(/"/g, '""')}"`;
}

export function serializeDelimited(
  wb: WorkbookModel,
  targetFormat?: 'csv' | 'tsv',
): string {
  const sheet = wb.sheets.find((s) => s.id === wb.activeSheetId) ?? wb.sheets[0];
  if (!sheet) return '';
  const sameFormat = !targetFormat || targetFormat === wb.format;
  const delimiter = sameFormat && wb.delimiter ? wb.delimiter : targetFormat === 'tsv' ? '\t' : ',';
  const lineEnding = wb.lineEnding ?? '\n';
  if (sheet.maxRow < 0 || sheet.maxCol < 0) return '';
  const lines: string[] = [];
  for (let row = 0; row <= sheet.maxRow; row += 1) {
    const fields: string[] = [];
    for (let col = 0; col <= sheet.maxCol; col += 1) {
      fields.push(csvField(getCell(sheet, row, col), delimiter));
    }
    lines.push(fields.join(delimiter));
  }
  let text = lines.join(lineEnding);
  if (wb.endsWithNewline) text += lineEnding;
  return text;
}

export function saveFormatOf(wb: WorkbookModel): FileFormat {
  return wb.format === 'xls' ? 'xlsx' : wb.format;
}