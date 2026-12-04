import * as XLSX from 'xlsx';
import type { CellModel, SheetModel, WorkbookModel } from '../types';
import { getCell } from '../model/workbook';

/** BIFF8（Excel 97-2003）单表上限 */
export const XLS_MAX_ROWS = 65536;
export const XLS_MAX_COLS = 256;

/**
 * 导出为 Excel 97-2003 (.xls)。
 * SheetJS 写 BIFF8 的保真边界：单元格值、数字格式（z）、合并区域、列宽、工作表顺序与隐藏状态可以保留；
 * 公式会以当前计算结果写入（无法写回公式），字体/填充/边框/对齐等样式、行高与工作表保护无法保留。
 */
function buildWorksheet(sheet: SheetModel): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  let maxRow = Math.max(0, sheet.maxRow);
  let maxCol = Math.max(0, sheet.maxCol);

  // 模型里的合并跨度是 [列跨度, 行跨度]，与 save.worker 保持一致
  for (const [addr, [colspan, rowspan]] of sheet.merges) {
    const start = XLSX.utils.decode_cell(addr);
    maxRow = Math.max(maxRow, start.r + rowspan - 1);
    maxCol = Math.max(maxCol, start.c + colspan - 1);
  }

  for (let row = 0; row <= maxRow; row += 1) {
    for (let col = 0; col <= maxCol; col += 1) {
      const cell = getCell(sheet, row, col);
      if (!cell) continue;
      const target = cellModelToCell(cell);
      if (!target) continue;
      ws[XLSX.utils.encode_cell({ r: row, c: col })] = target;
    }
  }

  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxCol } });

  const merges: XLSX.Range[] = [];
  for (const [addr, [colspan, rowspan]] of sheet.merges) {
    const start = XLSX.utils.decode_cell(addr);
    merges.push({
      s: { r: start.r, c: start.c },
      e: { r: start.r + rowspan - 1, c: start.c + colspan - 1 },
    });
  }
  if (merges.length) ws['!merges'] = merges;

  if (sheet.colWidths.size) {
    const cols: XLSX.ColInfo[] = [];
    for (const [col, px] of sheet.colWidths) cols[col] = { wch: Math.max(4, Math.round(px / 7)) };
    ws['!cols'] = cols;
  }

  if (sheet.rowHeights.size) {
    const rows: XLSX.RowInfo[] = [];
    for (const [row, px] of sheet.rowHeights) rows[row] = { hpt: (px * 72) / 96 };
    ws['!rows'] = rows;
  }

  return ws;
}

function cellModelToCell(cell: CellModel): XLSX.CellObject | null {
  // 公式无法写入 BIFF8，按当前缓存值落成普通单元格
  if (cell.f) {
    const value = typeof cell.v === 'number' && Number.isFinite(cell.v) ? cell.v : 0;
    return withNumberFormat({ t: 'n', v: value }, cell);
  }
  if (cell.v == null) return null;
  if (typeof cell.v === 'number') return withNumberFormat({ t: 'n', v: cell.v }, cell);
  if (typeof cell.v === 'boolean') return { t: 'b', v: cell.v };
  return withNumberFormat({ t: 's', v: String(cell.v) }, cell);
}

function withNumberFormat(target: XLSX.CellObject, cell: CellModel): XLSX.CellObject {
  if (cell.z && cell.z !== 'General') target.z = cell.z;
  return target;
}

function safeSheetName(name: string, used: Set<string>): string {
  const cleaned = (name || 'Sheet1').replace(/[\[\]:*?/\\]/g, '_');
  let base = cleaned.slice(0, 31) || 'Sheet1';
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${n})`;
    candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    n += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function assertWithinXlsLimits(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    if (sheet.maxRow >= XLS_MAX_ROWS || sheet.maxCol >= XLS_MAX_COLS) {
      throw new Error(
        `「${sheet.name}」超出了旧版 .xls 的容量上限（${XLS_MAX_ROWS} 行 × ${XLS_MAX_COLS} 列），请另存为 .xlsx`,
      );
    }
  }
}

function writeBiff8(wb: XLSX.WorkBook): Uint8Array {
  const out = XLSX.write(wb, { bookType: 'biff8', type: 'array' }) as ArrayBuffer;
  return new Uint8Array(out);
}

/** 只导出单个工作表（另存为 .xls 的导出用途） */
export function exportActiveSheetAsXls(sheet: SheetModel, sheetName: string): Uint8Array {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, buildWorksheet(sheet), safeSheetName(sheetName, new Set()));
  return writeBiff8(wb);
}

/**
 * 导出整个工作簿为 .xls（用于旧版 .xls 的原位保存）。
 * 工作表顺序、隐藏状态与列宽会保留；样式/行高/保护无法写入，调用方需要提前提示。
 */
export function exportWorkbookAsXls(model: WorkbookModel): Uint8Array {
  assertWithinXlsLimits(model);
  const wb = XLSX.utils.book_new();
  const used = new Set<string>();
  const sheets: Array<{ Hidden: 0 | 1 | 2 }> = [];
  for (const sheet of model.sheets) {
    const name = safeSheetName(sheet.name, used);
    XLSX.utils.book_append_sheet(wb, buildWorksheet(sheet), name);
    sheets.push({ Hidden: sheet.state === 'veryHidden' ? 2 : sheet.state === 'hidden' ? 1 : 0 });
  }
  wb.Workbook = { Sheets: sheets };
  return writeBiff8(wb);
}