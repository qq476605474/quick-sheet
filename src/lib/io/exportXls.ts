import * as XLSX from 'xlsx';
import type { CellModel, SheetModel } from '../types';
import { getCell } from '../model/workbook';

/**
 * 导出为 Excel 97-2003 (.xls)。
 * BIFF8 写出只保留单元格值、合并和大致列宽；公式会以当前计算结果写入（SheetJS 不支持写 BIFF8 公式），
 * 样式、保护等由 ExcelJS 描述的内容也无法完整写回。
 */
export function exportActiveSheetAsXls(sheet: SheetModel, sheetName: string): Uint8Array {
  const wb = XLSX.utils.book_new();
  const ws: XLSX.WorkSheet = {};
  const maxRow = Math.max(0, sheet.maxRow);
  const maxCol = Math.max(0, sheet.maxCol);

  for (let row = 0; row <= sheet.maxRow; row += 1) {
    for (let col = 0; col <= sheet.maxCol; col += 1) {
      const cell = getCell(sheet, row, col);
      if (!cell || (cell.v == null && !cell.f)) continue;
      const addr = XLSX.utils.encode_cell({ r: row, c: col });
      const target: XLSX.CellObject = cell.f
        ? { t: 'n', f: cell.f, v: typeof cell.v === 'number' ? cell.v : 0 }
        : cellModelToCell(cell);
      ws[addr] = target;
    }
  }

  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRow, c: maxCol } });
  const merges: XLSX.Range[] = [];
  for (const [addr, span] of sheet.merges) {
    const range = XLSX.utils.decode_range(`${addr}:${XLSX.utils.encode_cell({
      r: XLSX.utils.decode_cell(addr).r + span[0] - 1,
      c: XLSX.utils.decode_cell(addr).c + span[1] - 1,
    })}`);
    merges.push(range);
  }
  if (merges.length) ws['!merges'] = merges;
  const cols: XLSX.ColInfo[] = [];
  for (const [col, px] of sheet.colWidths) cols[col] = { wch: Math.max(4, Math.round(px / 7)) };
  if (cols.length) ws['!cols'] = cols;

  XLSX.utils.book_append_sheet(wb, ws, sheetName.slice(0, 31) || 'Sheet1');
  const out = XLSX.write(wb, { bookType: 'biff8', type: 'array' }) as ArrayBuffer;
  return new Uint8Array(out);
}

function cellModelToCell(cell: CellModel): XLSX.CellObject {
  if (typeof cell.v === 'number') return { t: 'n', v: cell.v };
  if (typeof cell.v === 'boolean') return { t: 'b', v: cell.v };
  return { t: 's', v: cell.v == null ? '' : String(cell.v) };
}