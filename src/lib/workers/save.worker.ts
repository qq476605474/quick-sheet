/// <reference lib="webworker" />
import ExcelJS from 'exceljs';
import type {
  CellModel,
  CellStyle,
  SavePatch,
  SaveSheetPayload,
  SaveXlsxRequest,
  SaveXlsxResponse,
  StyleFacet,
} from '../types';
import { decodeCellName, pxToChars } from '../utils';

type AnyWorksheet = any;
type AnyCell = any;
type AnyWorkbook = any;

const ExcelJSAny = ExcelJS as any;
const WorkbookCtor = ExcelJSAny.Workbook ?? ExcelJSAny.default?.Workbook;

function argb(hex?: string): { argb: string } | undefined {
  if (!hex) return undefined;
  const h = hex.replace('#', '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(h)) return undefined;
  return { argb: `FF${h}` };
}

function errorText(cell: CellModel): string {
  if (cell.w && cell.w.startsWith('#')) return cell.w;
  const map: Record<number, string> = {
    0x00: '#NULL!',
    0x07: '#DIV/0!',
    0x0f: '#VALUE!',
    0x17: '#REF!',
    0x1d: '#NAME?',
    0x24: '#NUM!',
    0x2a: '#N/A',
    0x2b: '#GETTING_DATA',
  };
  if (typeof cell.v === 'number' && map[cell.v]) return map[cell.v];
  return '#N/A';
}

function toExcelValue(cell: CellModel | null): any {
  if (!cell) return null;
  if (cell.f) {
    const result =
      cell.t === 'e'
        ? { error: errorText(cell) }
        : cell.v == null
          ? undefined
          : cell.t === 'b'
            ? Boolean(cell.v)
            : cell.t === 'n'
              ? Number(cell.v)
              : String(cell.v);
    return result === undefined ? { formula: cell.f } : { formula: cell.f, result };
  }
  if (cell.v == null) return null;
  if (cell.t === 'e') return { error: errorText(cell) };
  if (cell.t === 'b') return Boolean(cell.v);
  if (cell.t === 'n') return typeof cell.v === 'number' ? cell.v : Number(cell.v) || 0;
  if (typeof cell.v === 'number' || typeof cell.v === 'boolean') return cell.v;
  return String(cell.v);
}

function applyStyle(target: AnyCell, style: CellStyle): void {
  if (style.bold || style.italic || style.underline || style.strike || style.fontSize || style.fontName || style.color) {
    const font: any = { ...(target.font ?? {}) };
    if (style.bold) font.bold = true;
    if (style.italic) font.italic = true;
    if (style.underline) font.underline = true;
    if (style.strike) font.strike = true;
    if (style.fontSize) font.size = style.fontSize;
    if (style.fontName) font.name = style.fontName;
    const color = argb(style.color);
    if (color) font.color = color;
    target.font = font;
  }
  if (style.fill) {
    target.fill = { type: 'pattern', pattern: 'solid', fgColor: argb(style.fill) };
  }
  if (style.align || style.valign || style.wrap) {
    const alignment: any = { ...(target.alignment ?? {}) };
    if (style.align) alignment.horizontal = style.align;
    if (style.valign === 'middle') alignment.vertical = 'middle';
    else if (style.valign) alignment.vertical = style.valign;
    if (style.wrap) alignment.wrapText = true;
    target.alignment = alignment;
  }
  if (style.border) {
    const border: any = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const value = style.border[side];
      if (!value) continue;
      border[side] = { style: value.style, color: argb(value.color ?? '#d0d5dd') };
    }
    target.border = border;
  }
}

const FONT_FACETS: StyleFacet[] = ['bold', 'italic', 'underline', 'strike', 'fontSize', 'fontName', 'color'];

/** 只写入/清除用户显式修改的样式维度，未涉及的字体主题、边框颜色等原值保持不变 */
function applyFacets(target: AnyCell, cell: CellModel | null, facets: StyleFacet[], numFmtChanged: boolean): void {
  const style: CellStyle = cell?.s ?? {};
  const fontFacets = facets.filter((facet) => FONT_FACETS.includes(facet));
  if (fontFacets.length) {
    const font: any = { ...(target.font ?? {}) };
    for (const facet of fontFacets) {
      if (facet === 'bold' || facet === 'italic' || facet === 'underline' || facet === 'strike') {
        if (style[facet]) font[facet] = true;
        else delete font[facet];
      } else if (facet === 'fontSize') {
        if (style.fontSize) font.size = style.fontSize;
        else delete font.size;
      } else if (facet === 'fontName') {
        if (style.fontName) font.name = style.fontName;
        else delete font.name;
      } else if (facet === 'color') {
        const color = argb(style.color);
        if (color) font.color = color;
        else delete font.color;
      }
    }
    target.font = Object.keys(font).length ? font : undefined;
  }
  if (facets.includes('fill')) {
    target.fill = style.fill
      ? { type: 'pattern', pattern: 'solid', fgColor: argb(style.fill) }
      : undefined;
  }
  if (facets.includes('align') || facets.includes('valign') || facets.includes('wrap')) {
    const alignment: any = { ...(target.alignment ?? {}) };
    if (facets.includes('align')) {
      if (style.align) alignment.horizontal = style.align;
      else delete alignment.horizontal;
    }
    if (facets.includes('valign')) {
      if (style.valign) alignment.vertical = style.valign;
      else delete alignment.vertical;
    }
    if (facets.includes('wrap')) {
      if (style.wrap) alignment.wrapText = true;
      else delete alignment.wrapText;
    }
    target.alignment = Object.keys(alignment).length ? alignment : undefined;
  }
  if (facets.includes('border')) {
    if (!style.border) {
      target.border = undefined;
    } else {
      const border: any = { ...(target.border ?? {}) };
      for (const side of ['top', 'right', 'bottom', 'left'] as const) {
        const value = style.border[side];
        if (value) border[side] = { style: value.style, color: argb(value.color ?? '#d0d5dd') };
        else delete border[side];
      }
      target.border = Object.keys(border).length ? border : undefined;
    }
  }
  if (numFmtChanged) target.numFmt = cell?.z || 'General';
}

function fillSheet(ws: AnyWorksheet, sheet: SaveSheetPayload): void {
  for (const [row, col, cell] of sheet.cells ?? []) {
    const target = ws.getCell(row + 1, col + 1);
    target.value = toExcelValue(cell);
    if (cell.z) target.numFmt = cell.z;
    if (cell.s) applyStyle(target, cell.s);
  }
  for (const [addr, [colspan, rowspan]] of sheet.merges ?? []) {
    if (colspan <= 1 && rowspan <= 1) continue;
    const coord = decodeCellName(addr);
    if (!coord) continue;
    try {
      ws.mergeCells(coord.row + 1, coord.col + 1, coord.row + rowspan, coord.col + colspan);
    } catch {
      // 重叠合并区域：跳过，避免整次保存失败
    }
  }
  for (const [col, px] of sheet.colWidths ?? []) {
    ws.getColumn(col + 1).width = pxToChars(px);
  }
  for (const [row, px] of sheet.rowHeights ?? []) {
    ws.getRow(row + 1).height = Math.round(px * 0.75 * 100) / 100;
  }
  applySheetMeta(ws, sheet);
}

function applySheetMeta(ws: AnyWorksheet, sheet: SaveSheetPayload): void {
  if (sheet.kind === 'rebuild' || sheet.stateChanged) {
    ws.state = sheet.state === 'hidden' || sheet.state === 'veryHidden' ? sheet.state : 'visible';
  }
  if (sheet.kind === 'rebuild' || sheet.protectionChanged) {
    const raw = sheet.protection?.raw;
    ws.sheetProtection = sheet.protection
      ? { ...(raw && typeof raw === 'object' ? raw : {}), sheet: true }
      : null;
  }
}

export async function saveWorkbook(req: SaveXlsxRequest): Promise<ArrayBuffer> {
  if (!WorkbookCtor) throw new Error('ExcelJS Workbook 未正确加载');
  const wb: AnyWorkbook = new WorkbookCtor();

  if (req.source) {
    await wb.xlsx.load(req.source);
  } else {
    wb.creator = 'QuickSheet';
    wb.lastModifiedBy = 'QuickSheet';
  }
  wb.calcProperties = { ...(wb.calcProperties ?? {}), fullCalcOnLoad: true };

  for (const name of req.deletedSheetNames) {
    const ws = wb.getWorksheet(name);
    if (ws) wb.removeWorksheet(ws.id);
  }

  // 需要改名的 patch 表先改成临时名，避免与目标名冲突
  const renamed = req.sheets.filter(
    (s) => s.kind === 'patch' && s.originalName && s.name !== s.originalName,
  );
  const tempWorksheets = new Map<string, AnyWorksheet>();
  let tempSeq = 0;
  for (const sheet of renamed) {
    const ws = wb.getWorksheet(sheet.originalName);
    if (!ws) continue;
    tempSeq += 1;
    ws.name = `__quicksheet_tmp_${tempSeq}`;
    tempWorksheets.set(sheet.id, ws);
  }

  // 移除需要重建的旧表
  for (const sheet of req.sheets) {
    if (sheet.kind !== 'rebuild' || !sheet.originalName) continue;
    const old = wb.getWorksheet(sheet.originalName);
    if (old) wb.removeWorksheet(old.id);
  }

  // 重建表
  for (const sheet of req.sheets) {
    if (sheet.kind !== 'rebuild') continue;
    const ws = wb.addWorksheet(sheet.name);
    fillSheet(ws, sheet);
  }

  // 临时名恢复为最终名
  for (const sheet of renamed) {
    const ws = tempWorksheets.get(sheet.id);
    if (ws) ws.name = sheet.name;
  }

  // 单元格补丁
  const byId = new Map(req.sheets.map((s) => [s.id, s]));
  for (const patch of req.patches) {
    const sheet = byId.get(patch.sheetId);
    if (!sheet || sheet.kind !== 'patch') continue;
    const ws = wb.getWorksheet(sheet.name);
    if (!ws) continue;
    const target = ws.getCell(patch.row + 1, patch.col + 1);
    if (!patch.cell) {
      target.value = null;
      if (patch.styleFacets?.length || patch.numFmtChanged) {
        applyFacets(target, null, patch.styleFacets ?? [], !!patch.numFmtChanged);
      }
      continue;
    }
    target.value = toExcelValue(patch.cell);
    if (patch.styleFacets) {
      applyFacets(target, patch.cell, patch.styleFacets, !!patch.numFmtChanged);
      continue;
    }
    if (patch.cell.z) target.numFmt = patch.cell.z;
    const alignment: any = { ...(target.alignment ?? {}) };
    if (patch.styleChanged) {
      // 用户显式改过对齐方式：按模型写入水平/垂直对齐，并按需清除原值
      if (patch.cell.s?.align) alignment.horizontal = patch.cell.s.align;
      else delete alignment.horizontal;
      if (patch.cell.s?.valign) alignment.vertical = patch.cell.s.valign;
      else delete alignment.vertical;
    }
    // 自动换行只以模型为准，其余对齐属性在未显式修改时保留 Excel 原值
    if (patch.cell.s?.wrap) alignment.wrapText = true;
    else delete alignment.wrapText;
    target.alignment = Object.keys(alignment).length ? alignment : undefined;
  }

  // 合并区域替换（合并/拆分单元格后）
  for (const sheet of req.sheets) {
    if (sheet.kind !== 'patch' || !sheet.replaceMerges) continue;
    const ws = wb.getWorksheet(sheet.name);
    if (!ws) continue;
    const existing: string[] = Array.isArray(ws.model?.merges) ? [...ws.model.merges] : [];
    for (const range of existing) {
      try {
        ws.unMergeCells(range);
      } catch {
        // 忽略无法拆分的异常区域
      }
    }
    for (const [addr, [colspan, rowspan]] of sheet.merges ?? []) {
      if (colspan <= 1 && rowspan <= 1) continue;
      const coord = decodeCellName(addr);
      if (!coord) continue;
      // 合并只保留左上角的值，清掉其余单元格，和 Excel 的合并语义一致
      for (let row = coord.row; row < coord.row + rowspan; row += 1) {
        for (let col = coord.col; col < coord.col + colspan; col += 1) {
          if (row === coord.row && col === coord.col) continue;
          ws.getCell(row + 1, col + 1).value = null;
        }
      }
      try {
        ws.mergeCells(coord.row + 1, coord.col + 1, coord.row + rowspan, coord.col + colspan);
      } catch {
        // 重叠合并区域：跳过，避免整次保存失败
      }
    }
  }

  // 行高/列宽：重建表已由 fillSheet 写入，这里同时覆盖补丁表拖拽调整过的尺寸
  for (const sheet of req.sheets) {
    const ws = wb.getWorksheet(sheet.name);
    if (!ws) continue;
    if (sheet.kind === 'patch') applySheetMeta(ws, sheet);
    for (const [col, px] of sheet.colWidths ?? []) {
      ws.getColumn(col + 1).width = pxToChars(px);
    }
    for (const [row, px] of sheet.rowHeights ?? []) {
      ws.getRow(row + 1).height = Math.round(px * 0.75 * 100) / 100;
    }
  }

  // 工作表顺序
  req.sheets.forEach((sheet, index) => {
    const ws = wb.getWorksheet(sheet.name);
    if (ws) (ws as any).orderNo = index + 1;
  });

  const out = await wb.xlsx.writeBuffer();
  let buffer: ArrayBuffer;
  if (out instanceof ArrayBuffer) {
    buffer = out;
  } else if (ArrayBuffer.isView(out)) {
    buffer = out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength) as ArrayBuffer;
  } else {
    const u8 = new Uint8Array(out);
    buffer = u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
  }
  return buffer;
}

self.onmessage = async (event: MessageEvent<{ id: number; request: SaveXlsxRequest }>) => {
  const { id, request } = event.data;
  try {
    const bytes = await saveWorkbook(request);
    const response: SaveXlsxResponse = { id, ok: true, bytes };
    self.postMessage(response, [bytes]);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const response: SaveXlsxResponse = { id, ok: false, error: message };
    self.postMessage(response);
  }
};

export {};