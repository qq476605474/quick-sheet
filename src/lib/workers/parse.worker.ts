/// <reference lib="webworker" />
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import type {
  BorderLine,
  CellBorders,
  CellModel,
  CellStyle,
  CellType,
  ParseWorkerRequest,
  ParseWorkerResponse,
  SheetModel,
  WorkbookModel,
} from '../types';
import { cellName, charsToPx, dateToSerial, fileBaseName, fileNameOf } from '../utils';
import { normalizeStyle } from '../model/styles';
import { detectHeaderRows } from '../model/view';

function typeOf(raw: unknown): CellType {
  if (raw === 'n' || raw === 'b' || raw === 'd' || raw === 'e' || raw === 's') return raw;
  return 's';
}

function normalizeCell(raw: any): CellModel | null {
  if (!raw || typeof raw !== 'object') return null;
  let v = raw.v;
  let t = typeOf(raw.t);
  let f = typeof raw.f === 'string' ? raw.f : undefined;
  if (f && f.startsWith('=')) f = f.slice(1);
  const z = typeof raw.z === 'string' ? raw.z : undefined;
  let w = typeof raw.w === 'string' ? raw.w : undefined;
  if (v instanceof Date) {
    v = dateToSerial(v);
    t = 'n';
  }
  const s = raw.s ? normalizeStyle(raw.s) : undefined;
  if (v == null && !f && !s && !z) return null;
  if (v === '' && !f && !s && !z) return null;
  if (w == null && typeof v === 'number' && z) {
    try {
      const formatted = XLSX.SSF.format(z, v);
      if (typeof formatted === 'string') w = formatted;
    } catch {
      // ignore
    }
  }
  return { v: v ?? null, t, w, f, z, s };
}

function sheetNameForFile(fileName: string): string {
  const base = fileBaseName(fileName).trim() || 'Sheet1';
  const safe = base.replace(/[\[\]:*?/\\]/g, '_').slice(0, 31);
  return safe || 'Sheet1';
}

function detectDelimiter(text: string, fallback: string): string {
  const candidates = [',', ';', '\t', '|'];
  const counts = new Map<string, number>(candidates.map((c) => [c, 0]));
  let inQuotes = false;
  const limit = Math.min(text.length, 30000);
  for (let i = 0; i < limit; i += 1) {
    const ch = text[i];
    if (ch === '"') {
      if (inQuotes && text[i + 1] === '"') {
        i += 1;
        continue;
      }
      inQuotes = !inQuotes;
      continue;
    }
    if (inQuotes) continue;
    if (counts.has(ch)) counts.set(ch, (counts.get(ch) ?? 0) + 1);
  }
  let best = fallback;
  let bestCount = -1;
  for (const c of candidates) {
    const n = counts.get(c) ?? 0;
    if (n > bestCount) {
      best = c;
      bestCount = n;
    }
  }
  return bestCount > 0 ? best : fallback;
}

function detectLineEnding(text: string): '\n' | '\r\n' {
  return text.includes('\r\n') ? '\r\n' : '\n';
}

function parseDelimited(req: Extract<ParseWorkerRequest, { kind: 'text' }>): WorkbookModel {
  const text = req.text;
  const fallback = req.format === 'tsv' ? '\t' : ',';
  const delimiter = req.delimiter ?? (req.format === 'tsv' ? '\t' : detectDelimiter(text, fallback));
  const parsed = XLSX.read(text, {
    type: 'string',
    raw: true,
    FS: delimiter,
    cellText: false,
    cellStyles: false,
  });
  const firstName = parsed.SheetNames[0];
  const ws: any = firstName ? parsed.Sheets[firstName] : undefined;

  const cells = new Map<number, Map<number, CellModel>>();
  let maxRow = -1;
  let maxCol = -1;
  if (ws && ws['!ref']) {
    const range = XLSX.utils.decode_range(ws['!ref']);
    maxRow = range.e.r;
    maxCol = range.e.c;
    const data = ws['!data'];
    for (let r = range.s.r; r <= range.e.r; r += 1) {
      for (let c = range.s.c; c <= range.e.c; c += 1) {
        const raw = data ? data[r]?.[c] : ws[XLSX.utils.encode_cell({ r, c })];
        if (!raw) continue;
        const value = raw.v;
        if (value == null || value === '') continue;
        const cell: CellModel = { v: String(value), t: 's', w: String(value) };
        let row = cells.get(r);
        if (!row) {
          row = new Map();
          cells.set(r, row);
        }
        row.set(c, cell);
      }
    }
  }

  const sheet: SheetModel = {
    id: 'csv_sheet',
    name: sheetNameForFile(req.fileName),
    originalName: '',
    cells,
    merges: new Map(),
    colWidths: new Map(),
    rowHeights: new Map(),
    maxRow,
    maxCol,
    view: { filters: [], headerRows: 0, viewRows: null },
  };
  sheet.view.headerRows = detectHeaderRows(sheet);

  return {
    filePath: req.filePath,
    fileName: req.fileName,
    format: req.format,
    encoding: req.encoding,
    delimiter,
    lineEnding: req.lineEnding ?? detectLineEnding(text),
    bom: req.bom ?? (req.encoding === 'utf-8-bom' || req.encoding.startsWith('utf-16')),
    endsWithNewline: req.endsWithNewline ?? /\r?\n$/.test(text),
    sheets: [sheet],
    activeSheetId: sheet.id,
    lossyFeatures: [],
    removedSheets: [],
  };
}

function excelColor(value: unknown): string | undefined {
  if (!value) return undefined;
  const raw = typeof value === 'string' ? value : (value as { argb?: unknown }).argb;
  if (typeof raw !== 'string') return undefined;
  const hex = raw.replace(/^#/, '');
  if (/^[0-9a-f]{8}$/i.test(hex)) return `#${hex.slice(-6).toLowerCase()}`;
  if (/^[0-9a-f]{6}$/i.test(hex)) return `#${hex.toLowerCase()}`;
  return undefined;
}

function styleFromExcel(cell: any): CellStyle | undefined {
  const style: CellStyle = {};
  const font = cell?.font;
  if (font) {
    if (font.bold) style.bold = true;
    if (font.italic) style.italic = true;
    if (font.underline) style.underline = true;
    if (font.strike) style.strike = true;
    if (typeof font.size === 'number' && font.size > 0) style.fontSize = font.size;
    if (typeof font.name === 'string' && font.name) style.fontName = font.name;
    const color = excelColor(font.color);
    if (color) style.color = color;
  }
  const fill: any = cell?.fill;
  if (fill && fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    const color = excelColor(fill.fgColor) ?? excelColor(fill.bgColor);
    if (color) style.fill = color;
  }
  const align: any = cell?.alignment;
  if (align) {
    const horizontal = String(align.horizontal ?? '');
    if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') {
      style.align = horizontal;
    } else if (horizontal === 'centerContinuous' || horizontal === 'distributed') {
      style.align = 'center';
    } else if (horizontal === 'justify') {
      style.align = 'left';
    }
    if (align.vertical === 'top' || align.vertical === 'middle' || align.vertical === 'bottom') {
      style.valign = align.vertical;
    }
    if (align.wrapText) style.wrap = true;
  }
  const border: any = cell?.border;
  if (border) {
    const borders: CellBorders = {};
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const b = border[side];
      if (!b || !b.style || b.style === 'none') continue;
      const line: BorderLine = borderLineOf(String(b.style));
      const color = excelColor(b.color);
      borders[side] = color ? { style: line, color } : { style: line };
    }
    if (Object.keys(borders).length) style.border = borders;
  }
  return Object.keys(style).length ? style : undefined;
}

function borderLineOf(style: string): BorderLine {
  const s = style.toLowerCase();
  if (s === 'medium') return 'medium';
  if (s === 'thick') return 'thick';
  if (s === 'double') return 'double';
  if (s.includes('dash')) return 'dashed';
  if (s === 'dotted' || s === 'hair' || s.includes('dotted')) return 'dotted';
  return 'thin';
}

function excelResult(value: unknown): { v: CellModel['v']; t: CellType } {
  if (value instanceof Date) {
    return { v: (value.getTime() - Date.UTC(1899, 11, 30)) / 86400000, t: 'n' };
  }
  if (typeof value === 'number') return { v: value, t: 'n' };
  if (typeof value === 'boolean') return { v: value, t: 'b' };
  if (value && typeof value === 'object' && 'error' in (value as object)) {
    return { v: String((value as { error: unknown }).error), t: 'e' };
  }
  if (value == null) return { v: null, t: 's' };
  return { v: String(value), t: 's' };
}

function excelDisplay(v: CellModel['v'], t: CellType, z?: string): string | undefined {
  if (t === 'b') return v ? 'TRUE' : 'FALSE';
  if (t === 'e') return v == null ? undefined : String(v);
  if (t === 'n' && typeof v === 'number') {
    if (z) {
      try {
        const out = XLSX.SSF.format(z, v);
        if (typeof out === 'string') return out;
      } catch {
        // 忽略无法识别的数字格式
      }
    }
    return String(v);
  }
  if (typeof v === 'string') return v;
  return undefined;
}

function cellFromExcel(cell: any): CellModel | null {
  const s = styleFromExcel(cell);
  const z = typeof cell?.numFmt === 'string' && cell.numFmt ? cell.numFmt : undefined;
  const raw = cell?.value;
  if (raw == null) {
    if (!s) return null;
    return { v: null, t: 's', s };
  }

  let v: CellModel['v'] = null;
  let t: CellType = 's';
  let f: string | undefined;

  if (raw instanceof Date) {
    v = (raw.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
    t = 'n';
  } else if (typeof raw === 'string') {
    v = raw;
  } else if (typeof raw === 'number') {
    v = raw;
    t = 'n';
  } else if (typeof raw === 'boolean') {
    v = raw;
    t = 'b';
  } else if (Array.isArray(raw.richText)) {
    v = raw.richText.map((part: { text?: string }) => part.text ?? '').join('');
  } else if (typeof raw === 'object') {
    const obj = raw as Record<string, any>;
    if ('error' in obj) {
      v = String(obj.error);
      t = 'e';
    } else if ('formula' in obj || 'sharedFormula' in obj) {
      const mapped = excelResult(obj.result);
      v = mapped.v;
      t = mapped.t;
      if (typeof obj.formula === 'string') f = obj.formula.replace(/^=/, '');
    } else if ('text' in obj) {
      v = String(obj.text ?? '');
    } else {
      v = String(raw);
    }
  } else {
    v = String(raw);
  }

  if (v === '' && !f && !s) return null;
  const w = excelDisplay(v, t, z);
  return { v, t, w, f, z, s };
}

function sheetIdFor(index: number, name: string): string {
  return `s_${index}_${name.replace(/[^a-zA-Z0-9一-龥]/g, '_').slice(0, 12)}`;
}

async function parseXlsx(req: Extract<ParseWorkerRequest, { kind: 'binary' }>): Promise<WorkbookModel> {
  const parsed = new ExcelJS.Workbook();
  await parsed.xlsx.load(new Uint8Array(req.bytes) as any);

  const sheets: SheetModel[] = parsed.worksheets.map((ws, index) => {
    const cells = new Map<number, Map<number, CellModel>>();
    let maxRow = -1;
    let maxCol = -1;

    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const model = cellFromExcel(cell);
        if (!model) return;
        const r = rowNumber - 1;
        const c = colNumber - 1;
        let rowMap = cells.get(r);
        if (!rowMap) {
          rowMap = new Map();
          cells.set(r, rowMap);
        }
        rowMap.set(c, model);
        if (r > maxRow) maxRow = r;
        if (c > maxCol) maxCol = c;
      });
    });

    const merges = new Map<string, [number, number]>();
    const rawMerges: string[] = Array.isArray((ws as any).model?.merges)
      ? (ws as any).model.merges
      : [];
    for (const raw of rawMerges) {
      const rangeText = String(raw).split('!').pop() ?? '';
      let range: XLSX.Range;
      try {
        range = XLSX.utils.decode_range(rangeText);
      } catch {
        continue;
      }
      const colspan = range.e.c - range.s.c + 1;
      const rowspan = range.e.r - range.s.r + 1;
      if (colspan <= 1 && rowspan <= 1) continue;
      merges.set(cellName(range.s.r, range.s.c), [colspan, rowspan]);
      // ExcelJS 会给合并区域内每个单元格返回相同值，只保留左上角锚点
      for (let rr = range.s.r; rr <= range.e.r; rr += 1) {
        const rowMap = cells.get(rr);
        if (!rowMap) continue;
        for (let cc = range.s.c; cc <= range.e.c; cc += 1) {
          if (rr === range.s.r && cc === range.s.c) continue;
          rowMap.delete(cc);
        }
      }
      maxRow = Math.max(maxRow, range.e.r);
      maxCol = Math.max(maxCol, range.e.c);
    }

    const colWidths = new Map<number, number>();
    const columnCount = Math.max(ws.columnCount, maxCol + 1);
    for (let i = 1; i <= columnCount; i += 1) {
      const col = ws.getColumn(i);
      const width = typeof col.width === 'number' ? col.width : undefined;
      if (width != null && Number.isFinite(width)) {
        colWidths.set(i - 1, Math.min(1000, Math.max(24, charsToPx(width))));
      }
    }

    const rowHeights = new Map<number, number>();
    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      if (typeof row.height === 'number' && Number.isFinite(row.height)) {
        rowHeights.set(rowNumber - 1, Math.min(1000, Math.max(12, (row.height * 96) / 72)));
      }
    });

    if (cells.size === 0 && merges.size === 0) {
      maxRow = -1;
      maxCol = -1;
    }

    const state = (ws as any).state;
    const protection = (ws as any).sheetProtection;
    const sheet: SheetModel = {
      id: sheetIdFor(index, ws.name),
      name: ws.name,
      originalName: ws.name,
      cells,
      merges,
      colWidths,
      rowHeights,
      maxRow,
      maxCol,
      view: { filters: [], headerRows: 0, viewRows: null },
      state: state === 'hidden' || state === 'veryHidden' ? state : 'visible',
      protection:
        protection && typeof protection === 'object'
          ? { sheet: true, raw: { ...protection } }
          : null,
    };
    sheet.view.headerRows = detectHeaderRows(sheet);
    return sheet;
  });

  return {
    filePath: req.filePath,
    fileName: req.fileName,
    format: 'xlsx',
    sheets,
    activeSheetId: sheets[0]?.id ?? '',
    lossyFeatures: [],
    removedSheets: [],
  };
}

function parseXls(req: Extract<ParseWorkerRequest, { kind: 'binary' }>): WorkbookModel {
  const parsed = XLSX.read(new Uint8Array(req.bytes), {
    type: 'array',
    cellStyles: true,
    cellNF: true,
    cellText: true,
    dense: true,
  });

  const sheets: SheetModel[] = parsed.SheetNames.map((name, index) => {
    const ws: any = parsed.Sheets[name] ?? {};
    const cells = new Map<number, Map<number, CellModel>>();
    let maxRow = -1;
    let maxCol = -1;
    const range = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : null;
    if (range) {
      maxRow = range.e.r;
      maxCol = range.e.c;
      const data = ws['!data'];
      for (let r = range.s.r; r <= range.e.r; r += 1) {
        const rowData = data ? data[r] : undefined;
        for (let c = range.s.c; c <= range.e.c; c += 1) {
          const raw = rowData ? rowData[c] : ws[XLSX.utils.encode_cell({ r, c })];
          const cell = normalizeCell(raw);
          if (!cell) continue;
          let row = cells.get(r);
          if (!row) {
            row = new Map();
            cells.set(r, row);
          }
          row.set(c, cell);
        }
      }
    }

    const merges = new Map<string, [number, number]>();
    const rawMerges: any[] = Array.isArray(ws['!merges']) ? ws['!merges'] : [];
    for (const m of rawMerges) {
      if (!m?.s || !m?.e) continue;
      const colspan = m.e.c - m.s.c + 1;
      const rowspan = m.e.r - m.s.r + 1;
      if (colspan <= 1 && rowspan <= 1) continue;
      merges.set(cellName(m.s.r, m.s.c), [colspan, rowspan]);
      maxRow = Math.max(maxRow, m.e.r);
      maxCol = Math.max(maxCol, m.e.c);
    }

    const colWidths = new Map<number, number>();
    const cols: any[] = Array.isArray(ws['!cols']) ? ws['!cols'] : [];
    cols.forEach((col, i) => {
      if (!col) return;
      let px: number | undefined;
      if (typeof col.wpx === 'number') px = col.wpx;
      else if (typeof col.wch === 'number') px = charsToPx(col.wch);
      else if (typeof col.width === 'number') px = charsToPx(col.width);
      if (px != null && Number.isFinite(px)) colWidths.set(i, Math.min(1000, Math.max(24, px)));
    });

    const rowHeights = new Map<number, number>();
    const rows: any[] = Array.isArray(ws['!rows']) ? ws['!rows'] : [];
    rows.forEach((row, i) => {
      if (!row) return;
      let px: number | undefined;
      if (typeof row.hpx === 'number') px = row.hpx;
      else if (typeof row.hpt === 'number') px = (row.hpt * 96) / 72;
      if (px != null && Number.isFinite(px)) rowHeights.set(i, Math.min(1000, Math.max(12, px)));
    });

    const hidden = (parsed as any).Workbook?.Sheets?.[index]?.Hidden;
    const sheet: SheetModel = {
      id: `s_${index}_${name.replace(/[^a-zA-Z0-9一-龥]/g, '_').slice(0, 12)}`,
      name,
      originalName: name,
      cells,
      merges,
      colWidths,
      rowHeights,
      maxRow,
      maxCol,
      view: { filters: [], headerRows: 0, viewRows: null },
      state: hidden === 2 ? 'veryHidden' : hidden === 1 ? 'hidden' : 'visible',
      protection: null,
    };
    sheet.view.headerRows = detectHeaderRows(sheet);
    return sheet;
  });

  return {
    filePath: req.filePath,
    fileName: req.fileName,
    format: req.format,
    sheets,
    activeSheetId: sheets[0]?.id ?? '',
    // 旧版 .xls 保存时由 SheetJS 整本重建，样式/行高/公式/保护无法写回；保护也无法在本工具内撤销
    lossyFeatures: [
      '旧版 .xls 的字体、填充、边框、行高、公式与工作表保护（保存时会重建，仅保留值、数字格式、合并和列宽；如有保护请先用 Excel 撤销）',
    ],
    removedSheets: [],
  };
}

self.onmessage = async (event: MessageEvent<{ id: number; request: ParseWorkerRequest }>) => {
  const { id, request } = event.data;
  try {
    const workbook =
      request.kind === 'text'
        ? parseDelimited(request)
        : request.format === 'xlsx'
          ? await parseXlsx(request)
          : parseXls(request);
    const response: ParseWorkerResponse = { id, ok: true, workbook };
    self.postMessage(response);
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const response: ParseWorkerResponse = { id, ok: false, error: message };
    self.postMessage(response);
  }
};

export {};