import { describe, expect, it } from 'vitest';
import {
  buildSaveXlsxRequest,
  ensureExtension,
  pathJoin,
  serializeDelimited,
  suggestedSavePath,
} from '../src/lib/io/save';
import { createSheet, setCellRaw } from '../src/lib/model/workbook';
import type { CellModel, SheetModel, WorkbookModel } from '../src/lib/types';

function text(v: string): CellModel {
  return { v, t: 's', w: v };
}

function num(v: number): CellModel {
  return { v, t: 'n', w: String(v) };
}

function fill(sheet: SheetModel, rows: Array<Array<string | number | null>>): void {
  rows.forEach((row, r) => {
    row.forEach((value, c) => {
      if (value == null) return;
      setCellRaw(sheet, r, c, typeof value === 'number' ? num(value) : text(value));
    });
  });
}

function makeWorkbook(sheet: SheetModel, overrides: Partial<WorkbookModel> = {}): WorkbookModel {
  return {
    filePath: '/data/示例.csv',
    fileName: '示例.csv',
    format: 'csv',
    sheets: [sheet],
    activeSheetId: sheet.id,
    lossyFeatures: [],
    removedSheets: [],
    ...overrides,
  };
}

describe('serializeDelimited', () => {
  it('保留前导零，转义逗号、引号与换行', () => {
    const sheet = createSheet('示例');
    fill(sheet, [
      ['编号', '名称', '备注'],
      ['001', '含,逗号', '第一行\n第二行'],
      ['002', '有"引号"', ''],
    ]);
    const wb = makeWorkbook(sheet);
    expect(serializeDelimited(wb)).toBe(
      [
        '编号,名称,备注',
        '001,"含,逗号","第一行\n第二行"',
        '002,"有""引号""",',
      ].join('\n'),
    );
  });

  it('保留 CRLF 与结尾换行', () => {
    const sheet = createSheet('示例');
    fill(sheet, [
      ['A', 'B'],
      ['1', '2'],
    ]);
    const wb = makeWorkbook(sheet, { lineEnding: '\r\n', endsWithNewline: true });
    expect(serializeDelimited(wb)).toBe('A,B\r\n1,2\r\n');
  });

  it('TSV 使用制表符分隔，普通逗号无需加引号', () => {
    const sheet = createSheet('示例');
    fill(sheet, [
      ['名称', '备注'],
      ['含,逗号', '含\t制表符'],
    ]);
    const wb = makeWorkbook(sheet, { format: 'tsv', delimiter: '\t', fileName: '示例.tsv' });
    expect(serializeDelimited(wb)).toBe('名称\t备注\n含,逗号\t"含\t制表符"');
  });

  it('空表返回空字符串', () => {
    const sheet = createSheet('空表');
    expect(serializeDelimited(makeWorkbook(sheet))).toBe('');
  });

  it('数字与布尔取原始值而不是显示文本', () => {
    const sheet = createSheet('示例');
    setCellRaw(sheet, 0, 0, { v: 3.14, t: 'n', w: '3.14' });
    setCellRaw(sheet, 0, 1, { v: true, t: 'b', w: 'TRUE' });
    expect(serializeDelimited(makeWorkbook(sheet))).toBe('3.14,TRUE');
  });
});

describe('路径工具', () => {
  it('pathJoin 兼容 POSIX 与 Windows 目录', () => {
    expect(pathJoin('/Users/me', 'a.xlsx')).toBe('/Users/me/a.xlsx');
    expect(pathJoin('C:\\Users\\me', 'a.xlsx')).toBe('C:\\Users\\me\\a.xlsx');
    expect(pathJoin('', 'a.xlsx')).toBe('a.xlsx');
  });

  it('ensureExtension 不重复追加扩展名', () => {
    expect(ensureExtension('/tmp/a.xlsx', 'xlsx')).toBe('/tmp/a.xlsx');
    expect(ensureExtension('/tmp/a.XLSX', 'xlsx')).toBe('/tmp/a.XLSX');
    expect(ensureExtension('/tmp/a', 'xlsx')).toBe('/tmp/a.xlsx');
  });

  it('xls 原位保存到自身，xlsx 原位保存，forceXlsx 强制改扩展名', () => {
    const sheet = createSheet('Sheet1');
    const xls = makeWorkbook(sheet, {
      filePath: '/data/legacy.xls',
      fileName: 'legacy.xls',
      format: 'xls',
    });
    expect(suggestedSavePath(xls, false)).toBe('/data/legacy.xls');
    expect(suggestedSavePath(xls, true)).toBe('/data/legacy.xlsx');
    const xlsx = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    expect(suggestedSavePath(xlsx, false)).toBe('/data/book.xlsx');
    expect(suggestedSavePath(xlsx, true)).toBe('/data/book.xlsx');
  });
});

describe('buildSaveXlsxRequest', () => {
  it('普通工作表只提交 dirty 单元格补丁', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    fill(sheet, [
      ['名称', '金额'],
      ['一月', 100],
      ['二月', 200],
    ]);
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const src = new Uint8Array([1, 2, 3, 4]);
    const req = buildSaveXlsxRequest(wb, src, [{ sheetId: sheet.id, row: 1, col: 1 }]);
    expect(req.mode).toBe('xlsx');
    expect(req.source).not.toBeNull();
    expect(req.source!.byteLength).toBe(4);
    expect(req.sheets).toHaveLength(1);
    expect(req.sheets[0].kind).toBe('patch');
    expect(req.sheets[0].cells).toBeUndefined();
    expect(req.patches).toEqual([
      { sheetId: sheet.id, row: 1, col: 1, cell: { v: 100, t: 'n', w: '100' } },
    ]);
  });

  it('结构修改与新建工作表走 rebuild，并带上完整内容', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    fill(sheet, [['A', 'B'], ['1', 2]]);
    sheet.structural = true;
    const added = createSheet('新表');
    fill(added, [['X'], ['Y']]);
    added.isNew = true;
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
      sheets: [sheet, added],
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), []);
    expect(req.sheets.map((s) => s.kind)).toEqual(['rebuild', 'rebuild']);
    expect(req.sheets[0].cells).toHaveLength(4);
    expect(req.sheets[1].cells).toHaveLength(2);
    expect(req.patches).toEqual([]);
  });

  it('xls 转换不携带原文件字节，所有工作表重建', () => {
    const sheet = createSheet('旧版', '旧版');
    fill(sheet, [['值'], [3.14]]);
    const wb = makeWorkbook(sheet, {
      filePath: '/data/legacy.xls',
      fileName: 'legacy.xls',
      format: 'xls',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([9, 8, 7]), []);
    expect(req.mode).toBe('xls-to-xlsx');
    expect(req.source).toBeNull();
    expect(req.sheets[0].kind).toBe('rebuild');
  });

  it('普通工作表只提交本次调整过的行列尺寸', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    fill(sheet, [['A', 'B'], ['1', 2]]);
    sheet.colWidths.set(1, 180);
    sheet.colWidths.set(2, 220);
    sheet.rowHeights.set(0, 32);
    sheet.rowHeights.set(5, 40);
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), [], [
      { sheetId: sheet.id, kind: 'col', index: 1 },
      { sheetId: sheet.id, kind: 'row', index: 5 },
    ]);
    expect(req.sheets[0].kind).toBe('patch');
    expect(req.sheets[0].colWidths).toEqual([[1, 180]]);
    expect(req.sheets[0].rowHeights).toEqual([[5, 40]]);
    expect(req.sheets[0].cells).toBeUndefined();
  });

  it('重建工作表携带完整行列尺寸，忽略尺寸补丁', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    fill(sheet, [['A']]);
    sheet.structural = true;
    sheet.colWidths.set(0, 150);
    sheet.rowHeights.set(0, 30);
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), [], [
      { sheetId: sheet.id, kind: 'col', index: 0 },
    ]);
    expect(req.sheets[0].kind).toBe('rebuild');
    expect(req.sheets[0].colWidths).toEqual([[0, 150]]);
    expect(req.sheets[0].rowHeights).toEqual([[0, 30]]);
  });

  it('自动换行样式随单元格补丁提交', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    setCellRaw(sheet, 1, 1, { v: '多行内容', t: 's', s: { wrap: true } });
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), [
      { sheetId: sheet.id, row: 1, col: 1 },
    ]);
    expect(req.patches[0].cell?.s?.wrap).toBe(true);
  });

  it('数字格式随单元格补丁提交，清空内容也保留格式', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    setCellRaw(sheet, 1, 1, { v: 1234.5, t: 'n', w: '1,234.50', z: '#,##0.00' });
    setCellRaw(sheet, 2, 1, { v: null, t: 's', w: '', z: '@' });
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), [
      { sheetId: sheet.id, row: 1, col: 1 },
      { sheetId: sheet.id, row: 2, col: 1 },
    ]);
    expect(req.patches[0].cell?.z).toBe('#,##0.00');
    expect(req.patches[1].cell).toMatchObject({ v: null, z: '@' });
  });

  it('对齐等显式样式修改标记到对应补丁', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    setCellRaw(sheet, 1, 1, { v: '居中', t: 's', s: { align: 'center' } });
    setCellRaw(sheet, 1, 2, { v: '普通', t: 's' });
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(
      wb,
      new Uint8Array([1]),
      [
        { sheetId: sheet.id, row: 1, col: 1 },
        { sheetId: sheet.id, row: 1, col: 2 },
      ],
      [],
      [{ sheetId: sheet.id, row: 1, col: 1, facets: ['align'], numFmtChanged: false }],
    );
    expect(req.patches[0].styleFacets).toEqual(['align']);
    expect(req.patches[0].numFmtChanged).toBe(false);
    expect(req.patches[0].cell?.s?.align).toBe('center');
    expect(req.patches[1].styleFacets).toBeUndefined();
  });

  it('合并区域变化时补丁表提交完整合并信息', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    fill(sheet, [['A', 'B'], ['1', 2]]);
    sheet.merges.set('A1', [2, 1]);
    sheet.mergesChanged = true;
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), []);
    expect(req.sheets[0].kind).toBe('patch');
    expect(req.sheets[0].replaceMerges).toBe(true);
    expect(req.sheets[0].merges).toEqual([['A1', [2, 1]]]);
  });

  it('删除的工作表按名称去重提交', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    const wb = makeWorkbook(sheet, {
      filePath: '/data/book.xlsx',
      fileName: 'book.xlsx',
      format: 'xlsx',
      removedSheets: [
        { id: 's1', name: '旧表', index: 1 },
        { id: 's2', name: '旧表', index: 2 },
      ],
    });
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), []);
    expect(req.deletedSheetNames).toEqual(['旧表']);
  });
});