import { describe, expect, it } from 'vitest';
import { buildSaveXlsxRequest } from '../src/lib/io/save';
import { createSheet, setCellRaw } from '../src/lib/model/workbook';
import { offsetFormula } from '../src/lib/model/formula';
import { diffStyleFacets } from '../src/lib/model/styles';
import { parseClipboardText, serializeCellsToTsv } from '../src/lib/clipboard';
import { insertCells, deleteCells } from '../src/lib/model/cellOps';
import { parseSelectionInput, selectionLabel } from '../src/lib/selection';
import type { CellModel, WorkbookModel } from '../src/lib/types';

function xlsxBook(sheet = createSheet('Sheet1', 'Sheet1'), overrides: Partial<WorkbookModel> = {}): WorkbookModel {
  return {
    filePath: '/data/book.xlsx',
    fileName: 'book.xlsx',
    format: 'xlsx',
    sheets: [sheet],
    activeSheetId: sheet.id,
    lossyFeatures: [],
    removedSheets: [],
    ...overrides,
  };
}

describe('offsetFormula', () => {
  it('平移相对引用并保留绝对引用', () => {
    expect(offsetFormula('A1+$B$2+C$3+$D4', 2, 1)).toBe('B3+$B$2+D$3+$D6');
  });

  it('保留字符串、跨表引用与区域引用', () => {
    expect(offsetFormula('SUM(A1:B2)+"A1"+\'表 1\'!A1', 1, 1)).toBe(
      'SUM(B2:C3)+"A1"+\'表 1\'!A1',
    );
  });

  it('相对引用下移后越过 Z 列', () => {
    expect(offsetFormula('Z1+AA2', 0, 2)).toBe('AB1+AC2');
  });
});

describe('diffStyleFacets', () => {
  it('识别字体、填充、对齐与四边边框变化', () => {
    const base = { bold: true, align: 'left' as const, border: { top: { style: 'thin' as const } } };
    const next = {
      bold: true,
      italic: true,
      align: 'center' as const,
      fill: '#ffcc00',
      border: { top: { style: 'thin' as const }, left: { style: 'dashed' as const, color: '#ff0000' } },
    };
    expect(diffStyleFacets(base, next).sort()).toEqual(['align', 'border', 'fill', 'italic']);
  });
});

describe('保存请求的样式合并', () => {
  it('仅样式变化、没有值变化的单元格也会生成补丁', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    setCellRaw(sheet, 2, 3, { v: null, t: 's', s: { fill: '#ffeeaa' } });
    const wb = xlsxBook(sheet);
    const req = buildSaveXlsxRequest(wb, new Uint8Array([1]), [], [], [
      { sheetId: sheet.id, row: 2, col: 3, facets: ['fill'], numFmtChanged: false },
    ]);
    expect(req.patches).toHaveLength(1);
    expect(req.patches[0]).toMatchObject({
      row: 2,
      col: 3,
      styleFacets: ['fill'],
      numFmtChanged: false,
    });
    expect(req.patches[0].cell?.s?.fill).toBe('#ffeeaa');
  });

  it('同一单元格的值与样式修改合并为一个补丁', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    setCellRaw(sheet, 0, 0, { v: 1, t: 'n', z: '0.00', s: { bold: true } });
    const wb = xlsxBook(sheet);
    const req = buildSaveXlsxRequest(
      wb,
      new Uint8Array([1]),
      [{ sheetId: sheet.id, row: 0, col: 0 }],
      [],
      [{ sheetId: sheet.id, row: 0, col: 0, facets: ['bold'], numFmtChanged: true }],
    );
    expect(req.patches).toHaveLength(1);
    expect(req.patches[0].styleFacets).toEqual(['bold']);
    expect(req.patches[0].numFmtChanged).toBe(true);
  });

  it('补丁表仅在 changed 时携带隐藏状态与保护信息', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    sheet.state = 'hidden';
    sheet.protection = { sheet: true, raw: { sheet: true, spinCount: 100000 } };
    const wb = xlsxBook(sheet);
    const unchanged = buildSaveXlsxRequest(wb, new Uint8Array([1]), []);
    expect(unchanged.sheets[0].state).toBeUndefined();
    expect(unchanged.sheets[0].protection).toBeUndefined();

    sheet.stateChanged = true;
    sheet.protectionChanged = true;
    const changed = buildSaveXlsxRequest(wb, new Uint8Array([1]), []);
    expect(changed.sheets[0].state).toBe('hidden');
    expect(changed.sheets[0].protection?.raw?.spinCount).toBe(100000);
  });

  it('重建表始终携带状态与保护信息', () => {
    const sheet = createSheet('Sheet1', 'Sheet1');
    sheet.state = 'hidden';
    sheet.protection = null;
    const wb = xlsxBook(sheet);
    const req = buildSaveXlsxRequest(wb, null, []);
    expect(req.sheets[0].kind).toBe('rebuild');
    expect(req.sheets[0].state).toBe('hidden');
    expect(req.sheets[0].protection).toBeNull();
  });
});

describe('剪贴板 TSV', () => {
  it('解析制表符、换行与双引号转义', () => {
    const text = 'A\t含,逗号\n"有""引号"""\t"多\n行"';
    const matrix = parseClipboardText(text);
    expect(matrix.map((row) => row.map((cell) => cell.v))).toEqual([
      ['A', '含,逗号'],
      ['有"引号"', '多\n行'],
    ]);
  });

  it('序列化时对包含制表符/换行的文本加引号', () => {
    const cells = [[{ v: 'a\tb', t: 's' as const }, { v: 'c\nd', t: 's' as const }]];
    expect(serializeCellsToTsv(cells)).toBe('"a\tb"\t"c\nd"');
  });
});

describe('插入/删除单元格', () => {
  function sheetWithGrid() {
    const sheet = createSheet('S', 'S');
    for (let r = 0; r < 3; r += 1) {
      for (let c = 0; c < 3; c += 1) {
        setCellRaw(sheet, r, c, { v: `${r}${c}`, t: 's' });
      }
    }
    return sheet;
  }

  it('右移插入并撤销', () => {
    const sheet = sheetWithGrid();
    const action = insertCells(sheet, { top: 0, bottom: 0, left: 1, right: 1 }, 'right');
    expect(action).not.toBeNull();
    expect(sheet.cells.get(0)?.get(1)).toBeUndefined();
    expect(sheet.cells.get(0)?.get(2)?.v).toBe('01');
    expect(sheet.cells.get(0)?.get(3)?.v).toBe('02');
    action!.undo();
    expect(sheet.cells.get(0)?.get(1)?.v).toBe('01');
  });

  it('上移删除并更新最大行', () => {
    const sheet = sheetWithGrid();
    deleteCells(sheet, { top: 0, bottom: 0, left: 0, right: 2 }, 'up');
    expect(sheet.cells.get(0)?.get(0)?.v).toBe('10');
    expect(sheet.cells.has(2)).toBe(false);
    expect(sheet.maxRow).toBe(1);
  });

  it('范围包含合并单元格时拒绝操作', () => {
    const sheet = sheetWithGrid();
    sheet.merges.set('A1', [2, 1]);
    expect(insertCells(sheet, { top: 0, bottom: 0, left: 0, right: 0 }, 'down')).toBeNull();
  });
});

describe('名称框与选区标签', () => {
  it('显示整列、整行、全表与普通区域', () => {
    const sheet = createSheet('S');
    sheet.maxCol = 4;
    setCellRaw(sheet, 4, 4, { v: 'x', t: 's' });
    expect(selectionLabel({ x1: 1, y1: 0, x2: 1, y2: 4, kind: 'column' }, sheet)).toBe('B:B');
    expect(selectionLabel({ x1: 1, y1: 0, x2: 3, y2: 4, kind: 'column' }, sheet)).toBe('B:D');
    expect(selectionLabel({ x1: 0, y1: 1, x2: 4, y2: 4, kind: 'row' }, sheet)).toBe('2:5');
    expect(selectionLabel({ x1: 0, y1: 0, x2: 4, y2: 4, kind: 'all' }, sheet)).toBe('全选');
    expect(selectionLabel({ x1: 0, y1: 0, x2: 2, y2: 1 }, sheet)).toBe('A1:C2');
  });

  it('解析 B:B、2:5 与区域地址', () => {
    const sheet = createSheet('S');
    setCellRaw(sheet, 9, 4, { v: 'x', t: 's' });
    expect(parseSelectionInput('B:B', sheet)?.selection).toMatchObject({ x1: 1, x2: 1, kind: 'column' });
    expect(parseSelectionInput('2:5', sheet)?.selection).toMatchObject({ y1: 1, y2: 4, kind: 'row' });
    expect(parseSelectionInput('A1:C3', sheet)?.selection).toMatchObject({
      x1: 0,
      y1: 0,
      x2: 2,
      y2: 2,
      kind: 'cell',
    });
    expect(parseSelectionInput('??', sheet)?.error).toBeTruthy();
  });
});

describe('单元格模型', () => {
  it('纯样式空单元格在保存时被保留', () => {
    const sheet = createSheet('S', 'S');
    const cell: CellModel = { v: null, t: 's', s: { border: { bottom: { style: 'double' } } } };
    setCellRaw(sheet, 0, 0, cell);
    const req = buildSaveXlsxRequest(xlsxBook(sheet, { sheets: [sheet] }), null, []);
    expect(req.sheets[0].cells?.[0][2].s?.border?.bottom?.style).toBe('double');
  });
});
