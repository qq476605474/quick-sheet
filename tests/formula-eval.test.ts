import { describe, expect, it } from 'vitest';
import type { CellModel, SheetModel, WorkbookModel } from '../src/lib/types';
import { createSheet, setCellRaw } from '../src/lib/model/workbook';
import { decodeCellName } from '../src/lib/utils';
import { evaluateFormulaText, recalculateWorkbook } from '../src/lib/model/formulaEval';

function addCell(sheet: SheetModel, addr: string, cell: CellModel): void {
  const coord = decodeCellName(addr);
  if (!coord) throw new Error(`bad addr ${addr}`);
  setCellRaw(sheet, coord.row, coord.col, cell);
}

function num(addr: string, value: number): [string, CellModel] {
  return [addr, { v: value, t: 'n', w: String(value) }];
}

function formula(addr: string, f: string, cached: CellModel['v'] = null): [string, CellModel] {
  return [addr, { v: cached, t: 'n', w: '', f }];
}

function makeWorkbook(cells: Array<[string, CellModel]>, name = 'Sheet1'): {
  wb: WorkbookModel;
  sheet: SheetModel;
} {
  const sheet = createSheet(name);
  for (const [addr, cell] of cells) addCell(sheet, addr, cell);
  const wb: WorkbookModel = {
    filePath: '',
    fileName: 't.xlsx',
    format: 'xlsx',
    sheets: [sheet],
    activeSheetId: sheet.id,
    lossyFeatures: [],
    removedSheets: [],
  };
  return { wb, sheet };
}

function evalText(f: string, cells: Array<[string, CellModel]> = []) {
  const { wb, sheet } = makeWorkbook(cells);
  return evaluateFormulaText(wb, sheet, f);
}

describe('formula evaluation', () => {
  it('evaluates arithmetic precedence, parentheses, power and percent', () => {
    expect(evalText('1+2*3')).toMatchObject({ ok: true, value: 7 });
    expect(evalText('(1+2)*3')).toMatchObject({ ok: true, value: 9 });
    expect(evalText('10/4')).toMatchObject({ ok: true, value: 2.5 });
    expect(evalText('2^3')).toMatchObject({ ok: true, value: 8 });
    expect(evalText('50%')).toMatchObject({ ok: true, value: 0.5 });
    expect(evalText('-2^2')).toMatchObject({ ok: true, value: 4 });
  });

  it('supports cell references and ranges', () => {
    const cells: Array<[string, CellModel]> = [num('A1', 1), num('A2', 2), num('A3', 3), num('B1', 10)];
    expect(evalText('A1+A2*2', cells)).toMatchObject({ ok: true, value: 5 });
    expect(evalText('SUM(A1:A3)', cells)).toMatchObject({ ok: true, value: 6 });
    expect(evalText('AVERAGE(A1:A3)', cells)).toMatchObject({ ok: true, value: 2 });
    expect(evalText('MAX(A1:A3, B1)', cells)).toMatchObject({ ok: true, value: 10 });
    expect(evalText('MIN(A1:A3,B1)', cells)).toMatchObject({ ok: true, value: 1 });
    expect(evalText('COUNT(A1:A3)', cells)).toMatchObject({ ok: true, value: 3 });
    expect(evalText('SUM(A:A)', cells)).toMatchObject({ ok: true, value: 6 });
  });

  it('supports common math and logic functions', () => {
    expect(evalText('MOD(7,3)')).toMatchObject({ ok: true, value: 1 });
    expect(evalText('MOD(-7,3)')).toMatchObject({ ok: true, value: 2 });
    expect(evalText('ROUND(2.345,2)')).toMatchObject({ ok: true, value: 2.35 });
    expect(evalText('ROUND(-2.5,0)')).toMatchObject({ ok: true, value: -3 });
    expect(evalText('ABS(-4)')).toMatchObject({ ok: true, value: 4 });
    expect(evalText('IF(2>1,"yes","no")')).toMatchObject({ ok: true, value: 'yes' });
    expect(evalText('IF(A1>5,"big","small")', [num('A1', 3)])).toMatchObject({ ok: true, value: 'small' });
    expect(evalText('COUNTA(A1:A3)', [num('A1', 1), ['A2', { v: 'x', t: 's', w: 'x' }], ['A3', { v: true, t: 'b', w: 'TRUE' }]])).toMatchObject({ ok: true, value: 3 });
  });

  it('returns errors for invalid arithmetic', () => {
    expect(evalText('1/0')).toEqual({ ok: false, error: '#DIV/0!' });
    expect(evalText('SQRT(-1)')).toEqual({ ok: false, error: '#NUM!' });
    expect(evalText('"a"+1')).toEqual({ ok: false, error: '#VALUE!' });
  });

  it('marks unsupported functions without destroying cached values', () => {
    const result = evalText('VLOOKUP(1,A1:B2,2,FALSE)', [num('A1', 1)]);
    expect(result.ok).toBe(false);
    expect(result.unsupported).toBe(true);

    const cached = makeWorkbook([
      ['A1', { v: 42, t: 'n', w: '42', f: 'VLOOKUP(1,B1:C9,2,FALSE)' }],
      formula('A2', 'VLOOKUP(1,B1:C9,2,FALSE)', null),
    ]);
    const changes = recalculateWorkbook(cached.wb);
    expect(changes.some((change) => change.row === 0)).toBe(false);
    const fresh = changes.find((change) => change.row === 1);
    expect(fresh?.after.w).toBe('#NAME?');
  });

  it('resolves cross-sheet references and recalculates dependents', () => {
    const first = createSheet('汇总');
    const second = createSheet('数据');
    addCell(first, 'A1', { v: 1, t: 'n', w: '1' });
    addCell(first, 'B1', { v: null, t: 'n', w: '', f: "数据!A1*2" });
    addCell(second, 'A1', { v: 5, t: 'n', w: '5' });
    const wb: WorkbookModel = {
      filePath: '',
      fileName: 't.xlsx',
      format: 'xlsx',
      sheets: [first, second],
      activeSheetId: first.id,
      lossyFeatures: [],
      removedSheets: [],
    };
    expect(evaluateFormulaText(wb, first, "数据!A1+1")).toMatchObject({ ok: true, value: 6 });
    const changes = recalculateWorkbook(wb);
    const b1 = changes.find((change) => change.sheetId === first.id && change.row === 0 && change.col === 1);
    expect(b1?.after.v).toBe(10);
    expect(b1?.after.w).toBe('10');
  });

  it('recalculates dependent formulas when a referenced cell changes', () => {
    const { wb, sheet } = makeWorkbook([
      num('A1', 2),
      formula('B1', 'A1*3', 6),
      formula('C1', 'B1+1', 7),
    ]);
    addCell(sheet, 'A1', { v: 5, t: 'n', w: '5' });
    const changes = recalculateWorkbook(wb);
    const byCol = new Map(changes.map((change) => [change.col, change.after]));
    expect(byCol.get(1)?.v).toBe(15);
    expect(byCol.get(2)?.v).toBe(16);
  });

  it('detects circular references instead of hanging', () => {
    const { wb } = makeWorkbook([formula('A1', 'B1', null), formula('B1', 'A1', null)]);
    const changes = recalculateWorkbook(wb);
    expect(changes.map((change) => change.after.w)).toContain('#REF!');
  });

  it('keeps number formats in cached display text', () => {
    const { wb } = makeWorkbook([
      num('A1', 0.25),
      ['B1', { v: null, t: 'n', w: '', f: 'A1', z: '0.00%' }],
    ]);
    const changes = recalculateWorkbook(wb);
    const b1 = changes.find((change) => change.sheetId === wb.sheets[0].id && change.row === 0 && change.col === 1);
    expect(b1?.after.w).toBe('25.00%');
  });
});