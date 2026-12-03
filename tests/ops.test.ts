import { describe, expect, it } from 'vitest';
import { translateFormula } from '../src/lib/model/formula';
import {
  deleteCols,
  deleteRows,
  insertCols,
  insertRows,
  mergeCellsRange,
  mergesInRange,
  unmergeCellsRange,
} from '../src/lib/model/ops';
import { createSheet, getCell, setCellRaw } from '../src/lib/model/workbook';
import type { CellModel, SheetModel } from '../src/lib/types';

function text(v: string): CellModel {
  return { v, t: 's', w: v };
}

function num(v: number): CellModel {
  return { v, t: 'n', w: String(v) };
}

function formula(f: string, v: number | string = 0): CellModel {
  return { v, t: typeof v === 'number' ? 'n' : 's', w: String(v), f };
}

function makeSumSheet(): SheetModel {
  const sheet = createSheet('测试');
  setCellRaw(sheet, 0, 0, text('名称'));
  setCellRaw(sheet, 0, 1, text('金额'));
  setCellRaw(sheet, 1, 0, text('鸡蛋'));
  setCellRaw(sheet, 1, 1, num(10));
  setCellRaw(sheet, 2, 0, text('牛奶'));
  setCellRaw(sheet, 2, 1, num(20));
  setCellRaw(sheet, 3, 0, text('合计'));
  setCellRaw(sheet, 3, 1, formula('SUM(B2:B3)', 30));
  return sheet;
}

describe('translateFormula', () => {
  it('插入行：范围内的引用扩展，起点之前的引用整体下移', () => {
    expect(translateFormula('SUM(B3:B6)', 'row', 'insert', 2, 1)).toBe('SUM(B4:B7)');
    expect(translateFormula('SUM(B3:B6)', 'row', 'insert', 3, 1)).toBe('SUM(B3:B7)');
    expect(translateFormula('B3', 'row', 'insert', 0, 1)).toBe('B4');
    expect(translateFormula('SUM(B3:B6)', 'row', 'insert', 0, 1)).toBe('SUM(B4:B7)');
  });

  it('删除行：范围收缩，单个引用被删时变为 #REF!', () => {
    expect(translateFormula('SUM(B3:B6)', 'row', 'delete', 2, 1)).toBe('SUM(B3:B5)');
    expect(translateFormula('B3', 'row', 'delete', 2, 1)).toBe('#REF!');
    expect(translateFormula('B6', 'row', 'delete', 2, 2)).toBe('B4');
  });

  it('插入/删除列', () => {
    expect(translateFormula('A1+B2', 'col', 'insert', 0, 1)).toBe('B1+C2');
    expect(translateFormula('SUM(A1:B2)', 'col', 'insert', 1, 1)).toBe('SUM(A1:C2)');
    expect(translateFormula('SUM(A1:D1)', 'col', 'delete', 1, 1)).toBe('SUM(A1:C1)');
  });

  it('保留绝对引用标记', () => {
    expect(translateFormula('$A$1+$B2', 'row', 'insert', 0, 1)).toBe('$A$2+$B3');
  });

  it('不修改字符串常量、函数名和跨表引用', () => {
    expect(translateFormula('IF(A1="A1","B2",B2)', 'row', 'insert', 0, 1)).toBe(
      'IF(A2="A1","B2",B3)',
    );
    expect(translateFormula('LOG10(A1)', 'row', 'insert', 0, 1)).toBe('LOG10(A2)');
    expect(translateFormula('Sheet1!A1+A1', 'row', 'insert', 0, 1)).toBe('Sheet1!A1+A2');
    expect(translateFormula('Sheet1!A1:B2+A1', 'row', 'insert', 0, 1)).toBe(
      'Sheet1!A1:B2+A2',
    );
    expect(translateFormula("'表 1'!A1+A1", 'row', 'insert', 0, 1)).toBe("'表 1'!A1+A2");
  });
});

describe('行列结构操作', () => {
  it('插入行后公式范围随动，撤销恢复原公式', () => {
    const sheet = makeSumSheet();
    const op = insertRows(sheet, 1, 1);
    expect(op).not.toBeNull();
    expect(sheet.maxRow).toBe(4);
    expect(getCell(sheet, 1, 0)).toBeNull();
    expect(getCell(sheet, 2, 0)?.v).toBe('鸡蛋');
    expect(getCell(sheet, 4, 1)?.f).toBe('SUM(B3:B4)');

    op!.undo();
    expect(sheet.maxRow).toBe(3);
    expect(getCell(sheet, 1, 0)?.v).toBe('鸡蛋');
    expect(getCell(sheet, 3, 1)?.f).toBe('SUM(B2:B3)');

    op!.redo();
    expect(sheet.maxRow).toBe(4);
    expect(getCell(sheet, 4, 1)?.f).toBe('SUM(B3:B4)');
  });

  it('删除行后公式范围收缩，撤销恢复被删内容', () => {
    const sheet = makeSumSheet();
    const op = deleteRows(sheet, 1, 1);
    expect(getCell(sheet, 1, 0)?.v).toBe('牛奶');
    expect(getCell(sheet, 2, 1)?.f).toBe('SUM(B2:B2)');

    op!.undo();
    expect(getCell(sheet, 1, 0)?.v).toBe('鸡蛋');
    expect(getCell(sheet, 3, 1)?.f).toBe('SUM(B2:B3)');
  });

  it('插入列后单元格与公式引用同步右移', () => {
    const sheet = makeSumSheet();
    sheet.cells.get(3)?.set(2, formula('SUM(A2:B2)', 30));
    const op = insertCols(sheet, 1, 1);
    expect(getCell(sheet, 1, 0)?.v).toBe('鸡蛋');
    expect(getCell(sheet, 1, 1)).toBeNull();
    expect(getCell(sheet, 1, 2)?.v).toBe(10);
    expect(getCell(sheet, 3, 3)?.f).toBe('SUM(A2:C2)');

    op!.undo();
    expect(getCell(sheet, 1, 1)?.v).toBe(10);
    expect(getCell(sheet, 3, 2)?.f).toBe('SUM(A2:B2)');
  });

  it('删除列后公式引用左移', () => {
    const sheet = makeSumSheet();
    sheet.cells.get(3)?.set(2, formula('SUM(A2:B2)', 30));
    deleteCols(sheet, 0, 1);
    expect(getCell(sheet, 1, 0)?.v).toBe(10);
    expect(getCell(sheet, 3, 1)?.f).toBe('SUM(A2:A2)');
  });

  it('合并区域随插入行扩展，位于插入点之上的合并保持不变', () => {
    const sheet = makeSumSheet();
    sheet.merges.set('A1', [2, 1]);
    sheet.merges.set('A2', [2, 2]);
    insertRows(sheet, 2, 1);
    expect(sheet.merges.get('A1')).toEqual([2, 1]);
    expect(sheet.merges.get('A2')).toEqual([2, 3]);
  });
});

describe('合并 / 拆分单元格', () => {
  it('合并只保留左上角值，其余单元格被移除，撤销可完整恢复', () => {
    const sheet = makeSumSheet();
    const op = mergeCellsRange(sheet, { top: 0, bottom: 1, left: 0, right: 1 });
    expect(op).not.toBeNull();
    expect(sheet.merges.get('A1')).toEqual([2, 2]);
    expect(getCell(sheet, 0, 0)?.v).toBe('名称');
    expect(getCell(sheet, 0, 1)).toBeNull();
    expect(getCell(sheet, 1, 0)).toBeNull();
    expect(getCell(sheet, 1, 1)).toBeNull();
    expect(sheet.mergesChanged).toBe(true);

    op!.undo();
    expect(sheet.merges.size).toBe(0);
    expect(getCell(sheet, 1, 0)?.v).toBe('鸡蛋');
    expect(getCell(sheet, 1, 1)?.v).toBe(10);
    expect(sheet.mergesChanged).toBe(false);

    op!.redo();
    expect(sheet.merges.get('A1')).toEqual([2, 2]);
    expect(getCell(sheet, 1, 0)).toBeNull();
  });

  it('拆分选区内所有相交的合并区域，拆分后保留锚点值', () => {
    const sheet = makeSumSheet();
    sheet.merges.set('A1', [2, 1]);
    sheet.merges.set('B2', [1, 2]);
    const hits = mergesInRange(sheet, { top: 0, bottom: 3, left: 0, right: 3 });
    expect(hits.map((h) => h.address).sort()).toEqual(['A1', 'B2']);

    const op = unmergeCellsRange(sheet, { top: 0, bottom: 0, left: 0, right: 0 });
    expect(sheet.merges.has('A1')).toBe(false);
    expect(sheet.merges.get('B2')).toEqual([1, 2]);
    expect(getCell(sheet, 0, 0)?.v).toBe('名称');

    op!.undo();
    expect(sheet.merges.get('A1')).toEqual([2, 1]);
  });

  it('没有合并区域时拆分返回 null', () => {
    const sheet = makeSumSheet();
    expect(unmergeCellsRange(sheet, { top: 0, bottom: 1, left: 0, right: 1 })).toBeNull();
  });
});