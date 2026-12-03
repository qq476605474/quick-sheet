import { describe, expect, it } from 'vitest';
import {
  buildView,
  computeViewRows,
  detectHeaderRows,
  modelRowAt,
} from '../src/lib/model/view';
import { createSheet, setCellRaw } from '../src/lib/model/workbook';
import type { CellModel, SheetModel } from '../src/lib/types';

function text(v: string): CellModel {
  return { v, t: 's', w: v };
}

function num(v: number): CellModel {
  return { v, t: 'n', w: String(v) };
}

/** 构造一张表：rows[行号][列号] 为原始值 */
function makeSheet(rows: Array<Array<string | number | null>>, merges: Array<[string, [number, number]]> = []): SheetModel {
  const sheet = createSheet('测试');
  rows.forEach((row, r) => {
    row.forEach((value, c) => {
      if (value == null) return;
      setCellRaw(sheet, r, c, typeof value === 'number' ? num(value) : text(value));
    });
  });
  for (const [addr, span] of merges) sheet.merges.set(addr, span);
  return sheet;
}

const plainTable = () =>
  makeSheet([
    ['月份', '销售额', '备注'],
    ['一月', 120, ''],
    ['二月', 300, '增长'],
    ['三月', 80, '下降'],
    ['四月', 200, ''],
  ]);

const reportTable = () =>
  makeSheet(
    [
      ['2026 年销售月报', null, null],
      ['月份', '销售额', '备注'],
      ['一月', 120, ''],
      ['二月', 300, '增长'],
      ['三月', 80, '下降'],
      ['四月', 200, ''],
    ],
    [['A1', [3, 1]]],
  );

describe('detectHeaderRows', () => {
  it('普通数据表识别为 1 行表头', () => {
    expect(detectHeaderRows(plainTable())).toBe(1);
  });

  it('合并报表标题 + 表头识别为 2 行', () => {
    expect(detectHeaderRows(reportTable())).toBe(2);
  });

  it('全数字表不识别表头', () => {
    const sheet = makeSheet([
      [1, 2, 3],
      [4, 5, 6],
    ]);
    expect(detectHeaderRows(sheet)).toBe(0);
  });

  it('只有一行数据时返回 0', () => {
    const sheet = makeSheet([['月份', '销售额']]);
    expect(detectHeaderRows(sheet)).toBe(0);
  });
});

describe('computeViewRows', () => {
  it('无排序筛选时返回 null', () => {
    const sheet = plainTable();
    expect(computeViewRows(sheet)).toBeNull();
  });

  it('标题行固定在顶部，排序只作用于数据行', () => {
    const sheet = reportTable();
    sheet.view.headerRows = 2;
    sheet.view.sort = { col: 1, dir: 'desc' };
    expect(computeViewRows(sheet)).toEqual([0, 1, 3, 5, 2, 4]);
  });

  it('升序排序且空值排在最后', () => {
    const sheet = plainTable();
    // 追加一行销售额为空的数据
    setCellRaw(sheet, 5, 0, text('五月'));
    sheet.view.headerRows = 1;
    sheet.view.sort = { col: 1, dir: 'asc' };
    expect(computeViewRows(sheet)).toEqual([0, 3, 1, 4, 2, 5]);
  });

  it('筛选后标题行保留，只过滤数据行', () => {
    const sheet = reportTable();
    sheet.view.headerRows = 2;
    sheet.view.filters = [{ col: 1, op: 'gt', value: '100' }];
    expect(computeViewRows(sheet)).toEqual([0, 1, 2, 3, 5]);
  });

  it('筛选无匹配时只剩标题行', () => {
    const sheet = plainTable();
    sheet.view.headerRows = 1;
    sheet.view.filters = [{ col: 0, op: 'eq', value: '不存在' }];
    expect(computeViewRows(sheet)).toEqual([0]);
  });
});

describe('buildView', () => {
  it('空表也给一行空白，避免网格无内容', () => {
    const sheet = createSheet('空表');
    const view = buildView(sheet);
    expect(view.rows).toBe(1);
    expect(view.cols).toBe(1);
    expect(view.data).toEqual([['']]);
  });

  it('排序后 data 按视图顺序输出，viewRows 可用于映射', () => {
    const sheet = plainTable();
    sheet.view.headerRows = 1;
    sheet.view.sort = { col: 1, dir: 'desc' };
    sheet.view.viewRows = computeViewRows(sheet);
    const view = buildView(sheet);
    expect(view.data.map((row) => row[0])).toEqual(['月份', '二月', '四月', '一月', '三月']);
    expect(modelRowAt(sheet, 1)).toBe(2);
    expect(modelRowAt(sheet, 4)).toBe(3);
  });

  it('无匹配行时 emptyResult 为 true，仍渲染标题行', () => {
    const sheet = reportTable();
    sheet.view.headerRows = 2;
    sheet.view.filters = [{ col: 0, op: 'eq', value: '不存在' }];
    sheet.view.viewRows = computeViewRows(sheet);
    const view = buildView(sheet);
    expect(view.emptyResult).toBe(true);
    expect(view.data.length).toBe(2);
    expect(view.data[0][0]).toBe('2026 年销售月报');
  });

  it('有匹配行时 emptyResult 为 false', () => {
    const sheet = reportTable();
    sheet.view.headerRows = 2;
    sheet.view.filters = [{ col: 1, op: 'gte', value: '100' }];
    sheet.view.viewRows = computeViewRows(sheet);
    expect(buildView(sheet).emptyResult).toBe(false);
  });
});