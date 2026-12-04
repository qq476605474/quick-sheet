import { describe, expect, it } from 'vitest';
import { adjacentFillEndRow } from '../src/lib/model/autofill';

/** 用一组行号模拟相邻列的数据 */
function column(rows: number[]): (viewRow: number, col: number) => boolean {
  const set = new Set(rows);
  return (viewRow: number, _col: number) => set.has(viewRow);
}

describe('adjacentFillEndRow', () => {
  it('停在相邻列连续数据的末尾', () => {
    const hasContent = column([1, 2, 3]);
    expect(adjacentFillEndRow(hasContent, [2], 1, 52)).toBe(3);
  });

  it('遇到空行即停止，不越过空行继续延伸', () => {
    const hasContent = column([1, 2, 5, 6]);
    expect(adjacentFillEndRow(hasContent, [2], 1, 52)).toBe(2);
  });

  it('相邻列在选区下方没有数据时不填充', () => {
    const hasContent = column([0]);
    expect(adjacentFillEndRow(hasContent, [2], 1, 52)).toBeNull();
  });

  it('左右两侧都有数据时取更长的连续区域', () => {
    const left = new Set([1, 2]);
    const right = new Set([1, 2, 3, 4]);
    const hasContent = (row: number, col: number): boolean =>
      col === 2 ? left.has(row) : right.has(row);
    expect(adjacentFillEndRow(hasContent, [2, 4], 1, 52)).toBe(4);
  });

  it('先检查的列提前结束不会截断另一列的终点', () => {
    const hasContent = (row: number, col: number): boolean =>
      col === 2 ? row <= 2 : row <= 5;
    expect(adjacentFillEndRow(hasContent, [2, 4], 1, 52)).toBe(5);
  });
});