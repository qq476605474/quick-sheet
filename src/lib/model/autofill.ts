/**
 * Excel 式双击填充柄的终点计算：
 * 从选区下方开始，沿相邻列逐行向下延伸，直到遇到空行为止；多列相邻时取最长的连续区域。
 */
export function adjacentFillEndRow(
  hasContent: (viewRow: number, col: number) => boolean,
  neighborCols: number[],
  fromViewRow: number,
  lastViewRow: number,
): number | null {
  let end = -1;
  for (const col of neighborCols) {
    for (let row = fromViewRow; row <= lastViewRow; row += 1) {
      if (!hasContent(row, col)) break;
      if (row > end) end = row;
    }
  }
  return end >= fromViewRow ? end : null;
}