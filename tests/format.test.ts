import { describe, expect, it } from 'vitest';
import {
  applyNumberFormat,
  coerceInput,
  displayForCell,
  isValidNumberFormat,
} from '../src/lib/format';
import { createSheet, getCell, setCellRaw } from '../src/lib/model/workbook';
import type { CellModel } from '../src/lib/types';

function text(v: string, z?: string): CellModel {
  return { v, t: 's', w: v, z };
}

function num(v: number, z?: string): CellModel {
  return { v, t: 'n', w: String(v), z };
}

describe('文本格式', () => {
  it('z=@ 时输入的前导零和超长编号保持文本', () => {
    const before = text('旧值', '@');
    expect(coerceInput('00123', before, 'xlsx')).toMatchObject({
      v: '00123',
      t: 's',
      w: '00123',
      z: '@',
    });
    expect(coerceInput('12345678901234567890', before, 'xlsx')).toMatchObject({
      v: '12345678901234567890',
      t: 's',
      z: '@',
    });
  });

  it('文本格式设置为 @ 后可把现有数值按显示内容转为文本', () => {
    const after = applyNumberFormat(num(1234.5, '#,##0.00'), '@', { convertToText: true });
    expect(after).toMatchObject({ v: '1,234.50', t: 's', w: '1,234.50', z: '@' });
  });

  it('清空文本格式单元格时保留格式', () => {
    expect(coerceInput('', text('00123', '@'), 'xlsx')).toMatchObject({
      v: null,
      w: '',
      z: '@',
    });
  });
});

describe('数字格式', () => {
  it('只修改显示文本，不改变底层数值', () => {
    const before = num(1234.5);
    const after = applyNumberFormat(before, '#,##0.00');
    expect(after.v).toBe(1234.5);
    expect(after.t).toBe('n');
    expect(after.w).toBe('1,234.50');
    expect(after.z).toBe('#,##0.00');
  });

  it('百分比格式按 Excel 语义显示', () => {
    expect(applyNumberFormat(num(0.256), '0.0%').w).toBe('25.6%');
  });

  it('文本数字默认不转换，勾选后才转成数值', () => {
    const before = text('00123');
    expect(applyNumberFormat(before, '#,##0').v).toBe('00123');
    const converted = applyNumberFormat(before, '#,##0', { convertToNumber: true });
    expect(converted).toMatchObject({ v: 123, t: 'n', w: '123' });
  });

  it('文本日期可转换为序列值并按日期显示', () => {
    const after = applyNumberFormat(text('2024-01-31'), 'yyyy-mm-dd', {
      convertToNumber: true,
    });
    expect(after.t).toBe('n');
    expect(after.w).toBe('2024-01-31');
    expect(displayForCell(after)).toBe('2024-01-31');
  });

  it('常规格式清除原格式并恢复原始数字显示', () => {
    const after = applyNumberFormat(num(12.5, '0.00%'), 'General');
    expect(after.z).toBe('General');
    expect(after.w).toBe('12.5');
  });

  it('空白单元格也能预先设置格式', () => {
    const after = applyNumberFormat(null, '0.00');
    expect(after).toMatchObject({ v: null, t: 's', w: '', z: '0.00' });
    expect(coerceInput('12.3', after, 'xlsx')).toMatchObject({ v: 12.3, t: 'n' });
  });

  it('数字格式的单元格录入手动百分号会换算', () => {
    expect(coerceInput('25%', num(1, '0.00%'), 'xlsx')).toMatchObject({
      v: 0.25,
      t: 'n',
    });
  });

  it('校验自定义格式代码', () => {
    expect(isValidNumberFormat('#,##0.00')).toBe(true);
    expect(isValidNumberFormat('yyyy-mm-dd')).toBe(true);
    expect(isValidNumberFormat('')).toBe(false);
  });
});

describe('空白格式单元格', () => {
  it('只设置格式的空白单元格不会被模型删除', () => {
    const sheet = createSheet('Sheet1');
    setCellRaw(sheet, 0, 0, { v: null, t: 's', w: '', z: '@' });
    expect(getCell(sheet, 0, 0)?.z).toBe('@');
  });
});