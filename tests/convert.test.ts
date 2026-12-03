import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { serializeDelimited } from '../src/lib/io/save';
import { exportActiveSheetAsXls } from '../src/lib/io/exportXls';
import { createSheet, setCellRaw } from '../src/lib/model/workbook';
import type { WorkbookModel } from '../src/lib/types';

function makeWorkbook(overrides: Partial<WorkbookModel> = {}): WorkbookModel {
  const sheet = createSheet('数据');
  setCellRaw(sheet, 0, 0, { v: '名称', t: 's', w: '名称' });
  setCellRaw(sheet, 0, 1, { v: '数量', t: 's', w: '数量' });
  setCellRaw(sheet, 1, 0, { v: '含,逗号', t: 's', w: '含,逗号' });
  setCellRaw(sheet, 1, 1, { v: 12, t: 'n', w: '12' });
  setCellRaw(sheet, 2, 0, { v: '含\t制表符', t: 's', w: '含\t制表符' });
  setCellRaw(sheet, 2, 1, { f: 'SUM(B2:B2)', v: 12, t: 'n', w: '12' });
  return {
    filePath: '/data/示例.csv',
    fileName: '示例.csv',
    format: 'csv',
    sheets: [sheet],
    activeSheetId: sheet.id,
    lossyFeatures: [],
    removedSheets: [],
    delimiter: ',',
    ...overrides,
  };
}

describe('serializeDelimited 目标格式转换', () => {
  it('CSV 文档另存为 TSV 时改用制表符', () => {
    const wb = makeWorkbook();
    expect(serializeDelimited(wb, 'tsv')).toBe(
      '名称\t数量\n含,逗号\t12\n"含\t制表符"\t12',
    );
  });

  it('TSV 文档另存为 CSV 时改用逗号', () => {
    const wb = makeWorkbook({ format: 'tsv', delimiter: '\t', fileName: '示例.tsv' });
    expect(serializeDelimited(wb, 'csv')).toBe(
      '名称,数量\n"含,逗号",12\n含\t制表符,12',
    );
  });

  it('不指定目标格式时保持原分隔符', () => {
    const wb = makeWorkbook({ format: 'tsv', delimiter: '\t' });
    expect(serializeDelimited(wb)).toContain('\t');
  });
});

describe('exportActiveSheetAsXls', () => {
  it('生成 BIFF8 文件头，保留值、合并与列宽（公式落为计算结果）', () => {
    const wb = makeWorkbook();
    const sheet = wb.sheets[0];
    sheet.merges.set('A4', [1, 2]);
    sheet.colWidths.set(1, 140);
    const bytes = exportActiveSheetAsXls(sheet, '数据');
    expect([...bytes.slice(0, 4)]).toEqual([0xd0, 0xcf, 0x11, 0xe0]);

    const parsed = XLSX.read(bytes, { type: 'array', cellStyles: true });
    const ws = parsed.Sheets[parsed.SheetNames[0]];
    expect(ws.A1?.v).toBe('名称');
    expect(ws.B3?.v).toBe(12);
    expect(ws.B3?.f).toBeUndefined();
    expect(ws['!merges']?.length).toBe(1);
    expect(ws['!merges']?.[0]?.s).toEqual({ r: 3, c: 0 });
    expect(ws['!merges']?.[0]?.e).toEqual({ r: 3, c: 1 });
    expect(ws['!cols']?.[1]?.wch).toBe(20);
  });
});