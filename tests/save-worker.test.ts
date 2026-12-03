import { beforeAll, describe, expect, it } from 'vitest';
import ExcelJS from 'exceljs';
import type { SaveSheetPayload, SaveXlsxRequest } from '../src/lib/types';

let saveWorkbook: (req: SaveXlsxRequest) => Promise<ArrayBuffer>;

beforeAll(async () => {
  (globalThis as any).self = globalThis;
  ({ saveWorkbook } = await import('../src/lib/workers/save.worker'));
});

const passwordRaw = {
  algorithmName: 'SHA-512',
  hashValue: 'abc=',
  saltValue: 'def=',
  spinCount: 100000,
};

function rebuildSheet(overrides: Partial<SaveSheetPayload> = {}): SaveSheetPayload {
  return {
    id: 's1',
    name: 'S',
    originalName: 'S',
    kind: 'rebuild',
    isNew: true,
    maxRow: 0,
    maxCol: 0,
    cells: [[0, 0, { v: 1, t: 'n' }]],
    state: 'hidden',
    protection: { sheet: true, raw: passwordRaw },
    ...overrides,
  };
}

async function sourceWithProtectedSheet(): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  ws.state = 'visible';
  (ws as any).sheetProtection = { sheet: true, ...passwordRaw };
  const buf = await wb.xlsx.writeBuffer();
  return buf as ArrayBuffer;
}

function patchRequest(source: ArrayBuffer, sheet: Partial<SaveSheetPayload>): SaveXlsxRequest {
  return {
    mode: 'xlsx',
    source,
    deletedSheetNames: [],
    patches: [],
    sheets: [
      {
        id: 's1',
        name: 'S',
        originalName: 'S',
        kind: 'patch',
        isNew: false,
        maxRow: 0,
        maxCol: 0,
        ...sheet,
      },
    ],
  };
}

async function load(buf: ArrayBuffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf as any);
  return wb;
}

describe('save worker sheet metadata', () => {
  it('rebuild 写入隐藏状态和密码保护，并补齐 sheet 标记', async () => {
    const buf = await saveWorkbook({
      mode: 'xlsx',
      source: null,
      deletedSheetNames: [],
      patches: [],
      sheets: [rebuildSheet()],
    });
    const wb = await load(buf);
    const ws = wb.worksheets[0] as any;
    expect(ws.state).toBe('hidden');
    expect(ws.sheetProtection).toMatchObject({ sheet: true, ...passwordRaw });
  });

  it('rebuild 的 protection.raw 缺少 sheet 标记时也视为保护', async () => {
    const buf = await saveWorkbook({
      mode: 'xlsx',
      source: null,
      deletedSheetNames: [],
      patches: [],
      sheets: [
        rebuildSheet({ protection: { sheet: true, raw: { ...passwordRaw } } }),
      ],
    });
    const wb = await load(buf);
    expect((wb.worksheets[0] as any).sheetProtection).toMatchObject({ sheet: true, ...passwordRaw });
  });

  it('patch 仅在 stateChanged/protectionChanged 时写回元数据', async () => {
    const source = await sourceWithProtectedSheet();
    const buf = await saveWorkbook(
      patchRequest(source, {
        state: 'hidden',
        stateChanged: true,
        protection: { sheet: true, raw: { ...passwordRaw, hashValue: 'xyz=' } },
        protectionChanged: true,
      }),
    );
    const wb = await load(buf);
    const ws = wb.worksheets[0] as any;
    expect(ws.state).toBe('hidden');
    expect(ws.sheetProtection).toMatchObject({ sheet: true, hashValue: 'xyz=' });
  });

  it('patch 未修改时不触碰原有保护与可见状态', async () => {
    const source = await sourceWithProtectedSheet();
    const buf = await saveWorkbook(patchRequest(source, {}));
    const wb = await load(buf);
    const ws = wb.worksheets[0] as any;
    expect(ws.state).toBe('visible');
    expect(ws.sheetProtection).toMatchObject({ sheet: true, ...passwordRaw });
  });

  it('patch 撤销保护时清除 sheetProtection', async () => {
    const source = await sourceWithProtectedSheet();
    const buf = await saveWorkbook(
      patchRequest(source, { protection: null, protectionChanged: true }),
    );
    const wb = await load(buf);
    expect((wb.worksheets[0] as any).sheetProtection).toBeFalsy();
  });
});