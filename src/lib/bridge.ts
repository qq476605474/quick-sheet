import { invoke } from '@tauri-apps/api/core';
import { openUrl } from '@tauri-apps/plugin-opener';
import { open as openDialog, save as saveDialog } from '@tauri-apps/plugin-dialog';
import type {
  BackupEntry,
  FileFormat,
  InspectResult,
  SaveResult,
  TextFilePayload,
} from './types';

export function isTauri(): boolean {
  return typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;
}

/** 在系统默认浏览器中打开外部链接（浏览器 mock 下退化为新标签页）。 */
export async function openExternal(url: string): Promise<void> {
  if (!isTauri()) {
    window.open(url, '_blank', 'noopener,noreferrer');
    return;
  }
  await openUrl(url);
}

function asArrayBuffer(data: unknown): ArrayBuffer {
  if (data instanceof ArrayBuffer) return data;
  if (ArrayBuffer.isView(data)) {
    return data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer;
  }
  if (Array.isArray(data)) return new Uint8Array(data).buffer;
  throw new Error('读取文件失败：返回数据格式异常');
}

export async function readFileBytes(path: string): Promise<ArrayBuffer> {
  const data = await invoke<ArrayBuffer>('read_file', { path });
  return asArrayBuffer(data);
}

export async function readTextFile(path: string): Promise<TextFilePayload> {
  return invoke<TextFilePayload>('read_text_file', { path });
}

export async function inspectXlsx(path: string): Promise<InspectResult> {
  return invoke<InspectResult>('inspect_xlsx', { path });
}

export async function saveFileBytes(
  path: string,
  bytes: Uint8Array,
  encoding: string,
  backup: boolean,
): Promise<SaveResult> {
  return invoke<SaveResult>('save_file', bytes, {
    headers: {
      path: encodeURIComponent(path),
      encoding: encoding || 'binary',
      backup: backup ? '1' : '0',
    },
  });
}

export async function listBackups(path: string): Promise<BackupEntry[]> {
  return invoke<BackupEntry[]>('list_backups', { path });
}

export async function restoreBackup(id: string): Promise<SaveResult> {
  return invoke<SaveResult>('restore_backup', { id });
}

export async function renameFile(from: string, to: string): Promise<void> {
  await invoke('rename_file', { from, to });
}

export async function hashSheetPassword(
  password: string,
): Promise<Record<string, unknown>> {
  return invoke<Record<string, unknown>>('hash_sheet_password', { password });
}

export async function verifySheetPassword(
  raw: Record<string, unknown>,
  password: string,
): Promise<boolean> {
  return invoke<boolean>('verify_sheet_password', { raw, password });
}

export async function takePendingOpens(): Promise<string[]> {
  return invoke<string[]>('take_pending_opens');
}

export async function appVersion(): Promise<string> {
  return invoke<string>('app_version');
}

const TABLE_FILTERS = [{ name: '表格文件', extensions: ['xlsx', 'xls', 'csv', 'tsv'] }];

const SAVE_AS_FILTERS = [
  { name: 'Excel 工作簿 (*.xlsx)', extensions: ['xlsx'] },
  { name: 'Excel 97-2003 (*.xls)', extensions: ['xls'] },
  { name: 'CSV 文件 (*.csv)', extensions: ['csv'] },
  { name: 'TSV 文件 (*.tsv)', extensions: ['tsv'] },
];

export async function pickOpenFile(): Promise<string | null> {
  const result = await openDialog({
    multiple: false,
    directory: false,
    title: '打开表格文件',
    filters: TABLE_FILTERS,
  });
  if (typeof result === 'string') return result;
  if (Array.isArray(result)) return result[0] ?? null;
  return null;
}

export function filtersForFormat(format: FileFormat): Array<{ name: string; extensions: string[] }> {
  switch (format) {
    case 'xlsx':
      return [{ name: 'Excel 工作簿', extensions: ['xlsx'] }];
    case 'xls':
      return [{ name: 'Excel 97-2003 工作簿', extensions: ['xls'] }];
    case 'csv':
      return [{ name: 'CSV 文件', extensions: ['csv'] }];
    case 'tsv':
      return [{ name: 'TSV 文件', extensions: ['tsv'] }];
    default:
      return TABLE_FILTERS;
  }
}

export async function pickSaveFile(
  defaultPath: string,
  format?: FileFormat,
): Promise<string | null> {
  // 把当前文档格式排到最前，系统保存面板才会默认选中对应类型，避免给 .xls 文件补上 .xlsx
  const filters = format
    ? [
        ...SAVE_AS_FILTERS.filter((f) => f.extensions[0] === format),
        ...SAVE_AS_FILTERS.filter((f) => f.extensions[0] !== format),
      ]
    : SAVE_AS_FILTERS;
  const result = await saveDialog({
    defaultPath,
    title: '另存为',
    // 始终提供全部可写格式，便于在另存为时直接转换格式
    filters,
  });
  return typeof result === 'string' ? result : null;
}