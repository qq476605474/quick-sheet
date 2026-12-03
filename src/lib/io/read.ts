import type { FileFormat, WorkbookModel } from '../types';
import { extensionOf, fileNameOf } from '../utils';
import { inspectXlsx, readFileBytes, readTextFile } from '../bridge';
import { parseWorkbook } from '../workers/client';

export interface LoadedWorkbook {
  workbook: WorkbookModel;
  sourceBytes: Uint8Array | null;
}

export function formatOfPath(path: string): FileFormat | null {
  const ext = extensionOf(path);
  if (ext === 'xlsx' || ext === 'xls' || ext === 'csv' || ext === 'tsv') return ext;
  return null;
}

export async function loadWorkbookFromPath(path: string): Promise<LoadedWorkbook> {
  const format = formatOfPath(path);
  if (!format) throw new Error('不支持的文件类型（仅支持 xlsx / xls / csv / tsv）');

  if (format === 'csv' || format === 'tsv') {
    const textFile = await readTextFile(path);
    const workbook = await parseWorkbook({
      kind: 'text',
      format,
      filePath: path,
      fileName: fileNameOf(path),
      text: textFile.text,
      encoding: textFile.encoding,
    });
    return { workbook, sourceBytes: null };
  }

  const buffer = await readFileBytes(path);
  const sourceBytes = new Uint8Array(buffer.slice(0));
  const parsePromise = parseWorkbook({
    kind: 'binary',
    format,
    filePath: path,
    fileName: fileNameOf(path),
    bytes: buffer,
  });

  const inspectPromise = format === 'xlsx'
    ? inspectXlsx(path).catch(() => null)
    : Promise.resolve(null);

  const [workbook, inspect] = await Promise.all([parsePromise, inspectPromise]);
  if (inspect) {
    workbook.lossyFeatures = inspect.lossyFeatures;
    workbook.fileSize = inspect.size;
  } else {
    workbook.fileSize = sourceBytes.byteLength;
  }
  return { workbook, sourceBytes };
}