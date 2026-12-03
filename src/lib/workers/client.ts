import type {
  ParseWorkerRequest,
  ParseWorkerResponse,
  SaveXlsxRequest,
  SaveXlsxResponse,
  WorkbookModel,
} from '../types';
import ParseWorker from './parse.worker?worker&inline';
import SaveWorker from './save.worker?worker&inline';

let parseWorker: Worker | null = null;
let saveWorker: Worker | null = null;
let seq = 0;

interface Pending<T> {
  resolve: (value: T) => void;
  reject: (err: Error) => void;
}

const parsePending = new Map<number, Pending<WorkbookModel>>();
const savePending = new Map<number, Pending<ArrayBuffer>>();

function ensureParseWorker(): Worker {
  if (parseWorker) return parseWorker;
  parseWorker = new ParseWorker();
  parseWorker.onmessage = (event: MessageEvent<ParseWorkerResponse>) => {
    const res = event.data;
    const pending = parsePending.get(res.id);
    if (!pending) return;
    parsePending.delete(res.id);
    if (res.ok && res.workbook) pending.resolve(res.workbook);
    else pending.reject(new Error(res.error || '解析文件失败'));
  };
  parseWorker.onerror = (event) => {
    for (const pending of parsePending.values()) pending.reject(new Error(event.message || '解析 Worker 出错'));
    parsePending.clear();
    parseWorker?.terminate();
    parseWorker = null;
  };
  return parseWorker;
}

function ensureSaveWorker(): Worker {
  if (saveWorker) return saveWorker;
  saveWorker = new SaveWorker();
  saveWorker.onmessage = (event: MessageEvent<SaveXlsxResponse>) => {
    const res = event.data;
    const pending = savePending.get(res.id);
    if (!pending) return;
    savePending.delete(res.id);
    if (res.ok && res.bytes) pending.resolve(res.bytes);
    else pending.reject(new Error(res.error || '生成 xlsx 失败'));
  };
  saveWorker.onerror = (event) => {
    for (const pending of savePending.values()) pending.reject(new Error(event.message || '保存 Worker 出错'));
    savePending.clear();
    saveWorker?.terminate();
    saveWorker = null;
  };
  return saveWorker;
}

export function parseWorkbook(request: ParseWorkerRequest): Promise<WorkbookModel> {
  const id = ++seq;
  const worker = ensureParseWorker();
  return new Promise<WorkbookModel>((resolve, reject) => {
    parsePending.set(id, { resolve, reject });
    // 不 transfer：主线程仍需保留 xlsx 原始字节用于后续保存
    worker.postMessage({ id, request });
  });
}

export function saveXlsxWorkbook(request: SaveXlsxRequest): Promise<ArrayBuffer> {
  const id = ++seq;
  const worker = ensureSaveWorker();
  return new Promise<ArrayBuffer>((resolve, reject) => {
    savePending.set(id, { resolve, reject });
    worker.postMessage({ id, request });
  });
}