/**
 * 仅开发环境使用的 Tauri IPC 模拟层。
 * 通过 http://localhost:1420/?mockTauri=1&file=basic.xlsx 在普通浏览器里
 * 走通「打开 → 解析 → 渲染」流程，便于 UI 调试和截图验收。
 */
import JSZip from 'jszip';

const params = new URLSearchParams(window.location.search);
const initialFile = params.get('file') || 'basic.xlsx';
const fixturePath = `/fixtures/${initialFile}`;
/** 开发验收用：?mockUpdate=1.1.1 模拟远端有新版本 */
const mockUpdate = params.get('mockUpdate');
let updateRid = 100;

let callbackId = 1;
const callbacks = new Map<number, (...args: unknown[]) => void>();
const memoryStore = new Map<string, unknown>();
const saves = new Map<string, Uint8Array>();
const backups = new Map<string, Array<{ id: string; originalPath: string; fileName: string; createdAt: number; size: number; bytes: Uint8Array }>>();
(window as unknown as { __qsMockSaves: Map<string, Uint8Array> }).__qsMockSaves = saves;
(window as unknown as { __qsMockBackups: typeof backups }).__qsMockBackups = backups;

async function fetchBytes(path: string): Promise<Uint8Array> {
  const saved = saves.get(path);
  if (saved) return saved.slice();
  const res = await fetch(path);
  if (!res.ok) throw new Error(`读取文件失败：HTTP ${res.status}`);
  return new Uint8Array(await res.arrayBuffer());
}

function decodeText(bytes: Uint8Array): { text: string; encoding: string } {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return { text: new TextDecoder('utf-8').decode(bytes.subarray(3)), encoding: 'utf-8-bom' };
  }
  if (bytes[0] === 0xff && bytes[1] === 0xfe) {
    return { text: new TextDecoder('utf-16le').decode(bytes.subarray(2)), encoding: 'utf-16le' };
  }
  if (bytes[0] === 0xfe && bytes[1] === 0xff) {
    return { text: new TextDecoder('utf-16be').decode(bytes.subarray(2)), encoding: 'utf-16be' };
  }
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), encoding: 'utf-8' };
  } catch {
    return { text: new TextDecoder('gb18030').decode(bytes), encoding: 'gb18030' };
  }
}

function toBase64(bytes: Uint8Array): string {
  let binary = '';
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary);
}

function fromBase64(text: string): Uint8Array {
  const binary = atob(text);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) out[i] = binary.charCodeAt(i);
  return out;
}

function joinBytes(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length);
  out.set(a, 0);
  out.set(b, a.length);
  return out;
}

async function sha512(data: Uint8Array): Promise<Uint8Array> {
  const source = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength) as ArrayBuffer;
  return new Uint8Array(await crypto.subtle.digest('SHA-512', source));
}

async function hashPassword(password: string): Promise<Record<string, unknown>> {
  const salt = crypto.getRandomValues(new Uint8Array(16));
  const encoder = new TextEncoder();
  let hash = await sha512(joinBytes(salt, encoder.encode(password)));
  const spinCount = 100000;
  const counter = new Uint8Array(4);
  const view = new DataView(counter.buffer);
  for (let i = 0; i < spinCount; i += 1) {
    view.setUint32(0, i, true);
    hash = await sha512(joinBytes(hash, counter));
  }
  return {
    algorithmName: 'SHA-512',
    saltValue: toBase64(salt),
    spinCount,
    hashValue: toBase64(hash),
  };
}

async function verifyPassword(raw: Record<string, unknown>, password: string): Promise<boolean> {
  if (!raw.hashValue) return true;
  const salt = fromBase64(String(raw.saltValue ?? ''));
  let hash = await sha512(joinBytes(salt, new TextEncoder().encode(password)));
  const spinCount = Number(raw.spinCount ?? 100000);
  const counter = new Uint8Array(4);
  const view = new DataView(counter.buffer);
  for (let i = 0; i < spinCount; i += 1) {
    view.setUint32(0, i, true);
    hash = await sha512(joinBytes(hash, counter));
  }
  return toBase64(hash) === String(raw.hashValue);
}

async function inspect(path: string): Promise<{ size: number; lossyFeatures: string[] }> {
  const bytes = await fetchBytes(path);
  const zip = await JSZip.loadAsync(bytes);
  const flags = new Set<string>();
  zip.forEach((name) => {
    if (name.startsWith('xl/charts/')) flags.add('图表');
    else if (name.startsWith('xl/pivotTables/') || name.startsWith('xl/pivotCache/')) flags.add('透视表');
    else if (name.startsWith('xl/media/')) flags.add('图片');
    else if (name.startsWith('xl/drawings/')) flags.add('图形对象');
    else if (name.startsWith('xl/vbaProject.bin') || name.startsWith('xl/vba/')) flags.add('宏（VBA）');
    else if (name.startsWith('xl/slicers/')) flags.add('切片器');
    else if (name.startsWith('xl/timelines/')) flags.add('时间线');
    else if (name.startsWith('xl/externalLinks/')) flags.add('外部链接');
    else if (name.startsWith('xl/tables/')) flags.add('表格对象');
    else if (name.startsWith('xl/threadedComments/')) flags.add('新式批注');
  });
  return { size: bytes.byteLength, lossyFeatures: [...flags] };
}

function headerPath(options: unknown): string {
  const headers = (options as { headers?: Record<string, string> } | undefined)?.headers;
  return headers?.path ? decodeURIComponent(headers.path) : '';
}

function saveBody(raw: unknown): Uint8Array {
  let body: Uint8Array | null = null;
  if (raw instanceof Uint8Array) body = raw;
  else if (raw instanceof ArrayBuffer) body = new Uint8Array(raw);
  else if (Array.isArray(raw)) body = new Uint8Array(raw);
  if (!body) throw new Error('mock 保存缺少字节数据');
  return body.slice();
}

const invoke = async (cmd: string, args?: unknown, options?: unknown): Promise<unknown> => {
  switch (cmd) {
    case 'read_file':
      return (await fetchBytes((args as { path: string }).path)).buffer;
    case 'read_text_file':
      return decodeText(await fetchBytes((args as { path: string }).path));
    case 'inspect_xlsx':
      return inspect((args as { path: string }).path);
    case 'save_file': {
      const path = headerPath(options);
      const headers = (options as { headers?: Record<string, string> } | undefined)?.headers;
      const bytes = saveBody(args);
      const previous = saves.get(path);
      let entry = null;
      if (headers?.backup !== '0' && previous) {
        entry = {
          id: `${Date.now()}-${path.split(/[\\/]/).pop()}`,
          originalPath: path,
          fileName: path.split(/[\\/]/).pop() || 'file',
          createdAt: Date.now(),
          size: previous.byteLength,
          bytes: previous,
        };
        const list = backups.get(path) ?? [];
        list.unshift(entry);
        backups.set(path, list.slice(0, 10));
      }
      saves.set(path, bytes);
      return { path, bytesWritten: bytes.byteLength, backup: entry ? (({ bytes: _bytes, ...meta }) => meta)(entry) : null };
    }
    case 'list_backups': {
      const path = (args as { path: string }).path;
      return (backups.get(path) ?? []).map(({ bytes: _bytes, ...meta }) => meta);
    }
    case 'restore_backup': {
      const id = (args as { id: string }).id;
      for (const [path, list] of backups) {
        const entry = list.find((b) => b.id === id);
        if (entry) {
          saves.set(path, entry.bytes);
          return { path, bytesWritten: entry.bytes.byteLength, backup: null };
        }
      }
      throw new Error('备份不存在');
    }
    case 'rename_file': {
      const from = (args as { from: string }).from;
      const to = (args as { to: string }).to;
      if (saves.has(to)) throw new Error('目标文件已存在');
      saves.set(to, await fetchBytes(from));
      saves.delete(from);
      return null;
    }
    case 'hash_sheet_password':
      return hashPassword((args as { password: string }).password);
    case 'verify_sheet_password':
      return verifyPassword(
        (args as { raw: Record<string, unknown> }).raw,
        (args as { password: string }).password,
      );
    case 'take_pending_opens':
      return [];
    case 'app_version':
      return __APP_VERSION__;
    case 'plugin:updater|check':
      if (!mockUpdate) return null;
      updateRid += 1;
      return {
        rid: updateRid,
        currentVersion: __APP_VERSION__,
        version: mockUpdate,
        date: new Date().toISOString(),
        body: '· 新增版本号显示与自动检查更新\n· 支持立即更新、忽略当前版本、稍后更新\n· 修复若干问题',
        rawJson: {},
      };
    case 'plugin:updater|download_and_install': {
      const channel = (args as { onEvent?: { onmessage?: (message: unknown) => void } })
        .onEvent;
      const total = 5 * 1024 * 1024;
      channel?.onmessage?.({ event: 'Started', data: { contentLength: total } });
      for (let i = 1; i <= 10; i += 1) {
        await new Promise((resolve) => setTimeout(resolve, 100));
        channel?.onmessage?.({ event: 'Progress', data: { chunkLength: total / 10 } });
      }
      channel?.onmessage?.({ event: 'Finished' });
      return null;
    }
    case 'plugin:process|restart':
    case 'plugin:process|exit':
    case 'plugin:resources|close':
      return null;
    case 'plugin:dialog|open':
      return fixturePath;
    case 'plugin:dialog|save': {
      const saveOptions = (args as { options?: { defaultPath?: string } }).options;
      return saveOptions?.defaultPath || `/fixtures/saved-${initialFile}`;
    }
    case 'plugin:dialog|message':
      return true;
    case 'plugin:store|load':
    case 'plugin:store|get_store':
      return 1;
    case 'plugin:store|get':
      return [memoryStore.get((args as { key: string }).key) ?? null, false];
    case 'plugin:store|set':
      memoryStore.set((args as { key: string }).key, (args as { value: unknown }).value);
      return null;
    case 'plugin:store|save':
      return null;
    case 'plugin:event|listen':
    case 'plugin:event|unlisten':
      return 1;
    case 'plugin:window|set_title':
    case 'plugin:window|destroy':
    case 'plugin:window|show':
    case 'plugin:window|set_focus':
      return null;
    default:
      return null;
  }
};

(window as unknown as { __TAURI_INTERNALS__: unknown }).__TAURI_INTERNALS__ = {
  metadata: {
    currentWindow: { label: 'main' },
    currentWebview: { label: 'main', windowLabel: 'main' },
  },
  invoke,
  transformCallback(callback: (...args: unknown[]) => void) {
    const id = callbackId++;
    callbacks.set(id, callback);
    return id;
  },
  unregisterCallback(id: number) {
    callbacks.delete(id);
  },
};

console.info('[QuickSheet] Tauri IPC mock enabled, fixture:', fixturePath);