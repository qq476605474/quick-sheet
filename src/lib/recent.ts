import { load, type Store } from '@tauri-apps/plugin-store';
import { isTauri } from './bridge';

const RECENT_KEY = 'recent';
const MAX_RECENT = 8;

let memoryRecent: string[] = [];
let storePromise: Promise<Store> | null = null;

async function getStore(): Promise<Store | null> {
  if (!isTauri()) return null;
  if (!storePromise) {
    storePromise = load('settings.json', { autoSave: false });
  }
  return storePromise;
}

export async function loadRecent(): Promise<string[]> {
  const store = await getStore();
  if (!store) return [...memoryRecent];
  try {
    const list = (await store.get<string[]>(RECENT_KEY)) ?? [];
    return Array.isArray(list) ? list.filter((p) => typeof p === 'string') : [];
  } catch {
    return [];
  }
}

export async function addRecent(path: string): Promise<string[]> {
  const list = await loadRecent();
  const next = [path, ...list.filter((p) => p !== path)].slice(0, MAX_RECENT);
  await saveRecent(next);
  return next;
}

export async function removeRecent(path: string): Promise<string[]> {
  const list = await loadRecent();
  const next = list.filter((p) => p !== path);
  await saveRecent(next);
  return next;
}

async function saveRecent(list: string[]): Promise<void> {
  memoryRecent = list;
  const store = await getStore();
  if (!store) return;
  try {
    await store.set(RECENT_KEY, list);
    await store.save();
  } catch {
    // 最近文件只是便利功能，写入失败不影响主流程
  }
}