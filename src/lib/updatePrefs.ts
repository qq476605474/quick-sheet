/**
 * 更新提醒的本地偏好。
 *
 * 只记「忽略的版本号」：用户选择忽略 v1.1.0 后，只要远端最新版仍是 1.1.0
 * 就不再自动弹窗；发布 v1.1.1 后会重新提醒。稍后更新不写入任何东西，
 * 下次启动照常检查。
 */
export const IGNORED_UPDATE_KEY = 'qs.ignoredUpdateVersion';

type StorageLike = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;

function defaultStorage(): StorageLike | null {
  try {
    return typeof localStorage === 'undefined' ? null : localStorage;
  } catch {
    // 某些隐私模式下访问 localStorage 会直接抛错
    return null;
  }
}

export function loadIgnoredVersion(storage: StorageLike | null = defaultStorage()): string | null {
  try {
    const value = storage?.getItem(IGNORED_UPDATE_KEY)?.trim();
    return value || null;
  } catch {
    return null;
  }
}

export function saveIgnoredVersion(
  version: string,
  storage: StorageLike | null = defaultStorage(),
): void {
  try {
    storage?.setItem(IGNORED_UPDATE_KEY, version);
  } catch {
    // 存不下只影响下次提醒，不影响更新本身
  }
}

export function clearIgnoredVersion(storage: StorageLike | null = defaultStorage()): void {
  try {
    storage?.removeItem(IGNORED_UPDATE_KEY);
  } catch {
    // 同上
  }
}

/** 自动检查时是否应该弹窗：忽略的版本不打扰，手动检查不受此限制。 */
export function shouldAutoPrompt(version: string, ignoredVersion: string | null): boolean {
  return !!version && version !== ignoredVersion;
}