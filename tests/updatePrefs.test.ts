import { describe, expect, it } from 'vitest';
import {
  IGNORED_UPDATE_KEY,
  clearIgnoredVersion,
  loadIgnoredVersion,
  saveIgnoredVersion,
  shouldAutoPrompt,
} from '../src/lib/updatePrefs';

function fakeStorage(initial: Record<string, string> = {}) {
  const data = new Map(Object.entries(initial));
  return {
    getItem: (key: string) => data.get(key) ?? null,
    setItem: (key: string, value: string) => {
      data.set(key, value);
    },
    removeItem: (key: string) => {
      data.delete(key);
    },
  };
}

describe('更新提醒偏好', () => {
  it('记住忽略的版本号，重启后仍能读回', () => {
    const storage = fakeStorage();
    saveIgnoredVersion('1.1.0', storage);
    expect(storage.getItem(IGNORED_UPDATE_KEY)).toBe('1.1.0');
    expect(loadIgnoredVersion(storage)).toBe('1.1.0');
  });

  it('没有记录或记录为空时视为未忽略', () => {
    expect(loadIgnoredVersion(fakeStorage())).toBeNull();
    expect(loadIgnoredVersion(fakeStorage({ [IGNORED_UPDATE_KEY]: '   ' }))).toBeNull();
  });

  it('同一版本不再自动弹窗，新版本仍会提醒', () => {
    expect(shouldAutoPrompt('1.1.0', '1.1.0')).toBe(false);
    expect(shouldAutoPrompt('1.2.0', '1.1.0')).toBe(true);
    expect(shouldAutoPrompt('1.1.0', null)).toBe(true);
  });

  it('可以清除忽略记录，恢复自动提醒', () => {
    const storage = fakeStorage({ [IGNORED_UPDATE_KEY]: '1.1.0' });
    clearIgnoredVersion(storage);
    expect(loadIgnoredVersion(storage)).toBeNull();
  });

  it('存储不可用时不抛错', () => {
    expect(() => saveIgnoredVersion('1.1.0', null)).not.toThrow();
    expect(loadIgnoredVersion(null)).toBeNull();
    expect(() => clearIgnoredVersion(null)).not.toThrow();
  });
});