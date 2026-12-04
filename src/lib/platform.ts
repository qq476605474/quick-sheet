/**
 * 平台相关的展示辅助。
 *
 * 快捷键提示不能写死 ⌘：macOS 使用 Command，Windows/Linux 使用 Ctrl。
 * 这里只用于界面文案，按键处理本身同时接受 metaKey / ctrlKey。
 */
const platformText =
  typeof navigator === 'undefined' ? '' : `${navigator.platform} ${navigator.userAgent}`;

export const isMac = /mac/i.test(platformText);

/** 界面上显示的修饰键：macOS 为 ⌘，其他平台为 Ctrl。 */
export const modKey = isMac ? '⌘' : 'Ctrl';