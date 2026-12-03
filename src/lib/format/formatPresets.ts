export const NUMBER_FORMAT_PRESETS = {
  general: 'General',
  number: '#,##0.00',
  // SSF 不接受裸 ¥，必须加引号或用 [$¥-804] 区域货币语法
  currency: '[$¥-804]#,##0.00',
  percent: '0.00%',
  date: 'yyyy-mm-dd',
  text: '@',
} as const;

export function formatDisplayName(code: string | undefined): string {
  if (!code || code === 'General') return '常规';
  if (code === '@') return '文本';
  if (code === NUMBER_FORMAT_PRESETS.number) return '数值';
  if (code === NUMBER_FORMAT_PRESETS.currency || code.includes('¥')) return '货币';
  if (code.includes('%')) return '百分比';
  if (/[ymdhs]/i.test(code) && /[ymd]/i.test(code)) return '日期';
  return code;
}

/**
 * 增加/减少数字格式的小数位。
 * 只处理常见的数字/百分比/货币格式；无法识别时回退到 #,##0.00。
 */
export function adjustDecimals(code: string | undefined, delta: number): string {
  let base = code && code !== 'General' ? code : NUMBER_FORMAT_PRESETS.number;
  // 去掉正数/负数/零格式中的后两段，只调整第一段
  const sections = base.split(';');
  let first = sections[0];
  const percent = first.includes('%');
  const match = /\.([0#]+)/.exec(first);
  if (match) {
    const count = Math.max(0, Math.min(10, match[1].length + delta));
    first = first.replace(/\.([0#]+)/, count > 0 ? `.${'0'.repeat(count)}` : '');
  } else if (delta > 0) {
    first = first.replace(/(%?)$/, `.${'0'.repeat(delta)}$1`);
  }
  sections[0] = first;
  base = sections.join(';');
  if (!/[0#?]/.test(first)) base = delta > 0 ? '0.00' : '0';
  if (percent && !base.includes('%')) base += '%';
  return base;
}