import type {
  BorderLine,
  BorderSide,
  CellBorders,
  CellStyle,
  StyleFacet,
} from '../types';
import { ALL_STYLE_FACETS } from '../types';

type AnyRecord = Record<string, unknown>;

function isRecord(v: unknown): v is AnyRecord {
  return typeof v === 'object' && v !== null;
}

function colorToHex(value: unknown): string | undefined {
  if (!value) return undefined;
  if (typeof value === 'string') {
    const s = value.trim();
    if (/^#[0-9a-f]{6}$/i.test(s)) return s.toLowerCase();
    if (/^[0-9a-f]{6}$/i.test(s)) return `#${s.toLowerCase()}`;
    if (/^[0-9a-f]{8}$/i.test(s)) return `#${s.slice(-6).toLowerCase()}`;
    if (/^#[0-9a-f]{8}$/i.test(s)) return `#${s.slice(-6).toLowerCase()}`;
    return undefined;
  }
  if (isRecord(value)) {
    return colorToHex(value.rgb ?? value.argb ?? value.value);
  }
  return undefined;
}

function normalizeLine(value: unknown): BorderLine | undefined {
  if (typeof value !== 'string') return undefined;
  const s = value.toLowerCase();
  if (!s || s === 'none') return undefined;
  if (s === 'medium') return 'medium';
  if (s === 'thick') return 'thick';
  if (s === 'double') return 'double';
  if (s === 'dashed' || s === 'mediumdashed' || s === 'dashdot' || s === 'mediumdashdot' ||
    s === 'longdash' || s === 'longdashdot') {
    return 'dashed';
  }
  if (s === 'dotted' || s === 'hair' || s === 'slantdashdot') return 'dotted';
  return 'thin';
}

function parseSide(raw: unknown): BorderSide | undefined {
  if (!isRecord(raw)) return undefined;
  const line = normalizeLine(raw.style);
  if (!line) return undefined;
  const color = colorToHex(raw.color);
  return color ? { style: line, color } : { style: line };
}

/** 兼容旧的四边 boolean 模型：true 视为四边细线 */
export function normalizeBorders(raw: unknown): CellBorders | undefined {
  if (raw === true) {
    return {
      top: { style: 'thin' },
      right: { style: 'thin' },
      bottom: { style: 'thin' },
      left: { style: 'thin' },
    };
  }
  if (!isRecord(raw)) return undefined;
  const out: CellBorders = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const parsed = parseSide(raw[side]);
    if (parsed) out[side] = parsed;
  }
  return Object.keys(out).length ? out : undefined;
}

/**
 * SheetJS 0.20 的 `cell.s` 形状在不同版本/格式下略有差异：
 * 既可能是 { font, fill, alignment, border }，也可能是扁平字段。
 */
export function normalizeStyle(raw: unknown): CellStyle | undefined {
  if (!isRecord(raw)) return undefined;
  const font = isRecord(raw.font) ? raw.font : raw;
  const fill = isRecord(raw.fill) ? raw.fill : raw;
  const alignment = isRecord(raw.alignment) ? raw.alignment : {};
  const border = raw.border;

  const style: CellStyle = {};
  const bold = font.bold ?? raw.bold;
  const italic = font.italic ?? raw.italic;
  const underline = font.underline ?? raw.underline;
  const strike = font.strike ?? raw.strike;
  const fontSize = font.size ?? font.fontSize ?? raw.fontSize;
  const fontName = font.name ?? font.fontName ?? raw.fontName;
  const color = colorToHex(font.color ?? font.fontColor ?? raw.fontColor);
  const patternType = fill.patternType ?? raw.patternType;
  let fillColor = colorToHex(fill.fgColor ?? fill.bgColor ?? raw.fgColor ?? raw.bgColor);
  if (patternType === 'none') fillColor = undefined;

  if (bold === true) style.bold = true;
  if (italic === true) style.italic = true;
  if (
    underline === true ||
    (typeof underline === 'string' && underline !== 'none' && underline !== '0') ||
    isRecord(underline)
  ) {
    style.underline = true;
  }
  if (strike === true) style.strike = true;
  if (typeof fontSize === 'number' && fontSize > 0) style.fontSize = fontSize;
  if (typeof fontName === 'string' && fontName) style.fontName = fontName;
  if (color) style.color = color;
  if (fillColor) style.fill = fillColor;

  const horizontal = (alignment.horizontal ?? raw.horizontal) as string | undefined;
  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') {
    style.align = horizontal;
  }
  const vertical = (alignment.vertical ?? raw.vertical) as string | undefined;
  if (vertical === 'top' || vertical === 'middle' || vertical === 'bottom') {
    style.valign = vertical;
  } else if (vertical === 'center') {
    style.valign = 'middle';
  }
  const wrapText = alignment.wrapText ?? raw.wrapText;
  if (wrapText === true) style.wrap = true;

  const borders = normalizeBorders(border);
  if (borders) style.border = borders;
  return Object.keys(style).length ? style : undefined;
}

function quoteFont(name: string): string {
  return /[^a-zA-Z0-9\-_ ]/.test(name) ? `"${name.replace(/"/g, '\\"')}"` : name;
}

/** 各边线型对应的视觉宽度（px） */
export function borderLineWidth(line: BorderLine): number {
  if (line === 'thick') return 3;
  if (line === 'medium' || line === 'double') return 2;
  return 1;
}

export function bordersToShadow(borders?: CellBorders): string | undefined {
  if (!borders) return undefined;
  const parts: string[] = [];
  const pushSide = (side: BorderSide | undefined, dx: number, dy: number) => {
    if (!side) return;
    const width = borderLineWidth(side.style);
    const color = side.color ?? '#d0d5dd';
    parts.push(`inset ${dx * width}px ${dy * width}px 0 0 ${color}`);
  };
  pushSide(borders.top, 0, 1);
  pushSide(borders.bottom, 0, -1);
  pushSide(borders.left, 1, 0);
  pushSide(borders.right, -1, 0);
  return parts.length ? parts.join(',') : undefined;
}

export function styleToCss(style?: CellStyle): string | undefined {
  if (!style) return undefined;
  const parts: string[] = [];
  if (style.color) parts.push(`color:${style.color}`);
  if (style.fill) parts.push(`background-color:${style.fill}`);
  if (style.bold) parts.push('font-weight:700');
  if (style.italic) parts.push('font-style:italic');
  const deco: string[] = [];
  if (style.underline) deco.push('underline');
  if (style.strike) deco.push('line-through');
  if (deco.length) parts.push(`text-decoration:${deco.join(' ')}`);
  if (style.fontSize) parts.push(`font-size:${Math.round(style.fontSize * 1.333)}px`);
  if (style.fontName) parts.push(`font-family:${quoteFont(style.fontName)}`);
  if (style.align) parts.push(`text-align:${style.align}`);
  if (style.valign) parts.push(`vertical-align:${style.valign}`);
  if (style.wrap) parts.push('white-space:pre-wrap', 'word-break:break-word');
  const shadow = bordersToShadow(style.border);
  if (shadow) parts.push(`box-shadow:${shadow}`);
  return parts.length ? parts.join(';') : undefined;
}

/* ------------------------------------------------------------------ */
/* 样式比较与 facet 计算                                                */
/* ------------------------------------------------------------------ */

export function cloneBorders(borders?: CellBorders): CellBorders | undefined {
  if (!borders) return undefined;
  const out: CellBorders = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const value = borders[side];
    if (value) out[side] = { ...value };
  }
  return Object.keys(out).length ? out : undefined;
}

export function cloneStyle(style?: CellStyle): CellStyle | undefined {
  if (!style) return undefined;
  const out: CellStyle = { ...style };
  if (style.border) out.border = cloneBorders(style.border);
  return Object.keys(out).length ? out : undefined;
}

function facetValue(style: CellStyle | undefined, facet: StyleFacet): unknown {
  if (!style) return undefined;
  if (facet === 'border') {
    const border = style.border;
    if (!border) return undefined;
    // 按固定顺序序列化，便于比较
    const sides = (['top', 'right', 'bottom', 'left'] as const)
      .filter((k) => border[k])
      .map((k) => [k, border[k]!.style, border[k]!.color ?? '']);
    return sides.length ? JSON.stringify(sides) : undefined;
  }
  return style[facet];
}

export function styleFacetEqual(
  a: CellStyle | undefined,
  b: CellStyle | undefined,
  facet: StyleFacet,
): boolean {
  return facetValue(a, facet) === facetValue(b, facet);
}

/** 当前样式相对 baseline 实际发生变化的维度 */
export function diffStyleFacets(
  baseline: CellStyle | undefined,
  current: CellStyle | undefined,
): StyleFacet[] {
  return ALL_STYLE_FACETS.filter((facet) => !styleFacetEqual(baseline, current, facet));
}

export function stylesEqual(a?: CellStyle, b?: CellStyle): boolean {
  return diffStyleFacets(a, b).length === 0;
}

/** 按 facet 列表把 source 中对应属性复制到 target（未提供的属性被删除） */
export function assignStyleFacets(
  target: CellStyle | undefined,
  source: CellStyle | undefined,
  facets: StyleFacet[],
): CellStyle | undefined {
  const out: CellStyle = { ...(target ?? {}) };
  for (const facet of facets) {
    if (facet === 'border') {
      const border = cloneBorders(source?.border);
      if (border) out.border = border;
      else delete out.border;
      continue;
    }
    const value = source ? source[facet] : undefined;
    if (value === undefined || value === false) delete out[facet];
    else (out as Record<string, unknown>)[facet] = value;
  }
  return Object.keys(out).length ? out : undefined;
}