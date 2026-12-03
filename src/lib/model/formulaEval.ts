import type { CellModel, SheetModel, WorkbookModel } from '../types';
import { formatNumber } from '../format';

/**
 * 轻量公式引擎：只覆盖日常表格里最常见的四则运算、比较、单元格/区域引用，
 * 以及 SUM / AVERAGE / MAX / MIN / COUNT / ROUND / IF 等常用函数。
 * 不支持 VLOOKUP、数组公式、名称管理器等复杂特性；遇到时保留原文件缓存值，
 * 不做“错误的覆盖”，保存后由 Excel 重新计算。
 */

export interface FormulaError {
  error: string;
}

export interface FormulaRange {
  values: FormulaScalar[];
}

export type FormulaScalar = number | string | boolean | null | FormulaError;
export type FormulaValue = FormulaScalar | FormulaRange;

export interface FormulaEvalResult {
  ok: boolean;
  value?: FormulaScalar;
  unsupported?: boolean;
  error?: string;
}

export interface FormulaRecalcChange {
  sheetId: string;
  row: number;
  col: number;
  before: CellModel;
  after: CellModel;
}

class FormulaFailure extends Error {
  readonly code: string;
  constructor(code: string) {
    super(code);
    this.name = 'FormulaFailure';
    this.code = code;
  }
}

class UnsupportedFormula extends Error {
  constructor() {
    super('unsupported formula');
    this.name = 'UnsupportedFormula';
  }
}

const MAX_RANGE_CELLS = 200_000;
const MAX_COL = 16_384;
const MAX_ROW = 1_048_576;
const ERROR_LITERALS = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#GETTING_DATA',
  '#N/A',
];

interface CellRef {
  row: number;
  col: number;
}

function isErrorValue(value: FormulaValue | undefined): value is FormulaError {
  return !!value && typeof value === 'object' && 'error' in value;
}

function isRange(value: FormulaValue | undefined): value is FormulaRange {
  return !!value && typeof value === 'object' && 'values' in value;
}

function err(code: string): FormulaError {
  return { error: code };
}

function columnIndex(letters: string): number {
  let value = 0;
  for (const ch of letters.toUpperCase()) value = value * 26 + (ch.charCodeAt(0) - 64);
  return value - 1;
}

function parseCellRef(text: string): CellRef | null {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(text);
  if (!match) return null;
  const col = columnIndex(match[1]);
  const row = Number(match[2]) - 1;
  if (col < 0 || col >= MAX_COL || row < 0 || row >= MAX_ROW) return null;
  return { row, col };
}

function cellValueOf(cell: CellModel): FormulaScalar {
  if (cell.t === 'e') return err(String(cell.v ?? cell.w ?? '#VALUE!'));
  if (cell.v == null) return null;
  if (cell.t === 'b') return Boolean(cell.v);
  if (cell.t === 'n') {
    const num = typeof cell.v === 'number' ? cell.v : Number(cell.v);
    return Number.isFinite(num) ? num : String(cell.v);
  }
  return String(cell.v);
}

function toNumber(value: FormulaScalar): number | FormulaError {
  if (isErrorValue(value)) return value;
  if (value == null) return 0;
  if (typeof value === 'number') return Number.isFinite(value) ? value : err('#NUM!');
  if (typeof value === 'boolean') return value ? 1 : 0;
  const text = value.trim();
  if (text === '') return 0;
  const num = Number(text);
  return Number.isFinite(num) ? num : err('#VALUE!');
}

function toBoolean(value: FormulaScalar): boolean | FormulaError {
  if (isErrorValue(value)) return value;
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  if (value == null) return false;
  const text = value.trim().toUpperCase();
  if (text === 'TRUE') return true;
  if (text === 'FALSE') return false;
  return err('#VALUE!');
}

function toText(value: FormulaScalar): string | FormulaError {
  if (isErrorValue(value)) return value;
  if (value == null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function roundHalfAway(value: number, digits: number, mode: 'round' | 'up' | 'down'): number {
  const factor = 10 ** digits;
  const scaled = Math.abs(value) * factor;
  const rounded =
    mode === 'round' ? Math.round(scaled) : mode === 'up' ? Math.ceil(scaled) : Math.floor(scaled);
  return (Math.sign(value) || 1) * (rounded / factor);
}

function compareValues(left: FormulaScalar, right: FormulaScalar, op: string): boolean | FormulaError {
  if (isErrorValue(left)) return left;
  if (isErrorValue(right)) return right;
  const bothText = typeof left === 'string' && typeof right === 'string';
  let same: boolean;
  let less = false;
  if (bothText) {
    const a = (left as string).toUpperCase();
    const b = (right as string).toUpperCase();
    same = a === b;
    less = a < b;
  } else {
    const na = toNumber(left);
    const nb = toNumber(right);
    if (isErrorValue(na)) return na;
    if (isErrorValue(nb)) return nb;
    same = na === nb;
    less = na < nb;
  }
  switch (op) {
    case '=': return same;
    case '<>': return !same;
    case '<': return less;
    case '>': return !same && !less;
    case '<=': return same || less;
    case '>=': return !less;
    default: return err('#VALUE!');
  }
}

class Evaluator {
  private memo = new Map<string, FormulaEvalResult>();
  private stack = new Set<string>();

  constructor(private wb: WorkbookModel) {}

  cellValue(sheet: SheetModel, row: number, col: number): FormulaScalar {
    const cell = sheet.cells.get(row)?.get(col);
    if (!cell) return null;
    if (!cell.f) return cellValueOf(cell);
    const result = this.formulaResult(sheet, row, col, cell);
    if (result.ok) return result.value ?? null;
    if (result.unsupported) return cell.v == null ? null : cellValueOf(cell);
    return err(result.error ?? '#VALUE!');
  }

  evaluateCell(sheet: SheetModel, row: number, col: number): FormulaEvalResult {
    const cell = sheet.cells.get(row)?.get(col);
    if (!cell?.f) return { ok: false, error: '#REF!' };
    return this.formulaResult(sheet, row, col, cell);
  }

  evaluateText(sheet: SheetModel, formula: string): FormulaEvalResult {
    try {
      const parser = new FormulaParser(formula, sheet, this);
      const value = parser.parse();
      return { ok: true, value };
    } catch (error) {
      if (error instanceof UnsupportedFormula) {
        return { ok: false, unsupported: true, error: '#NAME?' };
      }
      if (error instanceof FormulaFailure) {
        return { ok: false, error: error.code };
      }
      return { ok: false, error: '#VALUE!' };
    }
  }

  findSheet(name: string): SheetModel | null {
    const needle = name.trim().toLowerCase();
    return this.wb.sheets.find((sheet) => sheet.name.toLowerCase() === needle) ?? null;
  }

  private formulaResult(sheet: SheetModel, row: number, col: number, cell: CellModel): FormulaEvalResult {
    const key = `${sheet.id}\x1f${row}\x1f${col}`;
    const cached = this.memo.get(key);
    if (cached) return cached;
    if (this.stack.has(key)) return { ok: false, error: '#REF!' };
    this.stack.add(key);
    let result: FormulaEvalResult;
    try {
      const parser = new FormulaParser(cell.f ?? '', sheet, this);
      const value = parser.parse();
      result = { ok: true, value };
    } catch (error) {
      if (error instanceof UnsupportedFormula) {
        result = { ok: false, unsupported: true, error: '#NAME?' };
      } else if (error instanceof FormulaFailure) {
        result = { ok: false, error: error.code };
      } else {
        result = { ok: false, error: '#VALUE!' };
      }
    } finally {
      this.stack.delete(key);
    }
    this.memo.set(key, result);
    return result;
  }
}

class FormulaParser {
  private i = 0;

  constructor(
    private src: string,
    private sheet: SheetModel,
    private evaluator: Evaluator,
  ) {}

  parse(): FormulaScalar {
    this.ws();
    const value = this.comparison();
    this.ws();
    if (this.i < this.src.length) throw new FormulaFailure('#VALUE!');
    if (isRange(value)) throw new FormulaFailure('#VALUE!');
    if (isErrorValue(value)) throw new FormulaFailure(value.error);
    return value;
  }

  private ws(): void {
    while (this.i < this.src.length && /\s/.test(this.src[this.i])) this.i += 1;
  }

  private peek(): string {
    return this.src[this.i] ?? '';
  }

  private comparison(): FormulaValue {
    let left = this.concat();
    for (;;) {
      this.ws();
      let op = '';
      if (this.src.startsWith('<=', this.i)) op = '<=';
      else if (this.src.startsWith('>=', this.i)) op = '>=';
      else if (this.src.startsWith('<>', this.i)) op = '<>';
      else if (this.peek() === '=') op = '=';
      else if (this.peek() === '<') op = '<';
      else if (this.peek() === '>') op = '>';
      if (!op) break;
      this.i += op.length;
      const right = this.concat();
      if (isRange(left) || isRange(right)) throw new FormulaFailure('#VALUE!');
      left = compareValues(left, right, op);
    }
    return left;
  }

  private concat(): FormulaValue {
    let left = this.additive();
    for (;;) {
      this.ws();
      if (this.peek() !== '&') break;
      this.i += 1;
      const right = this.additive();
      if (isRange(left) || isRange(right)) throw new FormulaFailure('#VALUE!');
      const a = toText(left);
      const b = toText(right);
      if (isErrorValue(a)) throw new FormulaFailure(a.error);
      if (isErrorValue(b)) throw new FormulaFailure(b.error);
      left = a + b;
    }
    return left;
  }

  private additive(): FormulaValue {
    let left = this.multiplicative();
    for (;;) {
      this.ws();
      const op = this.peek();
      if (op !== '+' && op !== '-') break;
      this.i += 1;
      const right = this.multiplicative();
      left = this.numericBinary(left, right, op);
    }
    return left;
  }

  private multiplicative(): FormulaValue {
    let left = this.power();
    for (;;) {
      this.ws();
      const op = this.peek();
      if (op !== '*' && op !== '/') break;
      this.i += 1;
      const right = this.power();
      left = this.numericBinary(left, right, op);
    }
    return left;
  }

  private power(): FormulaValue {
    const left = this.unary();
    this.ws();
    if (this.peek() !== '^') return left;
    this.i += 1;
    const right = this.power();
    return this.numericBinary(left, right, '^');
  }

  private unary(): FormulaValue {
    this.ws();
    const op = this.peek();
    if (op === '+' || op === '-') {
      this.i += 1;
      const value = this.unary();
      if (isRange(value)) throw new FormulaFailure('#VALUE!');
      const num = toNumber(value);
      if (isErrorValue(num)) throw new FormulaFailure(num.error);
      return op === '-' ? -num : num;
    }
    return this.postfix();
  }

  private postfix(): FormulaValue {
    let value = this.primary();
    for (;;) {
      this.ws();
      if (this.peek() !== '%') break;
      this.i += 1;
      if (isRange(value)) throw new FormulaFailure('#VALUE!');
      const num = toNumber(value);
      if (isErrorValue(num)) throw new FormulaFailure(num.error);
      value = num / 100;
    }
    return value;
  }

  private numericBinary(left: FormulaValue, right: FormulaValue, op: string): FormulaValue {
    if (isRange(left) || isRange(right)) throw new FormulaFailure('#VALUE!');
    const a = toNumber(left);
    const b = toNumber(right);
    if (isErrorValue(a)) throw new FormulaFailure(a.error);
    if (isErrorValue(b)) throw new FormulaFailure(b.error);
    switch (op) {
      case '+': return a + b;
      case '-': return a - b;
      case '*': return a * b;
      case '/':
        if (b === 0) throw new FormulaFailure('#DIV/0!');
        return a / b;
      case '^':
        if (a === 0 && b < 0) throw new FormulaFailure('#DIV/0!');
        {
          const out = a ** b;
          if (!Number.isFinite(out)) throw new FormulaFailure('#NUM!');
          return out;
        }
      default:
        throw new FormulaFailure('#VALUE!');
    }
  }

  private primary(): FormulaValue {
    this.ws();
    const ch = this.peek();
    if (ch === '(') {
      this.i += 1;
      const value = this.comparison();
      this.ws();
      if (this.peek() !== ')') throw new FormulaFailure('#VALUE!');
      this.i += 1;
      return value;
    }
    if (ch === '"') return this.readString();
    if (ch === '#') return this.readErrorLiteral();
    if (ch === "'") return this.readSheetQuoted();
    if (/[0-9.]/.test(ch)) return this.readNumberOrRowRange();
    if (/[A-Za-z_$一-龥]/.test(ch)) return this.readIdentifierPrimary();
    throw new FormulaFailure('#VALUE!');
  }

  private readString(): string {
    this.i += 1;
    let out = '';
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (ch === '"') {
        if (this.src[this.i + 1] === '"') {
          out += '"';
          this.i += 2;
          continue;
        }
        this.i += 1;
        return out;
      }
      out += ch;
      this.i += 1;
    }
    throw new FormulaFailure('#VALUE!');
  }

  private readErrorLiteral(): FormulaError {
    for (const candidate of ERROR_LITERALS) {
      if (this.src.startsWith(candidate, this.i)) {
        this.i += candidate.length;
        return err(candidate);
      }
    }
    throw new FormulaFailure('#VALUE!');
  }

  private readSheetQuoted(): FormulaValue {
    this.i += 1;
    let name = '';
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (ch === "'") {
        if (this.src[this.i + 1] === "'") {
          name += "'";
          this.i += 2;
          continue;
        }
        this.i += 1;
        this.ws();
        if (this.peek() !== '!') throw new FormulaFailure('#VALUE!');
        this.i += 1;
        return this.readReference(this.findSheet(name));
      }
      name += ch;
      this.i += 1;
    }
    throw new FormulaFailure('#VALUE!');
  }

  private readNumberOrRowRange(): FormulaValue {
    const start = this.i;
    while (this.i < this.src.length && /[0-9.]/.test(this.src[this.i])) this.i += 1;
    if (/[eE]/.test(this.peek())) {
      const save = this.i;
      this.i += 1;
      if (/[+-]/.test(this.peek())) this.i += 1;
      if (!/[0-9]/.test(this.peek())) {
        this.i = save;
      } else {
        while (/[0-9]/.test(this.peek())) this.i += 1;
      }
    }
    const text = this.src.slice(start, this.i);
    this.ws();
    if (this.peek() === ':' && /[0-9]/.test(this.src[this.i + 1] ?? '')) {
      const firstRow = Number(text);
      this.i += 1;
      const rowStart = this.i;
      while (/[0-9]/.test(this.peek())) this.i += 1;
      const secondRow = Number(this.src.slice(rowStart, this.i));
      if (!Number.isInteger(firstRow) || !Number.isInteger(secondRow)) {
        throw new FormulaFailure('#VALUE!');
      }
      return this.rowRange(Math.min(firstRow, secondRow) - 1, Math.max(firstRow, secondRow) - 1);
    }
    const num = Number(text);
    if (!Number.isFinite(num)) throw new FormulaFailure('#VALUE!');
    return num;
  }

  private readIdentifierPrimary(): FormulaValue {
    const ident = this.readIdentifier();
    this.ws();
    if (this.peek() === '(') {
      this.i += 1;
      return this.callFunction(ident.toUpperCase());
    }
    if (this.peek() === '!') {
      this.i += 1;
      return this.readReference(this.findSheet(ident));
    }
    const upper = ident.toUpperCase();
    if (upper === 'TRUE') return true;
    if (upper === 'FALSE') return false;
    const ref = parseCellRef(ident);
    if (ref) {
      this.ws();
      if (this.peek() === ':') {
        this.i += 1;
        this.ws();
        const secondText = this.readIdentifier();
        const second = parseCellRef(secondText);
        if (!second) throw new FormulaFailure('#REF!');
        return this.cellRange(this.sheet, ref, second);
      }
      return this.evaluator.cellValue(this.sheet, ref.row, ref.col);
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(ident)) {
      this.ws();
      if (this.peek() === ':') {
        this.i += 1;
        this.ws();
        const secondText = this.readIdentifier();
        if (!/^\$?[A-Za-z]{1,3}$/.test(secondText)) throw new FormulaFailure('#REF!');
        return this.columnRange(ident, secondText);
      }
    }
    // 名称管理器、结构化引用等：暂不支持，保留原缓存值
    throw new UnsupportedFormula();
  }

  private readReference(target: SheetModel): FormulaValue {
    this.ws();
    if (this.peek() === "'") {
      // 区域起点带引号表名（如 '表 1'!A1:B2）不在支持范围
      throw new UnsupportedFormula();
    }
    const first = this.readIdentifier();
    this.ws();
    const ref = parseCellRef(first);
    if (ref) {
      if (this.peek() === ':') {
        this.i += 1;
        this.ws();
        const secondText = this.readIdentifier();
        const second = parseCellRef(secondText);
        if (!second) throw new FormulaFailure('#REF!');
        return this.cellRange(target, ref, second);
      }
      return this.evaluator.cellValue(target, ref.row, ref.col);
    }
    if (/^\$?[A-Za-z]{1,3}$/.test(first)) {
      if (this.peek() !== ':') throw new FormulaFailure('#REF!');
      this.i += 1;
      this.ws();
      const secondText = this.readIdentifier();
      if (!/^\$?[A-Za-z]{1,3}$/.test(secondText)) throw new FormulaFailure('#REF!');
      return this.columnRange(identLetters(first), identLetters(secondText), target);
    }
    throw new UnsupportedFormula();
  }

  private readIdentifier(): string {
    const start = this.i;
    while (this.i < this.src.length && /[A-Za-z0-9_$.一-龥]/.test(this.src[this.i])) this.i += 1;
    if (start === this.i) throw new FormulaFailure('#VALUE!');
    return this.src.slice(start, this.i);
  }

  private findSheet(name: string): SheetModel {
    const sheet = this.evaluator.findSheet(name);
    if (!sheet) throw new FormulaFailure('#REF!');
    return sheet;
  }

  private cellRange(sheet: SheetModel, a: CellRef, b: CellRef): FormulaRange {
    return this.makeRange(
      sheet,
      Math.min(a.row, b.row),
      Math.max(a.row, b.row),
      Math.min(a.col, b.col),
      Math.max(a.col, b.col),
    );
  }

  private columnRange(a: string, b: string, sheet = this.sheet): FormulaRange {
    const colA = columnIndex(a.replace(/\$/g, ''));
    const colB = columnIndex(b.replace(/\$/g, ''));
    return this.makeRange(
      sheet,
      0,
      Math.max(0, sheet.maxRow),
      Math.min(colA, colB),
      Math.max(colA, colB),
    );
  }

  private rowRange(first: number, second: number): FormulaRange {
    const firstRow = Math.max(0, first);
    const secondRow = Math.max(0, second);
    return this.makeRange(
      this.sheet,
      Math.min(firstRow, secondRow),
      Math.max(firstRow, secondRow),
      0,
      Math.max(0, this.sheet.maxCol),
    );
  }

  private makeRange(
    sheet: SheetModel,
    top: number,
    bottom: number,
    left: number,
    right: number,
  ): FormulaRange {
    if (left < 0 || right < 0 || right >= MAX_COL || bottom >= MAX_ROW) {
      throw new FormulaFailure('#REF!');
    }
    const height = bottom - top + 1;
    const width = right - left + 1;
    if (height <= 0 || width <= 0) return { values: [] };
    if (height * width > MAX_RANGE_CELLS) throw new FormulaFailure('#NUM!');
    const values: FormulaScalar[] = [];
    for (let row = top; row <= bottom; row += 1) {
      for (let col = left; col <= right; col += 1) {
        values.push(this.evaluator.cellValue(sheet, row, col));
      }
    }
    return { values };
  }

  private callFunction(name: string): FormulaValue {
    const args: FormulaValue[] = [];
    this.ws();
    if (this.peek() === ')') {
      this.i += 1;
    } else {
      for (;;) {
        args.push(this.comparison());
        this.ws();
        if (this.peek() === ',') {
          this.i += 1;
          continue;
        }
        if (this.peek() === ')') {
          this.i += 1;
          break;
        }
        throw new FormulaFailure('#VALUE!');
      }
    }
    return applyFunction(name, args);
  }
}

function identLetters(value: string): string {
  return value.replace(/\$/g, '');
}

function collectNumbers(args: FormulaValue[]): number[] {
  const out: number[] = [];
  for (const arg of args) {
    if (isRange(arg)) {
      for (const value of arg.values) {
        if (isErrorValue(value)) throw new FormulaFailure(value.error);
        if (typeof value === 'number' && Number.isFinite(value)) out.push(value);
      }
      continue;
    }
    if (isErrorValue(arg)) throw new FormulaFailure(arg.error);
    if (arg == null) continue;
    if (typeof arg === 'number' && Number.isFinite(arg)) {
      out.push(arg);
      continue;
    }
    if (typeof arg === 'boolean') {
      out.push(arg ? 1 : 0);
      continue;
    }
    if (typeof arg === 'string') {
      const text = arg.trim();
      if (text === '') continue;
      const num = Number(text);
      if (Number.isFinite(num)) out.push(num);
    }
  }
  return out;
}

function countNonEmpty(args: FormulaValue[]): number {
  let count = 0;
  for (const arg of args) {
    if (isRange(arg)) {
      for (const value of arg.values) if (value != null) count += 1;
    } else if (arg != null) {
      count += 1;
    }
  }
  return count;
}

function collectBooleans(args: FormulaValue[]): boolean[] {
  const out: boolean[] = [];
  for (const arg of args) {
    if (isRange(arg)) {
      for (const value of arg.values) {
        if (isErrorValue(value)) throw new FormulaFailure(value.error);
        if (typeof value === 'boolean') out.push(value);
        else if (typeof value === 'number') out.push(value !== 0);
      }
      continue;
    }
    if (isErrorValue(arg)) throw new FormulaFailure(arg.error);
    if (arg == null) continue;
    const value = toBoolean(arg);
    if (isErrorValue(value)) throw new FormulaFailure(value.error);
    out.push(value);
  }
  return out;
}

function numericArg(value: FormulaValue, position: number): number {
  if (isRange(value)) throw new FormulaFailure('#VALUE!');
  if (isErrorValue(value)) throw new FormulaFailure(value.error);
  const num = toNumber(value);
  if (isErrorValue(num)) throw new FormulaFailure(num.error);
  if (!Number.isFinite(num)) throw new FormulaFailure('#NUM!');
  void position;
  return num;
}

function applyFunction(name: string, args: FormulaValue[]): FormulaValue {
  switch (name) {
    case 'SUM': {
      return collectNumbers(args).reduce((sum, value) => sum + value, 0);
    }
    case 'PRODUCT': {
      const numbers = collectNumbers(args);
      return numbers.length ? numbers.reduce((product, value) => product * value, 1) : 0;
    }
    case 'AVERAGE':
    case 'AVG': {
      const numbers = collectNumbers(args);
      if (!numbers.length) throw new FormulaFailure('#DIV/0!');
      return numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
    }
    case 'MAX': {
      const numbers = collectNumbers(args);
      let max = -Infinity;
      for (const value of numbers) if (value > max) max = value;
      return numbers.length ? max : 0;
    }
    case 'MIN': {
      const numbers = collectNumbers(args);
      let min = Infinity;
      for (const value of numbers) if (value < min) min = value;
      return numbers.length ? min : 0;
    }
    case 'COUNT': {
      return collectNumbers(args).length;
    }
    case 'COUNTA': {
      return countNonEmpty(args);
    }
    case 'MEDIAN': {
      const numbers = collectNumbers(args).sort((a, b) => a - b);
      if (!numbers.length) throw new FormulaFailure('#NUM!');
      const mid = Math.floor(numbers.length / 2);
      return numbers.length % 2 ? numbers[mid] : (numbers[mid - 1] + numbers[mid]) / 2;
    }
    case 'ROUND':
    case 'ROUNDUP':
    case 'ROUNDDOWN': {
      if (args.length < 2) throw new FormulaFailure('#VALUE!');
      const value = numericArg(args[0], 0);
      const digits = Math.trunc(numericArg(args[1], 1));
      const mode = name === 'ROUND' ? 'round' : name === 'ROUNDUP' ? 'up' : 'down';
      return roundHalfAway(value, digits, mode);
    }
    case 'ABS': {
      if (args.length !== 1) throw new FormulaFailure('#VALUE!');
      return Math.abs(numericArg(args[0], 0));
    }
    case 'INT': {
      if (args.length !== 1) throw new FormulaFailure('#VALUE!');
      return Math.floor(numericArg(args[0], 0));
    }
    case 'TRUNC': {
      if (!args.length) throw new FormulaFailure('#VALUE!');
      const value = numericArg(args[0], 0);
      const digits = args.length > 1 ? Math.trunc(numericArg(args[1], 1)) : 0;
      const factor = 10 ** digits;
      return (Math.sign(value) || 1) * Math.floor(Math.abs(value) * factor) / factor;
    }
    case 'MOD': {
      if (args.length !== 2) throw new FormulaFailure('#VALUE!');
      const left = numericArg(args[0], 0);
      const right = numericArg(args[1], 1);
      if (right === 0) throw new FormulaFailure('#DIV/0!');
      return left - right * Math.floor(left / right);
    }
    case 'POWER': {
      if (args.length !== 2) throw new FormulaFailure('#VALUE!');
      const base = numericArg(args[0], 0);
      const exp = numericArg(args[1], 1);
      const out = base ** exp;
      if (!Number.isFinite(out)) throw new FormulaFailure('#NUM!');
      return out;
    }
    case 'SQRT': {
      if (args.length !== 1) throw new FormulaFailure('#VALUE!');
      const value = numericArg(args[0], 0);
      if (value < 0) throw new FormulaFailure('#NUM!');
      return Math.sqrt(value);
    }
    case 'PI': {
      return Math.PI;
    }
    case 'IF': {
      if (args.length < 2) throw new FormulaFailure('#VALUE!');
      const cond = args[0];
      if (isRange(cond)) throw new FormulaFailure('#VALUE!');
      const flag = toBoolean(cond);
      if (isErrorValue(flag)) throw new FormulaFailure(flag.error);
      return flag ? args[1] : (args[2] ?? false);
    }
    case 'AND': {
      const values = collectBooleans(args);
      if (!values.length) throw new FormulaFailure('#VALUE!');
      return values.every(Boolean);
    }
    case 'OR': {
      const values = collectBooleans(args);
      if (!values.length) throw new FormulaFailure('#VALUE!');
      return values.some(Boolean);
    }
    case 'NOT': {
      if (args.length !== 1) throw new FormulaFailure('#VALUE!');
      const value = args[0];
      if (isRange(value)) throw new FormulaFailure('#VALUE!');
      const flag = toBoolean(value);
      if (isErrorValue(flag)) throw new FormulaFailure(flag.error);
      return !flag;
    }
    default:
      throw new UnsupportedFormula();
  }
}

function afterFromValue(before: CellModel, value: FormulaScalar): CellModel {
  if (isErrorValue(value)) return { ...before, v: value.error, t: 'e', w: value.error };
  if (value == null) return { ...before, v: null, t: 's', w: '' };
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return { ...before, v: '#NUM!', t: 'e', w: '#NUM!' };
    return { ...before, v: value, t: 'n', w: formatNumber(value, before.z) };
  }
  if (typeof value === 'boolean') {
    return { ...before, v: value, t: 'b', w: value ? 'TRUE' : 'FALSE' };
  }
  return { ...before, v: value, t: 's', w: value };
}

function sameCachedResult(a: CellModel, b: CellModel): boolean {
  return a.v === b.v && a.t === b.t && (a.w ?? '') === (b.w ?? '');
}

/** 重新计算工作簿内本引擎支持的所有公式；不支持或解析失败的公式保持原缓存值 */
export function recalculateWorkbook(wb: WorkbookModel): FormulaRecalcChange[] {
  const evaluator = new Evaluator(wb);
  const changes: FormulaRecalcChange[] = [];
  for (const sheet of wb.sheets) {
    for (const [row, rowMap] of sheet.cells) {
      for (const [col, cell] of rowMap) {
        if (!cell.f) continue;
        const result = evaluator.evaluateCell(sheet, row, col);
        let after: CellModel | null = null;
        if (result.ok) {
          after = afterFromValue(cell, result.value ?? null);
        } else if (result.unsupported) {
          // 复杂公式：只在新输入、尚无缓存结果时给出提示，避免破坏原文件显示
          if (cell.v == null && !cell.w) {
            after = { ...cell, v: '#NAME?', t: 'e', w: '#NAME?' };
          }
        } else {
          after = { ...cell, v: result.error ?? '#VALUE!', t: 'e', w: result.error ?? '#VALUE!' };
        }
        if (after && !sameCachedResult(cell, after)) {
          changes.push({ sheetId: sheet.id, row, col, before: cell, after });
        }
      }
    }
  }
  return changes;
}

/** 单独求值一段公式，用于测试与预览 */
export function evaluateFormulaText(
  wb: WorkbookModel,
  sheet: SheetModel,
  formula: string,
): FormulaEvalResult {
  return new Evaluator(wb).evaluateText(sheet, formula);
}