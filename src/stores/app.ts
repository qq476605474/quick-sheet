import { computed, ref, shallowRef, triggerRef, watch } from 'vue';
import { defineStore } from 'pinia';
import type {
  BackupEntry,
  BorderSide,
  CellBorders,
  CellModel,
  CellStyle,
  DirtyDimensionRef,
  DirtyStyleRef,
  FileFormat,
  FilterCond,
  SaveResult,
  Selection,
  SheetModel,
  SheetProtectionModel,
  SheetState,
  SortDir,
  StyleFacet,
  WorkbookModel,
} from '../lib/types';
import {
  cellName,
  cellText,
  cellsEqual,
  cloneCell,
  columnName,
  decodeCellName,
  fileNameOf,
  isDateFormat,
  validateSheetName,
} from '../lib/utils';
import {
  activeSheet as pickActiveSheet,
  cloneSheet,
  createSheet,
  getCell,
  newSheetId,
  setCellRaw,
} from '../lib/model/workbook';
import {
  applyNumberFormat,
  coerceInput,
  displayForCell,
  isValidNumberFormat,
  rawValueText,
} from '../lib/format';
import { adjustDecimals } from '../lib/format/formatPresets';
import {
  buildView,
  computeViewRows,
  detectHeaderRows,
  hasActiveView,
  modelRowAt,
} from '../lib/model/view';
import {
  deleteCols,
  deleteRows,
  insertCols,
  insertRows,
  mergeCellsRange,
  mergesInRange,
  unmergeCellsRange,
  type CellRange,
} from '../lib/model/ops';
import { History, type HistoryAction } from '../lib/model/history';
import { deleteCells, insertCells } from '../lib/model/cellOps';
import { offsetFormula } from '../lib/model/formula';
import { recalculateWorkbook } from '../lib/model/formulaEval';
import {
  assignStyleFacets,
  cloneStyle,
  diffStyleFacets,
  normalizeBorders,
} from '../lib/model/styles';
import { loadWorkbookFromPath } from '../lib/io/read';
import {
  buildSaveXlsxRequest,
  ensureExtension,
  pathDir,
  pathJoin,
  serializeDelimited,
  suggestedSavePath,
  type DirtyCellRef,
} from '../lib/io/save';
import { saveXlsxWorkbook } from '../lib/workers/client';
import { exportWorkbookAsXls } from '../lib/io/exportXls';
import {
  hashSheetPassword,
  listBackups,
  renameFile,
  restoreBackup,
  saveFileBytes,
  verifySheetPassword,
} from '../lib/bridge';
import { addRecent, loadRecent, removeRecent } from '../lib/recent';
import { parseClipboardText, serializeCellsToTsv } from '../lib/clipboard';
import {
  parseSelectionInput,
  selectionLabel,
  selectionRect,
  viewRowCount,
} from '../lib/selection';

interface GridChangeInput {
  /** 视图坐标 */
  row: number;
  col: number;
  value: string;
}

export type DialogKind =
  | 'format-cells'
  | 'insert-cells'
  | 'delete-cells'
  | 'insert-rows'
  | 'delete-rows'
  | 'insert-cols'
  | 'delete-cols'
  | 'paste-special'
  | 'series'
  | 'protect-sheet'
  | 'move-copy-sheet'
  | 'unhide-sheet'
  | 'rename-file'
  | 'size'
  | 'rename-sheet'
  | 'sort'
  | 'filter';

export interface DialogRequest {
  kind: DialogKind;
  seq: number;
  payload?: Record<string, unknown>;
}

export interface DocTabMeta {
  id: string;
  fileName: string;
  filePath: string;
  format: FileFormat;
  dirty: boolean;
  isUntitled: boolean;
}

interface DocSnapshot {
  id: string;
  workbook: WorkbookModel;
  sourceBytes: Uint8Array | null;
  dirty: boolean;
  selection: Selection | null;
  showFormulas: boolean;
  zoom: number;
  showGridlines: boolean;
  history: History;
  baseline: Map<string, CellModel | null>;
  dirtyKeys: Map<string, DirtyCellRef>;
  dirtyStyles: Map<string, DirtyStyleRef>;
  dirtyDimensions: Map<string, DirtyDimensionRef>;
  dimensionBaseline: Map<string, number | undefined>;
}

interface InternalClipboard {
  matrix: Array<Array<CellModel | null>>;
  cut: boolean;
  sourceSheetId: string;
  sourceRow: number;
  sourceCol: number;
  text: string;
}

export interface PasteSpecialOptions {
  mode: 'all' | 'formulas' | 'values' | 'formats' | 'formulas-and-formats' | 'values-and-formats';
  skipBlanks?: boolean;
  transpose?: boolean;
  operation?: 'none' | 'add' | 'subtract' | 'multiply' | 'divide';
}

interface CellChangeEntry {
  sheetId: string;
  row: number;
  col: number;
  before: CellModel | null;
  after: CellModel | null;
}

function keyOf(sheetId: string, row: number, col: number): string {
  return `${sheetId}\x1f${row}\x1f${col}`;
}

function freshTracking() {
  return {
    baseline: new Map<string, CellModel | null>(),
    dirtyKeys: new Map<string, DirtyCellRef>(),
    dirtyStyles: new Map<string, DirtyStyleRef>(),
    dirtyDimensions: new Map<string, DirtyDimensionRef>(),
    dimensionBaseline: new Map<string, number | undefined>(),
  };
}

function unitBorders(): CellBorders {
  const side: BorderSide = { style: 'thin', color: '#9ca3af' };
  return { top: side, right: side, bottom: side, left: side };
}

function displayTextFor(cell: CellModel | null): string {
  if (!cell) return '';
  if (cell.v == null) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

export const useAppStore = defineStore('app', () => {
  const workbook = shallowRef<WorkbookModel | null>(null);
  const sourceBytes = shallowRef<Uint8Array | null>(null);
  const dirty = ref(false);
  const loading = ref(false);
  const saving = ref(false);
  const loadingText = ref('');
  const renderVersion = ref(0);
  const cellVersion = ref(0);
  const selection = ref<Selection | null>(null);
  const showFormulas = ref(false);
  const recentFiles = ref<string[]>([]);
  const pendingFocus = ref<{
    row: number;
    col: number;
    seq: number;
    kind?: Selection['kind'];
    selection?: Selection;
  } | null>(null);
  /** 查找命中的单元格（视图坐标），用于在网格上显示独立的查找高亮 */
  const findHit = ref<{ row: number; col: number; seq: number } | null>(null);
  const lastError = ref<string | null>(null);
  const styleTruncated = ref(false);
  const zoom = ref(1);
  const showGridlines = ref(true);
  const formatDialogSeq = ref(0);
  const dialogRequest = ref<DialogRequest | null>(null);
  const formatPainter = ref<{ s?: CellStyle; z?: string } | null>(null);
  const clipboardState = ref({ hasData: false, cut: false, text: '' });

  const undoCount = ref(0);
  const redoCount = ref(0);

  let history = new History(500);
  let baseline = new Map<string, CellModel | null>();
  let dirtyKeys = new Map<string, DirtyCellRef>();
  let dirtyStyles = new Map<string, DirtyStyleRef>();
  let dirtyDimensions = new Map<string, DirtyDimensionRef>();
  let dimensionBaseline = new Map<string, number | undefined>();
  const dirtyCellCount = ref(0);
  const dirtyDimensionCount = ref(0);

  let clip: InternalClipboard | null = null;
  const documents = new Map<string, DocSnapshot>();
  let docSeq = 0;
  const activeDocId = ref('');
  const docTabs = ref<DocTabMeta[]>([]);

  const ZOOM_STEPS = [0.5, 0.6, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2];

  const activeSheet = computed(() => pickActiveSheet(workbook.value));
  const activeSheetId = computed(() => workbook.value?.activeSheetId ?? '');
  const viewActive = computed(() => {
    void renderVersion.value;
    return activeSheet.value ? hasActiveView(activeSheet.value.view) : false;
  });
  const isDelimited = computed(
    () => workbook.value?.format === 'csv' || workbook.value?.format === 'tsv',
  );
  const canSheetOps = computed(() => !!workbook.value && !isDelimited.value && !viewActive.value);
  const canStructureOps = computed(() => !!activeSheet.value && !viewActive.value);
  const isSheetProtected = computed(() => {
    void renderVersion.value;
    return !!activeSheet.value?.protection;
  });
  const canEdit = computed(
    () => !!activeSheet.value && !isSheetProtected.value && !saving.value,
  );

  function requireEditable(sheet: SheetModel | null = activeSheet.value): string | null {
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    return null;
  }

  /** 当前选区映射回模型坐标（排序/筛选生效时合并操作会被禁用） */
  function selectionModelRange(): CellRange | null {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return null;
    const rect = selectionRect(sel);
    const start = modelRowAt(sheet, rect.top);
    const end = modelRowAt(sheet, rect.bottom);
    if (start < 0 || end < 0) return null;
    return {
      top: Math.min(start, end),
      bottom: Math.max(start, end),
      left: rect.left,
      right: rect.right,
    };
  }

  const mergeInfo = computed(() => {
    void renderVersion.value;
    void cellVersion.value;
    const sheet = activeSheet.value;
    const sel = selection.value;
    const none = { canMerge: false, canSplit: false, overwrites: 0, reason: '' };
    if (!sheet || !sel) return none;
    if (viewActive.value) return { ...none, reason: '请先清除排序/筛选' };
    if (isDelimited.value) return { ...none, reason: 'CSV / TSV 不支持合并单元格' };
    if (sheet.protection) return { ...none, reason: '工作表已保护' };
    const range = selectionModelRange();
    if (!range) return none;
    const area = (range.bottom - range.top + 1) * (range.right - range.left + 1);
    const hits = mergesInRange(sheet, range);
    let overwrites = 0;
    if (!hits.length && area > 1) {
      for (let row = range.top; row <= range.bottom; row += 1) {
        for (let col = range.left; col <= range.right; col += 1) {
          if (row === range.top && col === range.left) continue;
          const cell = getCell(sheet, row, col);
          if (cell && (cell.v != null || cell.f)) overwrites += 1;
        }
      }
    }
    return {
      canMerge: area > 1 && hits.length === 0,
      canSplit: hits.length > 0,
      overwrites,
      reason: hits.length > 0 ? '选区包含合并单元格，请先拆分' : '',
    };
  });

  const wrapActive = computed(() => {
    void cellVersion.value;
    void renderVersion.value;
    const current = activeSheet.value;
    const sel = selection.value;
    if (!current || !sel) return false;
    const rect = selectionRect(sel);
    let checked = false;
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(current, y);
      if (modelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        checked = true;
        if (!getCell(current, modelRow, col)?.s?.wrap) return false;
      }
    }
    return checked;
  });

  /** 功能区用：选区左上角单元格的样式快照 */
  const activeStyle = computed(() => {
    void cellVersion.value;
    void renderVersion.value;
    const sheet = activeSheet.value;
    const sel = selection.value;
    const cell = sheet && sel ? getCell(sheet, modelRowAt(sheet, sel.y1), sel.x1) : null;
    const s = cell?.s;
    return {
      bold: !!s?.bold,
      italic: !!s?.italic,
      underline: !!s?.underline,
      strike: !!s?.strike,
      fontSize: s?.fontSize ?? 11,
      fontName: s?.fontName ?? 'Arial',
      color: s?.color ?? '#000000',
      fill: s?.fill ?? '',
      align: s?.align ?? 'center',
      valign: s?.valign ?? 'middle',
      wrap: !!s?.wrap,
      numberFormat: cell?.z ?? '',
      hasStyle: !!s,
      hasBorder: !!s?.border,
    };
  });

  const selectionText = computed(() => selectionLabel(selection.value, activeSheet.value));

  const structuralSheetCount = computed(() => {
    const wb = workbook.value;
    if (!wb) return 0;
    return wb.sheets.filter((s) => s.isNew || s.structural).length;
  });
  const hasLossyRisk = computed(() => (workbook.value?.lossyFeatures.length ?? 0) > 0);
  const title = computed(() => {
    const wb = workbook.value;
    if (!wb) return '轻表 QuickSheet';
    return `${dirty.value ? '● ' : ''}${wb.fileName} — 轻表`;
  });

  function syncHistory(): void {
    undoCount.value = history.undoLength;
    redoCount.value = history.redoLength;
  }

  function bumpRender(): void {
    renderVersion.value += 1;
    triggerRef(workbook);
  }

  function notifyCell(): void {
    cellVersion.value += 1;
    triggerRef(workbook);
  }

  function clearTracking(): void {
    baseline.clear();
    dirtyKeys.clear();
    dirtyStyles.clear();
    dirtyDimensions.clear();
    dimensionBaseline.clear();
    dirtyCellCount.value = 0;
    dirtyDimensionCount.value = 0;
  }

  function clearSheetTracking(sheetId: string): void {
    const prefix = `${sheetId}\x1f`;
    for (const key of [...baseline.keys()]) if (key.startsWith(prefix)) baseline.delete(key);
    for (const key of [...dirtyKeys.keys()]) if (key.startsWith(prefix)) dirtyKeys.delete(key);
    dirtyCellCount.value = dirtyKeys.size;
    for (const key of [...dirtyStyles.keys()]) if (key.startsWith(prefix)) dirtyStyles.delete(key);
    for (const key of [...dirtyDimensions.keys()]) if (key.startsWith(prefix)) dirtyDimensions.delete(key);
    for (const key of [...dimensionBaseline.keys()]) if (key.startsWith(prefix)) dimensionBaseline.delete(key);
    dirtyDimensionCount.value = dirtyDimensions.size;
  }

  function trackBefore(sheetId: string, row: number, col: number, before: CellModel | null): void {
    const key = keyOf(sheetId, row, col);
    if (!baseline.has(key)) baseline.set(key, cloneCell(before));
  }

  function updateDirtyKey(sheetId: string, row: number, col: number, current: CellModel | null): void {
    const key = keyOf(sheetId, row, col);
    const base = baseline.get(key) ?? null;
    if (cellsEqual(current, base)) dirtyKeys.delete(key);
    else dirtyKeys.set(key, { sheetId, row, col });
    dirtyCellCount.value = dirtyKeys.size;
    refreshStyleDirty(sheetId, row, col);
  }

  /** 与打开文件时的样式/数字格式比较，自动得出需要写回的维度 */
  function refreshStyleDirty(sheetId: string, row: number, col: number): void {
    const key = keyOf(sheetId, row, col);
    const sheet = workbook.value?.sheets.find((s) => s.id === sheetId);
    if (!sheet) return;
    const base = baseline.get(key) ?? null;
    const cell = getCell(sheet, row, col);
    const facets = diffStyleFacets(base?.s, cell?.s);
    const numFmtChanged = (base?.z ?? '') !== (cell?.z ?? '');
    if (facets.length || numFmtChanged) {
      dirtyStyles.set(key, { sheetId, row, col, facets, numFmtChanged });
    } else {
      dirtyStyles.delete(key);
    }
  }

  function dimensionKey(sheetId: string, kind: 'col' | 'row', index: number): string {
    return `${sheetId}\x1f${kind}\x1f${index}`;
  }

  function currentDimension(sheet: SheetModel, kind: 'col' | 'row', index: number): number | undefined {
    return kind === 'col' ? sheet.colWidths.get(index) : sheet.rowHeights.get(index);
  }

  function setDimensionValue(
    sheet: SheetModel,
    kind: 'col' | 'row',
    index: number,
    value: number | undefined,
  ): void {
    const map = kind === 'col' ? sheet.colWidths : sheet.rowHeights;
    if (value == null) {
      map.delete(index);
      return;
    }
    const min = kind === 'col' ? 24 : 12;
    map.set(index, Math.min(1000, Math.max(min, Math.round(value))));
  }

  function applyDimension(
    sheetId: string,
    kind: 'col' | 'row',
    index: number,
    value: number | undefined,
  ): void {
    const sheet = workbook.value?.sheets.find((s) => s.id === sheetId);
    if (!sheet) return;
    // CSV/TSV 没有列宽行高的存储位置：尺寸只影响当前查看，不参与保存，也不把文档标记为未保存；
    // 若之后另存为 xlsx，会按完整模型写入这些尺寸。
    if (isDelimited.value) {
      setDimensionValue(sheet, kind, index, value);
      return;
    }
    const key = dimensionKey(sheetId, kind, index);
    if (!dimensionBaseline.has(key)) dimensionBaseline.set(key, currentDimension(sheet, kind, index));
    setDimensionValue(sheet, kind, index, value);
    const base = dimensionBaseline.get(key);
    const current = currentDimension(sheet, kind, index);
    if (current === base) dirtyDimensions.delete(key);
    else dirtyDimensions.set(key, { sheetId, kind, index });
    dirtyDimensionCount.value = dirtyDimensions.size;
    recalcDirty();
  }

  function resizeColumn(index: number, newWidth: number): void {
    const sheet = activeSheet.value;
    if (!sheet || sheet.protection) return;
    if (!Number.isFinite(index) || !Number.isFinite(newWidth)) return;
    const before = sheet.colWidths.get(index);
    const after = Math.min(1000, Math.max(24, Math.round(newWidth)));
    if (before === after) return;
    applyDimension(sheet.id, 'col', index, after);
    const action: HistoryAction = {
      label: '调整列宽',
      undo: () => {
        applyDimension(sheet.id, 'col', index, before);
        bumpRender();
      },
      redo: () => {
        applyDimension(sheet.id, 'col', index, after);
        bumpRender();
      },
    };
    history.push(action);
    syncHistory();
  }

  function resizeRow(viewRow: number, newHeight: number): void {
    const sheet = activeSheet.value;
    if (!sheet || sheet.protection) return;
    if (!Number.isFinite(viewRow) || !Number.isFinite(newHeight)) return;
    const modelRow = modelRowAt(sheet, viewRow);
    if (modelRow < 0) return;
    const before = sheet.rowHeights.get(modelRow);
    const after = Math.min(1000, Math.max(12, Math.round(newHeight)));
    if (before === after) return;
    applyDimension(sheet.id, 'row', modelRow, after);
    const action: HistoryAction = {
      label: '调整行高',
      undo: () => {
        applyDimension(sheet.id, 'row', modelRow, before);
        bumpRender();
      },
      redo: () => {
        applyDimension(sheet.id, 'row', modelRow, after);
        bumpRender();
      },
    };
    history.push(action);
    syncHistory();
  }

  function selectedRowsForSize(): number[] {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return [];
    const rect = selectionRect(sel);
    const rows = new Set<number>();
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      if (modelRow >= 0) rows.add(modelRow);
    }
    return [...rows].sort((a, b) => a - b);
  }

  function selectedColsForSize(): number[] {
    const sel = selection.value;
    if (!sel) return [];
    const rect = selectionRect(sel);
    const cols: number[] = [];
    for (let col = rect.left; col <= rect.right; col += 1) cols.push(col);
    return cols;
  }

  function selectedDimension(kind: 'col' | 'row'): number | null {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return null;
    if (kind === 'row') {
      const modelRow = modelRowAt(sheet, selectionRect(sel).top);
      if (modelRow < 0) return null;
      return sheet.rowHeights.get(modelRow) ?? 24;
    }
    return sheet.colWidths.get(selectionRect(sel).left) ?? 100;
  }

  function applySizes(kind: 'col' | 'row', indices: number[], value: number, label: string): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (!indices.length) return '请先选择要调整的行或列';
    const min = kind === 'col' ? 24 : 12;
    const after = Math.min(1000, Math.max(min, Math.round(value)));
    const changes = indices.map((index) => ({ index, before: currentDimension(sheet, kind, index) }));
    if (changes.every((change) => change.before === after)) return null;
    for (const change of changes) applyDimension(sheet.id, kind, change.index, after);
    const action: HistoryAction = {
      label,
      undo() {
        for (const change of changes) applyDimension(sheet.id, kind, change.index, change.before);
        bumpRender();
      },
      redo() {
        for (const change of changes) applyDimension(sheet.id, kind, change.index, after);
        bumpRender();
      },
    };
    history.push(action);
    syncHistory();
    bumpRender();
    return null;
  }

  function setSelectedRowHeight(value: number): string | null {
    return applySizes('row', selectedRowsForSize(), value, '设置行高');
  }

  function setSelectedColWidth(value: number): string | null {
    return applySizes('col', selectedColsForSize(), value, '设置列宽');
  }

  /** 应用单元格值（不改视图），供编辑与撤销/重做共用 */
  function applyCellValue(
    sheetId: string,
    row: number,
    col: number,
    cell: CellModel | null,
    track = true,
  ): void {
    const wb = workbook.value;
    if (!wb) return;
    const sheet = wb.sheets.find((s) => s.id === sheetId);
    if (!sheet) return;
    const before = getCell(sheet, row, col);
    if (cellsEqual(before, cell)) return;
    if (track) trackBefore(sheetId, row, col, before);
    setCellRaw(sheet, row, col, cell);
    if (track) updateDirtyKey(sheetId, row, col, cell);
    dirty.value = true;
    notifyCell();
  }

  /** 批量应用单元格变更并合并为一次撤销；同时重算受影响的公式并归入同一次撤销 */
  function commitEntries(entries: CellChangeEntry[], label: string): void {
    if (!entries.length) return;
    const wb = workbook.value;
    const byKey = new Map(entries.map((entry) => [keyOf(entry.sheetId, entry.row, entry.col), entry]));
    for (const entry of entries) {
      applyCellValue(entry.sheetId, entry.row, entry.col, entry.after);
    }

    if (wb) {
      for (const change of recalculateWorkbook(wb)) {
        const key = keyOf(change.sheetId, change.row, change.col);
        const existing = byKey.get(key);
        if (existing) {
          if (!cellsEqual(change.after, existing.after)) {
            existing.after = change.after;
            applyCellValue(change.sheetId, change.row, change.col, change.after);
          }
          continue;
        }
        const entry: CellChangeEntry = {
          sheetId: change.sheetId,
          row: change.row,
          col: change.col,
          before: change.before,
          after: change.after,
        };
        entries.push(entry);
        byKey.set(key, entry);
        applyCellValue(change.sheetId, change.row, change.col, change.after);
      }
    }

    // 重新输入同一个公式等情况下，重算可能让单元格回到原状，此时不产生撤销记录
    const committed = entries.filter((entry) => !cellsEqual(entry.before, entry.after));
    if (!committed.length) {
      bumpRender();
      return;
    }

    const action: HistoryAction = {
      label,
      undo() {
        for (const entry of committed) {
          applyCellValue(entry.sheetId, entry.row, entry.col, entry.before);
        }
        bumpRender();
      },
      redo() {
        for (const entry of committed) {
          applyCellValue(entry.sheetId, entry.row, entry.col, entry.after);
        }
        bumpRender();
      },
    };
    history.push(action);
    syncHistory();
    dirty.value = true;
    bumpRender();
  }

  function isFormulaInput(raw: string, before: CellModel | null): boolean {
    return !isDelimited.value && before?.z !== '@' && /^\s*=/.test(raw);
  }

  /** 输入的 = 公式先只建立公式文本，随后由 commitEntries 统一重算缓存值 */
  function formulaInputCell(raw: string, before: CellModel | null): CellModel | null {
    const formula = raw.trim().replace(/^=/, '').trim();
    if (!formula) return coerceInput(raw, before, workbook.value?.format ?? 'xlsx');
    return {
      v: null,
      t: 'n',
      w: '',
      f: formula,
      s: before?.s,
      z: before?.z,
    };
  }

  function applyGridChanges(changes: GridChangeInput[]): void {
    const wb = workbook.value;
    const sheet = activeSheet.value;
    if (!wb || !sheet || !changes.length) return;
    if (sheet.protection) {
      lastError.value = '工作表已保护，请先撤销工作表保护';
      return;
    }
    const entries: CellChangeEntry[] = [];
    for (const change of changes) {
      const modelRow = modelRowAt(sheet, change.row);
      if (modelRow < 0) continue;
      const before = getCell(sheet, modelRow, change.col);
      const raw = change.value ?? '';
      let after = isFormulaInput(raw, before)
        ? formulaInputCell(raw, before)
        : coerceInput(raw, before, wb.format);
      // 用户用 Alt+Enter 输入换行时自动开启自动换行，让多行内容可见
      if (raw.includes('\n') && after && !after.s?.wrap) {
        after = { ...after, s: { ...(after.s ?? {}), wrap: true } };
      }
      if (cellsEqual(before, after)) continue;
      entries.push({ sheetId: sheet.id, row: modelRow, col: change.col, before, after });
    }
    if (!entries.length) return;
    commitEntries(entries, entries.length > 1 ? `编辑 ${entries.length} 个单元格` : '编辑单元格');
  }

  function recalcDirty(): void {
    const wb = workbook.value;
    dirty.value =
      !!wb &&
      (dirtyKeys.size > 0 ||
        dirtyStyles.size > 0 ||
        dirtyDimensions.size > 0 ||
        wb.removedSheets.length > 0 ||
        !!wb.sheetListChanged ||
        wb.sheets.some(
          (s) =>
            s.isNew ||
            s.structural ||
            s.mergesChanged ||
            s.stateChanged ||
            s.protectionChanged ||
            (!!s.originalName && s.name !== s.originalName),
        ));
  }

  function undo(): void {
    const action = history.undo();
    if (!action) return;
    recalcDirty();
    syncHistory();
    bumpRender();
  }

  function redo(): void {
    const action = history.redo();
    if (!action) return;
    recalcDirty();
    syncHistory();
    bumpRender();
  }

  /* ------------------------------------------------------------------ */
  /* 单窗口多文档                                                         */
  /* ------------------------------------------------------------------ */

  function nextDocId(): string {
    docSeq += 1;
    return `doc_${docSeq}`;
  }

  function snapshotFromActive(id: string): DocSnapshot | null {
    const wb = workbook.value;
    if (!wb) return null;
    return {
      id,
      workbook: wb,
      sourceBytes: sourceBytes.value,
      dirty: dirty.value,
      selection: selection.value ? { ...selection.value } : null,
      showFormulas: showFormulas.value,
      zoom: zoom.value,
      showGridlines: showGridlines.value,
      history,
      baseline,
      dirtyKeys,
      dirtyStyles,
      dirtyDimensions,
      dimensionBaseline,
    };
  }

  function captureActiveSnapshot(): void {
    if (!activeDocId.value) return;
    const snap = snapshotFromActive(activeDocId.value);
    if (snap) documents.set(snap.id, snap);
  }

  function syncActiveTab(): void {
    const id = activeDocId.value;
    const wb = workbook.value;
    if (!id || !wb) return;
    const meta = docTabs.value.find((tab) => tab.id === id);
    if (!meta) return;
    meta.fileName = wb.fileName;
    meta.filePath = wb.filePath;
    meta.format = wb.format;
    meta.dirty = dirty.value;
    meta.isUntitled = !!wb.isUntitled;
    const snap = documents.get(id);
    if (snap) {
      snap.dirty = dirty.value;
      snap.workbook = wb;
      snap.sourceBytes = sourceBytes.value;
    }
  }

  function applySnapshot(snapshot: DocSnapshot): void {
    activeDocId.value = snapshot.id;
    workbook.value = snapshot.workbook;
    sourceBytes.value = snapshot.sourceBytes;
    dirty.value = snapshot.dirty;
    selection.value = snapshot.selection ? { ...snapshot.selection } : null;
    showFormulas.value = snapshot.showFormulas;
    zoom.value = snapshot.zoom;
    showGridlines.value = snapshot.showGridlines;
    history = snapshot.history;
    baseline = snapshot.baseline;
    dirtyKeys = snapshot.dirtyKeys;
    dirtyStyles = snapshot.dirtyStyles;
    dirtyDimensions = snapshot.dirtyDimensions;
    dimensionBaseline = snapshot.dimensionBaseline;
    dirtyCellCount.value = dirtyKeys.size;
    dirtyDimensionCount.value = dirtyDimensions.size;
    syncHistory();
    lastError.value = null;
    bumpRender();
  }

  function resetActiveState(): void {
    activeDocId.value = '';
    workbook.value = null;
    sourceBytes.value = null;
    dirty.value = false;
    selection.value = null;
    showFormulas.value = false;
    formatPainter.value = null;
    const tracking = freshTracking();
    baseline = tracking.baseline;
    dirtyKeys = tracking.dirtyKeys;
    dirtyStyles = tracking.dirtyStyles;
    dirtyDimensions = tracking.dirtyDimensions;
    dimensionBaseline = tracking.dimensionBaseline;
    history = new History(500);
    dirtyCellCount.value = 0;
    dirtyDimensionCount.value = 0;
    syncHistory();
    bumpRender();
  }

  function createDocument(wb: WorkbookModel, bytes: Uint8Array | null): void {
    captureActiveSnapshot();
    const id = nextDocId();
    const tracking = freshTracking();
    const snap: DocSnapshot = {
      id,
      workbook: wb,
      sourceBytes: bytes,
      dirty: false,
      selection: null,
      showFormulas: false,
      zoom: 1,
      showGridlines: true,
      history: new History(500),
      ...tracking,
    };
    documents.set(id, snap);
    docTabs.value.push({
      id,
      fileName: wb.fileName,
      filePath: wb.filePath,
      format: wb.format,
      dirty: false,
      isUntitled: !!wb.isUntitled,
    });
    applySnapshot(snap);
  }

  function activateDocument(id: string): void {
    if (!id || id === activeDocId.value) return;
    captureActiveSnapshot();
    const snap = documents.get(id);
    if (!snap) return;
    applySnapshot(snap);
  }

  const switchDocument = activateDocument;

  /** 新建文档的默认文件名：工作簿N.<format>，避开当前已打开的同名标签 */
  function nextNewDocumentName(format: FileFormat = 'xlsx'): string {
    let n = 1;
    while (docTabs.value.some((tab) => tab.fileName === `工作簿${n}.${format}`)) n += 1;
    return `工作簿${n}.${format}`;
  }

  function newDocument(fileName?: string, format: FileFormat = 'xlsx'): void {
    const sheet = createSheet('Sheet1');
    const wb: WorkbookModel = {
      filePath: '',
      fileName: fileName?.trim() || nextNewDocumentName(format),
      format,
      sheets: [sheet],
      activeSheetId: sheet.id,
      lossyFeatures: [],
      removedSheets: [],
      isUntitled: true,
    };
    if (format === 'csv' || format === 'tsv') {
      wb.delimiter = format === 'tsv' ? '\t' : ',';
      wb.encoding = 'utf-8';
      wb.lineEnding = '\n';
      wb.bom = false;
      wb.endsWithNewline = false;
    }
    createDocument(wb, null);
    bumpRender();
  }

  async function openWorkbook(path: string): Promise<void> {
    if (loading.value) return;
    const existing = [...documents.values()].find(
      (doc) => !doc.workbook.isUntitled && doc.workbook.filePath === path,
    );
    if (existing) {
      activateDocument(existing.id);
      recentFiles.value = await addRecent(path);
      return;
    }
    loading.value = true;
    loadingText.value = '正在读取文件…';
    try {
      const loaded = await loadWorkbookFromPath(path);
      createDocument(loaded.workbook, loaded.sourceBytes);
      lastError.value = null;
      recentFiles.value = await addRecent(path);
    } catch (err) {
      lastError.value = err instanceof Error ? err.message : String(err);
      throw err;
    } finally {
      loading.value = false;
      loadingText.value = '';
    }
  }

  function closeDocument(id: string): void {
    const index = docTabs.value.findIndex((tab) => tab.id === id);
    if (index < 0) return;
    const wasActive = id === activeDocId.value;
    documents.delete(id);
    docTabs.value.splice(index, 1);
    if (!wasActive) return;
    if (!docTabs.value.length) {
      resetActiveState();
      return;
    }
    const next = docTabs.value[Math.min(index, docTabs.value.length - 1)];
    const snap = documents.get(next.id);
    if (snap) applySnapshot(snap);
  }

  function closeAllDocuments(): void {
    documents.clear();
    docTabs.value = [];
    resetActiveState();
  }

  const closeWorkbook = closeAllDocuments;

  function isDocumentDirty(id: string): boolean {
    if (id === activeDocId.value) return dirty.value;
    return documents.get(id)?.dirty ?? false;
  }

  function dirtyDocumentIds(): string[] {
    return docTabs.value.map((tab) => tab.id).filter((id) => isDocumentDirty(id));
  }

  /** 恢复备份后：替换当前文档内容，而不是再开一个标签 */
  async function replaceActiveWorkbook(path: string): Promise<void> {
    const loaded = await loadWorkbookFromPath(path);
    const wb = loaded.workbook;
    workbook.value = wb;
    sourceBytes.value = loaded.sourceBytes;
    const tracking = freshTracking();
    baseline = tracking.baseline;
    dirtyKeys = tracking.dirtyKeys;
    dirtyStyles = tracking.dirtyStyles;
    dirtyDimensions = tracking.dirtyDimensions;
    dimensionBaseline = tracking.dimensionBaseline;
    history = new History(500);
    dirty.value = false;
    dirtyCellCount.value = 0;
    dirtyDimensionCount.value = 0;
    selection.value = null;
    showFormulas.value = false;
    syncHistory();
    captureActiveSnapshot();
    bumpRender();
  }

  function sanitizeFileNameBase(raw: string): string {
    const trimmed = raw.trim();
    if (!trimmed) return '文件名不能为空';
    if (/[\\/:*?"<>|]/.test(trimmed)) return '文件名不能包含 \\ / : * ? " < > |';
    return '';
  }

  /** 切换未保存文档的建议格式；分隔符格式需要补齐自己的默认属性 */
  function setSuggestedFormat(wb: WorkbookModel, format: FileFormat): void {
    wb.format = format;
    if (format === 'csv' || format === 'tsv') {
      wb.delimiter = format === 'tsv' ? '\t' : ',';
      wb.encoding = wb.encoding ?? 'utf-8';
      wb.lineEnding = wb.lineEnding ?? '\n';
      wb.bom = wb.bom ?? false;
      wb.endsWithNewline = wb.endsWithNewline ?? false;
    } else {
      wb.encoding = undefined;
      wb.delimiter = undefined;
      wb.lineEnding = undefined;
      wb.bom = undefined;
      wb.endsWithNewline = undefined;
    }
  }

  /** 重命名当前文档：已保存文件同步改磁盘文件名，未保存文档只改名称 */
  async function renameCurrentDocument(rawBase: string): Promise<void> {
    const wb = workbook.value;
    if (!wb) throw new Error('没有打开的文件');
    const currentExt = wb.fileName.includes('.')
      ? wb.fileName.split('.').pop()!.toLowerCase()
      : wb.format;
    let base = rawBase.trim();
    let nextFormat = wb.format as FileFormat;
    // 用户可能连扩展名一起输入：未保存文档采用新扩展名，已保存文件保持原扩展名
    const typed = base.match(/\.([a-zA-Z0-9]+)$/);
    if (typed) {
      const ext = typed[1].toLowerCase();
      if (ext === 'xlsx' || ext === 'xls' || ext === 'csv' || ext === 'tsv') {
        base = base.slice(0, -typed[0].length);
        if (wb.isUntitled || !wb.filePath) {
          nextFormat = ext;
        } else if (ext !== currentExt) {
          throw new Error('已保存文件不能通过重命名修改扩展名，请使用「另存为」转换格式');
        }
      }
    }
    const invalid = sanitizeFileNameBase(base);
    if (invalid) throw new Error(invalid);
    if (wb.isUntitled || !wb.filePath) {
      wb.fileName = `${base}.${nextFormat}`;
      if (wb.format !== nextFormat) setSuggestedFormat(wb, nextFormat);
      syncActiveTab();
      captureActiveSnapshot();
      bumpRender();
      return;
    }
    if (base === wb.fileName.replace(/\.[^.]+$/, '')) return;
    const target = pathJoin(pathDir(wb.filePath), `${base}.${currentExt}`);
    const oldPath = wb.filePath;
    await renameFile(oldPath, target);
    wb.filePath = target;
    wb.fileName = fileNameOf(target);
    syncActiveTab();
    captureActiveSnapshot();
    recentFiles.value = await addRecent(target);
    void removeRecent(oldPath).then((list) => {
      recentFiles.value = list;
    });
    bumpRender();
  }

  function setActiveSheet(id: string): void {
    const wb = workbook.value;
    if (!wb || !wb.sheets.some((s) => s.id === id)) return;
    wb.activeSheetId = id;
    selection.value = null;
    formatPainter.value = null;
    bumpRender();
  }

  function setSelection(sel: Selection | null): void {
    selection.value = sel;
  }

  function uniqueSheetName(wb: WorkbookModel): string {
    for (let i = 1; i < 1000; i += 1) {
      const name = `工作表${i}`;
      if (!wb.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase())) return name;
    }
    return `工作表${Date.now()}`;
  }

  function addSheet(): string | null {
    const wb = workbook.value;
    if (!wb || isDelimited.value) return '该格式不支持多个工作表';
    if (viewActive.value) return '请先清除排序/筛选';
    const name = uniqueSheetName(wb);
    const sheet = createSheet(name);
    sheet.isNew = true;
    const index = wb.sheets.length;
    wb.sheets.push(sheet);
    wb.activeSheetId = sheet.id;
    const action: HistoryAction = {
      label: '新建工作表',
      undo: () => {
        wb.sheets = wb.sheets.filter((s) => s.id !== sheet.id);
        if (wb.activeSheetId === sheet.id) wb.activeSheetId = wb.sheets[0]?.id ?? '';
      },
      redo: () => {
        if (!wb.sheets.some((s) => s.id === sheet.id)) {
          wb.sheets.splice(Math.min(index, wb.sheets.length), 0, sheet);
        }
        wb.activeSheetId = sheet.id;
      },
    };
    history.push(action);
    syncHistory();
    dirty.value = true;
    selection.value = null;
    bumpRender();
    return null;
  }

  function renameSheet(sheetId: string, nextName: string): string | null {
    const wb = workbook.value;
    if (!wb || isDelimited.value) return '该格式不支持重命名工作表';
    if (viewActive.value) return '请先清除排序/筛选';
    const sheet = wb.sheets.find((s) => s.id === sheetId);
    if (!sheet) return '工作表不存在';
    const error = validateSheetName(nextName, wb.sheets.map((s) => s.name), sheet.id, sheet.name);
    if (error) return error;
    const before = sheet.name;
    const after = nextName.trim();
    sheet.name = after;
    const action: HistoryAction = {
      label: '重命名工作表',
      undo: () => {
        sheet.name = before;
      },
      redo: () => {
        sheet.name = after;
      },
    };
    history.push(action);
    syncHistory();
    dirty.value = true;
    bumpRender();
    return null;
  }

  function deleteSheet(sheetId: string): string | null {
    const wb = workbook.value;
    if (!wb || isDelimited.value) return '该格式不支持删除工作表';
    if (viewActive.value) return '请先清除排序/筛选';
    if (wb.sheets.length <= 1) return '至少保留一个工作表';
    const index = wb.sheets.findIndex((s) => s.id === sheetId);
    if (index < 0) return '工作表不存在';
    const sheet = wb.sheets[index];
    if (sheet.protection) return '工作表已保护，请先撤销保护';
    const wasExisting = !sheet.isNew && !!sheet.originalName;
    const removed = { id: sheet.id, name: sheet.originalName || sheet.name, index };

    const removeNow = (): void => {
      wb.sheets = wb.sheets.filter((s) => s.id !== sheet.id);
      if (wasExisting && !wb.removedSheets.some((r) => r.id === sheet.id)) {
        wb.removedSheets.push(removed);
      }
      if (wb.activeSheetId === sheet.id) {
        wb.activeSheetId = wb.sheets[Math.min(index, wb.sheets.length - 1)]?.id ?? '';
      }
    };
    const restoreNow = (): void => {
      if (!wb.sheets.some((s) => s.id === sheet.id)) {
        wb.sheets.splice(Math.min(index, wb.sheets.length), 0, sheet);
      }
      wb.removedSheets = wb.removedSheets.filter((r) => r.id !== sheet.id);
      wb.activeSheetId = sheet.id;
    };

    removeNow();
    const action: HistoryAction = {
      label: '删除工作表',
      undo: restoreNow,
      redo: removeNow,
    };
    history.push(action);
    syncHistory();
    dirty.value = true;
    selection.value = null;
    bumpRender();
    return null;
  }

  function moveOrCopySheet(
    sheetId: string,
    targetIndex: number,
    copy: boolean,
  ): string | null {
    const wb = workbook.value;
    if (!wb || isDelimited.value) return '该格式不支持多工作表';
    if (viewActive.value) return '请先清除排序/筛选';
    const from = wb.sheets.findIndex((s) => s.id === sheetId);
    if (from < 0) return '工作表不存在';
    const source = wb.sheets[from];
    if (source.protection) return '工作表已保护，请先撤销保护';
    const clamped = Math.max(0, Math.min(wb.sheets.length, targetIndex));
    if (!copy) {
      const before = [...wb.sheets];
      wb.sheets = wb.sheets.filter((s) => s.id !== sheetId);
      const adjusted = clamped > from ? clamped - 1 : clamped;
      wb.sheets.splice(adjusted, 0, source);
      wb.sheetListChanged = true;
      const after = [...wb.sheets];
      const action: HistoryAction = {
        label: '移动工作表',
        undo: () => {
          wb.sheets = before;
          wb.sheetListChanged = true;
        },
        redo: () => {
          wb.sheets = after;
          wb.sheetListChanged = true;
        },
      };
      history.push(action);
      syncHistory();
      dirty.value = true;
      bumpRender();
      return null;
    }
    const used = new Set(wb.sheets.map((s) => s.name.toLowerCase()));
    let name = `${source.name} (2)`;
    let n = 2;
    while (used.has(name.toLowerCase())) {
      n += 1;
      name = `${source.name} (${n})`;
    }
    const copySheet = cloneSheet(source);
    copySheet.id = newSheetId();
    copySheet.name = name;
    copySheet.originalName = '';
    copySheet.isNew = true;
    copySheet.structural = false;
    copySheet.mergesChanged = false;
    copySheet.state = 'visible';
    copySheet.stateChanged = false;
    copySheet.protectionChanged = false;
    const index = clamped > from ? clamped : clamped;
    wb.sheets.splice(Math.min(index, wb.sheets.length), 0, copySheet);
    wb.sheetListChanged = true;
    wb.activeSheetId = copySheet.id;
    const action: HistoryAction = {
      label: '复制工作表',
      undo: () => {
        wb.sheets = wb.sheets.filter((s) => s.id !== copySheet.id);
      },
      redo: () => {
        if (!wb.sheets.some((s) => s.id === copySheet.id)) {
          wb.sheets.splice(Math.min(index, wb.sheets.length), 0, copySheet);
        }
        wb.activeSheetId = copySheet.id;
      },
    };
    history.push(action);
    syncHistory();
    dirty.value = true;
    selection.value = null;
    bumpRender();
    return null;
  }

  function setSheetState(sheetId: string, state: SheetState): string | null {
    const wb = workbook.value;
    if (!wb) return '没有打开的文件';
    const sheet = wb.sheets.find((s) => s.id === sheetId);
    if (!sheet) return '工作表不存在';
    if (isDelimited.value) return 'CSV / TSV 不支持隐藏工作表';
    if (sheet.protection) return '工作表已保护，请先撤销保护';
    if (state !== 'visible') {
      const visible = wb.sheets.filter((s) => s.id !== sheetId && (s.state ?? 'visible') === 'visible');
      if (!visible.length) return '至少保留一个可见工作表';
    }
    const before = sheet.state ?? 'visible';
    if (before === state) return null;
    sheet.state = state;
    sheet.stateChanged = true;
    if (state !== 'visible' && wb.activeSheetId === sheetId) {
      const nextVisible = wb.sheets.find((s) => (s.state ?? 'visible') === 'visible');
      if (nextVisible) wb.activeSheetId = nextVisible.id;
      selection.value = null;
    }
    dirty.value = true;
    recalcDirty();
    bumpRender();
    return null;
  }

  function hideSheet(sheetId: string): string | null {
    return setSheetState(sheetId, 'hidden');
  }

  function unhideSheet(sheetId: string): string | null {
    return setSheetState(sheetId, 'visible');
  }

  function visibleSheets(): SheetModel[] {
    const wb = workbook.value;
    if (!wb) return [];
    return wb.sheets.filter((s) => (s.state ?? 'visible') === 'visible');
  }

  async function protectSheet(
    sheetId: string,
    password: string,
    options: Record<string, unknown> = {},
  ): Promise<string | null> {
    const wb = workbook.value;
    const sheet = wb?.sheets.find((s) => s.id === sheetId);
    if (!wb || !sheet) return '工作表不存在';
    if (isDelimited.value) return 'CSV / TSV 不支持工作表保护';
    const raw = password ? await hashSheetPassword(password) : { sheet: true };
    sheet.protection = { sheet: true, raw: raw as Record<string, unknown>, options };
    sheet.protectionChanged = true;
    dirty.value = true;
    recalcDirty();
    bumpRender();
    return null;
  }

  async function unprotectSheet(sheetId: string, password: string): Promise<string | null> {
    const wb = workbook.value;
    const sheet = wb?.sheets.find((s) => s.id === sheetId);
    if (!wb || !sheet || !sheet.protection) return '工作表未保护';
    const raw = sheet.protection.raw as Record<string, unknown> | undefined;
    const hasPassword = !!raw && !!raw.hashValue;
    if (hasPassword) {
      const ok = await verifySheetPassword(raw, password);
      if (!ok) return '密码不正确';
    }
    sheet.protection = null;
    sheet.protectionChanged = true;
    dirty.value = true;
    recalcDirty();
    bumpRender();
    return null;
  }

  function refreshSheetView(sheet: SheetModel): void {
    sheet.view.viewRows = computeViewRows(sheet);
  }

  function applySort(col: number, dir: SortDir, headerRows: number): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.sort = { col, dir };
    sheet.view.headerRows = headerRows;
    refreshSheetView(sheet);
    bumpRender();
  }

  function setHeaderRows(headerRows: number): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.headerRows = headerRows;
    if (hasActiveView(sheet.view)) refreshSheetView(sheet);
    bumpRender();
  }

  function toggleHeaderRows(on: boolean): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    setHeaderRows(on ? Math.max(1, detectHeaderRows(sheet)) : 0);
  }

  function setFilters(filters: FilterCond[]): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.filters = filters;
    refreshSheetView(sheet);
    bumpRender();
  }

  function addFilter(cond: FilterCond): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    const exists = sheet.view.filters.some(
      (f) => f.col === cond.col && f.op === cond.op && f.value === cond.value,
    );
    if (!exists) sheet.view.filters.push(cond);
    refreshSheetView(sheet);
    bumpRender();
  }

  function removeFilter(index: number): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.filters.splice(index, 1);
    refreshSheetView(sheet);
    bumpRender();
  }

  function updateFilter(index: number, cond: FilterCond): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    if (index < 0 || index >= sheet.view.filters.length) return;
    sheet.view.filters[index] = cond;
    refreshSheetView(sheet);
    bumpRender();
  }

  function clearSort(): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.sort = undefined;
    if (hasActiveView(sheet.view)) refreshSheetView(sheet);
    else sheet.view.viewRows = null;
    bumpRender();
  }

  function clearView(): void {
    const sheet = activeSheet.value;
    if (!sheet) return;
    sheet.view.sort = undefined;
    sheet.view.filters = [];
    sheet.view.viewRows = null;
    bumpRender();
  }

  function quickFilterBySelection(): boolean {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return false;
    const modelRow = modelRowAt(sheet, sel.y1);
    const cell = modelRow >= 0 ? getCell(sheet, modelRow, sel.x1) : null;
    const text = cellText(cell);
    const cond: FilterCond = {
      col: sel.x1,
      op: text === '' ? 'empty' : 'eq',
      value: text,
    };
    addFilter(cond);
    return true;
  }

  function toggleFormulas(): void {
    showFormulas.value = !showFormulas.value;
    bumpRender();
  }

  function toggleGridlines(): void {
    showGridlines.value = !showGridlines.value;
  }

  function setZoom(value: number): void {
    if (!Number.isFinite(value)) return;
    zoom.value = Math.round(Math.min(2, Math.max(0.5, value)) * 100) / 100;
  }

  function zoomIn(): void {
    setZoom(ZOOM_STEPS.find((step) => step > zoom.value + 0.001) ?? 2);
  }

  function zoomOut(): void {
    setZoom([...ZOOM_STEPS].reverse().find((step) => step < zoom.value - 0.001) ?? 0.5);
  }

  function resetZoom(): void {
    setZoom(1);
  }

  function openDialog(kind: DialogKind, payload?: Record<string, unknown>): void {
    const seq = (dialogRequest.value?.seq ?? 0) + 1;
    dialogRequest.value = { kind, seq, payload };
    if (kind === 'format-cells') formatDialogSeq.value = seq;
  }

  function closeDialog(): void {
    dialogRequest.value = null;
  }

  function openFormatDialog(): void {
    if (!workbook.value) return;
    openDialog('format-cells');
  }

  /* ------------------------------------------------------------------ */
  /* 样式                                                                */
  /* ------------------------------------------------------------------ */

  function collectSelectionEntries(
    transform: (cell: CellModel | null) => CellModel | null,
    label: string,
    allowBlank = true,
  ): CellChangeEntry[] {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return [];
    const rect = selectionRect(sel);
    const total = (rect.bottom - rect.top + 1) * (rect.right - rect.left + 1);
    const blankLimit = total <= 5000 && allowBlank;
    const entries: CellChangeEntry[] = [];
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      if (modelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        const before = getCell(sheet, modelRow, col);
        if (!before && !blankLimit) continue;
        const after = transform(cloneCell(before));
        if (cellsEqual(before, after)) continue;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      }
    }
    void label;
    return entries;
  }

  function applySelectionTransform(
    transform: (cell: CellModel | null) => CellModel | null,
    label: string,
  ): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    if (!selection.value) return '请先选择单元格';
    const entries = collectSelectionEntries(transform, label);
    if (!entries.length) return null;
    commitEntries(entries, label);
    return null;
  }

  function withStyle(
    cell: CellModel | null,
    mutate: (style: CellStyle) => CellStyle | undefined,
  ): CellModel | null {
    const style = mutate(cloneStyle(cell?.s) ?? {});
    const clean = style && Object.keys(style).length ? style : undefined;
    if (cell) return { ...cell, s: clean };
    return clean ? { v: null, t: 's', w: '', s: clean } : null;
  }

  function toggleStyleFacet(facet: 'bold' | 'italic' | 'underline' | 'strike'): void {
    const current = activeStyle.value[facet];
    applySelectionTransform(
      (cell) =>
        withStyle(cell, (style) => {
          if (current) delete style[facet];
          else style[facet] = true;
          return style;
        }),
      current ? `取消${facetLabel(facet)}` : `设置${facetLabel(facet)}`,
    );
  }

  function facetLabel(facet: string): string {
    const map: Record<string, string> = {
      bold: '加粗',
      italic: '斜体',
      underline: '下划线',
      strike: '删除线',
      fontSize: '字号',
      fontName: '字体',
      color: '字体颜色',
      fill: '填充颜色',
      align: '对齐',
      valign: '垂直对齐',
      wrap: '自动换行',
      border: '边框',
    };
    return map[facet] ?? facet;
  }

  function setFontSize(size: number): void {
    const value = Math.min(96, Math.max(6, Math.round(size)));
    applySelectionTransform(
      (cell) => withStyle(cell, (style) => ({ ...style, fontSize: value })),
      '设置字号',
    );
  }

  function adjustFontSize(delta: number): void {
    setFontSize(activeStyle.value.fontSize + delta);
  }

  function setFontName(name: string): void {
    const value = name.trim();
    if (!value) return;
    applySelectionTransform(
      (cell) => withStyle(cell, (style) => ({ ...style, fontName: value })),
      '设置字体',
    );
  }

  function setFontColor(color: string): void {
    applySelectionTransform(
      (cell) =>
        withStyle(cell, (style) => {
          if (!color) delete style.color;
          else style.color = color;
          return style;
        }),
      '设置字体颜色',
    );
  }

  function setFillColor(color: string): void {
    applySelectionTransform(
      (cell) =>
        withStyle(cell, (style) => {
          if (!color) delete style.fill;
          else style.fill = color;
          return style;
        }),
      '设置填充颜色',
    );
  }

  function setSelectionAlignment(input: {
    horizontal?: 'general' | 'left' | 'center' | 'right';
    vertical?: 'general' | 'top' | 'middle' | 'bottom';
  }): string | null {
    if (input.horizontal === undefined && input.vertical === undefined) return null;
    return applySelectionTransform(
      (cell) =>
        withStyle(cell, (style) => {
          if (input.horizontal !== undefined) {
            if (input.horizontal === 'general') delete style.align;
            else style.align = input.horizontal;
          }
          if (input.vertical !== undefined) {
            if (input.vertical === 'general') delete style.valign;
            else style.valign = input.vertical;
          }
          return style;
        }),
      '设置对齐方式',
    );
  }

  function toggleWrapStyle(): void {
    const next = !wrapActive.value;
    applySelectionTransform(
      (cell) =>
        withStyle(cell, (style) => {
          if (next) style.wrap = true;
          else delete style.wrap;
          return style;
        }),
      next ? '开启自动换行' : '关闭自动换行',
    );
  }

  function toggleWrap(): void {
    toggleWrapStyle();
  }

  type BorderPreset =
    | 'none'
    | 'all'
    | 'outer'
    | 'top'
    | 'bottom'
    | 'left'
    | 'right'
    | 'thick-outline';

  function setBorders(preset: BorderPreset): void {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return;
    const rect = selectionRect(sel);
    applySelectionTransform((cell) => {
      const current = cloneStyle(cell?.s) ?? {};
      if (preset === 'none') {
        delete current.border;
        return cell ? { ...cell, s: Object.keys(current).length ? current : undefined } : null;
      }
      const borders: CellBorders = { ...(current.border ?? {}) };
      const side = (line: 'thin' | 'medium'): BorderSide => ({ style: line, color: '#9ca3af' });
      const line: 'thin' | 'medium' = preset === 'thick-outline' ? 'medium' : 'thin';
      if (preset === 'all') Object.assign(borders, unitBorders());
      if (preset === 'outer' || preset === 'thick-outline') {
        if (rect.top === rect.top) {
          // 依赖单元格在选区中的位置，稍后由循环后处理覆盖
        }
      }
      if (preset === 'top') borders.top = side(line);
      if (preset === 'bottom') borders.bottom = side(line);
      if (preset === 'left') borders.left = side(line);
      if (preset === 'right') borders.right = side(line);
      current.border = borders;
      return cell ? { ...cell, s: current } : { v: null, t: 's', w: '', s: current };
    }, '设置边框');
    // outer 预设需要知道每个单元格的位置，单独再执行一次精确设置
    if (preset === 'outer' || preset === 'thick-outline') {
      const line: 'thin' | 'medium' = preset === 'thick-outline' ? 'medium' : 'thin';
      const entries: CellChangeEntry[] = [];
      for (let y = rect.top; y <= rect.bottom; y += 1) {
        const modelRow = modelRowAt(sheet, y);
        if (modelRow < 0) continue;
        for (let col = rect.left; col <= rect.right; col += 1) {
          const before = getCell(sheet, modelRow, col);
          const style = cloneStyle(before?.s) ?? {};
          const borders: CellBorders = { ...(style.border ?? {}) };
          const side: BorderSide = { style: line, color: '#9ca3af' };
          if (y === rect.top) borders.top = side;
          if (y === rect.bottom) borders.bottom = side;
          if (col === rect.left) borders.left = side;
          if (col === rect.right) borders.right = side;
          style.border = borders;
          const after: CellModel = before
            ? { ...before, s: style }
            : { v: null, t: 's', w: '', s: style };
          if (cellsEqual(before, after)) continue;
          entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
        }
      }
      if (entries.length) commitEntries(entries, '设置边框');
    }
  }

  function clearSelectionContent(): string | null {
    return applySelectionTransform((cell) => {
      if (!cell) return null;
      if (!cell.s && !cell.z) return null;
      return { v: null, t: 's', w: '', s: cell.s, z: cell.z };
    }, '清除内容');
  }

  function clearSelectionFormats(): string | null {
    return applySelectionTransform((cell) => {
      if (!cell || (!cell.s && !cell.z)) return cell;
      const after: CellModel = { ...cell };
      delete after.s;
      delete after.z;
      after.w = displayTextFor(after);
      if (after.v == null && !after.f && !after.w) return null;
      return after;
    }, '清除格式');
  }

  function clearSelectionAll(): string | null {
    return applySelectionTransform((cell) => {
      if (!cell) return null;
      if (cell.s || cell.z) return { v: null, t: 's', w: '', s: cell.s, z: cell.z };
      return null;
    }, '清除全部');
  }

  function isFormatPainterActive(): boolean {
    return !!formatPainter.value;
  }

  function startFormatPainter(): void {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return;
    const cell = getCell(sheet, modelRowAt(sheet, sel.y1), sel.x1);
    formatPainter.value = {
      s: cloneStyle(cell?.s),
      z: cell?.z,
    };
    bumpRender();
  }

  function cancelFormatPainter(): void {
    if (!formatPainter.value) return;
    formatPainter.value = null;
    bumpRender();
  }

  function applyFormatPainter(): string | null {
    const source = formatPainter.value;
    if (!source) return null;
    const result = applySelectionTransform((cell) => {
      const style = cloneStyle(source.s);
      if (cell) {
        return { ...cell, s: style, z: source.z };
      }
      if (!style && !source.z) return null;
      return { v: null, t: 's', w: '', s: style, z: source.z };
    }, '应用格式刷');
    formatPainter.value = null;
    bumpRender();
    return result;
  }

  /**
   * 设置当前选区的数字格式。
   * @param code Excel 数字格式代码（'General' 清除格式，'@' 文本）
   */
  function setSelectionNumberFormat(
    code: string,
    opts: { convertToText?: boolean; convertToNumber?: boolean; label?: string } = {},
  ): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const next = code.trim();
    if (!next) return '格式代码不能为空';
    if (next !== '@' && next !== 'General' && !isValidNumberFormat(next)) {
      return '格式代码无效，请检查后重试';
    }
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择要设置格式的单元格';
    const rect = selectionRect(sel);
    const total = (rect.bottom - rect.top + 1) * (rect.right - rect.left + 1);
    const allowBlank = total <= 5000;
    const entries: CellChangeEntry[] = [];
    let skippedBlank = 0;
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      if (modelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        const before = getCell(sheet, modelRow, col);
        if (!before && !allowBlank) {
          skippedBlank += 1;
          continue;
        }
        const after = applyNumberFormat(before, next, opts);
        if (cellsEqual(before, after)) continue;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      }
    }
    if (!entries.length) {
      return skippedBlank > 0 ? '选区过大，请缩小范围后重试' : null;
    }
    commitEntries(entries, opts.label ?? '设置单元格格式');
    return skippedBlank > 0 ? '选区过大，仅对已有内容的单元格应用了格式' : null;
  }

  function adjustSelectionDecimals(delta: number): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择单元格';
    const rect = selectionRect(sel);
    const entries: CellChangeEntry[] = [];
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      if (modelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        const before = getCell(sheet, modelRow, col);
        const code = adjustDecimals(before?.z, delta);
        const after = applyNumberFormat(before, code);
        if (cellsEqual(before, after)) continue;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      }
    }
    if (entries.length) commitEntries(entries, delta > 0 ? '增加小数位' : '减少小数位');
    return null;
  }

  /* ------------------------------------------------------------------ */
  /* 剪贴板与粘贴                                                        */
  /* ------------------------------------------------------------------ */

  function selectedMatrix(): { matrix: Array<Array<CellModel | null>>; sheet: SheetModel; row: number; col: number } | null {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return null;
    const rect = selectionRect(sel);
    const matrix: Array<Array<CellModel | null>> = [];
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      const row: Array<CellModel | null> = [];
      for (let col = rect.left; col <= rect.right; col += 1) {
        row.push(modelRow >= 0 ? cloneCell(getCell(sheet, modelRow, col)) : null);
      }
      matrix.push(row);
    }
    const anchorRow = modelRowAt(sheet, rect.top);
    return {
      matrix,
      sheet,
      row: anchorRow >= 0 ? anchorRow : 0,
      col: rect.left,
    };
  }

  function copySelection(cut = false): string | null {
    const selected = selectedMatrix();
    if (!selected) return '请先选择要复制的单元格';
    const text = serializeCellsToTsv(selected.matrix as CellModel[][]);
    clip = {
      matrix: selected.matrix,
      cut,
      sourceSheetId: selected.sheet.id,
      sourceRow: selected.row,
      sourceCol: selected.col,
      text,
    };
    clipboardState.value = { hasData: true, cut, text };
    return null;
  }

  function cutSelection(): string | null {
    return copySelection(true);
  }

  async function writeClipboardText(text: string): Promise<void> {
    try {
      if (navigator.clipboard?.writeText) await navigator.clipboard.writeText(text);
    } catch {
      // 浏览器/权限限制时忽略；内部剪贴板仍可粘贴
    }
  }

  function readClipboardText(): string | null {
    return clip?.text ?? null;
  }

  function pasteMatrixInternal(
    matrix: Array<Array<CellModel | null>>,
    source: { sheetId: string; row: number; col: number } | null,
    label: string,
    cut = false,
  ): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择粘贴位置';
    const rect = selectionRect(sel);
    const targetViewRow = rect.top;
    const targetModelRow = modelRowAt(sheet, targetViewRow);
    if (targetModelRow < 0) return '粘贴位置无效';
    const targetCol = rect.left;
    const entries = new Map<string, CellChangeEntry>();

    matrix.forEach((row, dr) => {
      const modelRow = modelRowAt(sheet, targetViewRow + dr);
      if (modelRow < 0) return;
      row.forEach((sourceCell, dc) => {
        const col = targetCol + dc;
        const before = getCell(sheet, modelRow, col);
        let after: CellModel | null = sourceCell ? cloneCell(sourceCell) : null;
        if (after?.f && source) {
          after = {
            ...after,
            f: offsetFormula(
              after.f,
              targetModelRow - source.row + dr,
              targetCol - source.col + dc,
            ),
          };
        }
        if (cellsEqual(before, after)) return;
        entries.set(keyOf(sheet.id, modelRow, col), {
          sheetId: sheet.id,
          row: modelRow,
          col,
          before,
          after,
        });
      });
    });

    if (cut && source) {
      const sourceSheet = workbook.value?.sheets.find((s) => s.id === source.sheetId);
      if (sourceSheet) {
        matrix.forEach((row, dr) => {
          row.forEach((_, dc) => {
            const rowIndex = source.row + dr;
            const col = source.col + dc;
            const key = keyOf(sourceSheet.id, rowIndex, col);
            if (entries.has(key)) return;
            const before = getCell(sourceSheet, rowIndex, col);
            if (!before) return;
            const after: CellModel | null = before.s || before.z
              ? { v: null, t: 's', w: '', s: before.s, z: before.z }
              : null;
            if (cellsEqual(before, after)) return;
            entries.set(key, { sheetId: sourceSheet.id, row: rowIndex, col, before, after });
          });
        });
      }
    }

    if (!entries.size) return null;
    commitEntries([...entries.values()], label);
    return null;
  }

  function pasteInternal(): string | null {
    if (!clip) return '剪贴板为空';
    const cut = clip.cut;
    const source = { sheetId: clip.sourceSheetId, row: clip.sourceRow, col: clip.sourceCol };
    const result = pasteMatrixInternal(clip.matrix, source, cut ? '剪切粘贴' : '粘贴', cut);
    if (!result) {
      if (cut) {
        clip = { ...clip, cut: false };
        clipboardState.value = { ...clipboardState.value, cut: false };
      }
    }
    return result;
  }

  function pasteText(text: string): string | null {
    const rows = parseClipboardText(text);
    if (!rows.length) return null;
    const wb = workbook.value;
    if (!wb) return '没有打开的文件';
    // 按当前目标单元格类型解析文本；以 = 开头的内容按公式处理（CSV/TSV 与文本格式除外）
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择粘贴位置';
    const baseRow = modelRowAt(sheet, selectionRect(sel).top);
    const baseCol = selectionRect(sel).left;
    const matrix = rows.map((row, dr) =>
      row.map((cell, dc) => {
        const before = baseRow >= 0 ? getCell(sheet, baseRow + dr, baseCol + dc) : null;
        const raw = String(cell.v ?? '');
        return isFormulaInput(raw, before)
          ? formulaInputCell(raw, before)
          : coerceInput(raw, before, wb.format);
      }),
    );
    return pasteMatrixInternal(matrix, null, '粘贴');
  }

  function pasteSpecial(options: PasteSpecialOptions): string | null {
    if (!clip) return '剪贴板为空';
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择粘贴位置';
    const guard = requireEditable();
    if (guard) return guard;
    let matrix = clip.matrix.map((row) => row.map((cell) => cloneCell(cell)));
    if (options.transpose) {
      const rows = matrix.length;
      const cols = Math.max(...matrix.map((row) => row.length), 0);
      const out: Array<Array<CellModel | null>> = [];
      for (let c = 0; c < cols; c += 1) {
        const row: Array<CellModel | null> = [];
        for (let r = 0; r < rows; r += 1) row.push(matrix[r]?.[c] ?? null);
        out.push(row);
      }
      matrix = out;
    }
    const rect = selectionRect(sel);
    const targetViewRow = rect.top;
    const targetModelRow = modelRowAt(sheet, targetViewRow);
    if (targetModelRow < 0) return '粘贴位置无效';
    const targetCol = rect.left;
    const entries: CellChangeEntry[] = [];

    const applyOperation = (before: CellModel | null, value: number): number => {
      const current = before?.t === 'n' && typeof before.v === 'number' ? before.v : 0;
      switch (options.operation ?? 'none') {
        case 'add': return current + value;
        case 'subtract': return current - value;
        case 'multiply': return current * value;
        case 'divide': return value === 0 ? Number.NaN : current / value;
        default: return value;
      }
    };

    matrix.forEach((row, dr) => {
      const modelRow = modelRowAt(sheet, targetViewRow + dr);
      if (modelRow < 0) return;
      row.forEach((sourceCell, dc) => {
        if (!sourceCell) return;
        if (options.skipBlanks && sourceCell.v == null && !sourceCell.f) return;
        const col = targetCol + dc;
        const before = getCell(sheet, modelRow, col);
        let after: CellModel | null;
        const offsetF = sourceCell.f
          ? offsetFormula(
              sourceCell.f,
              targetModelRow - clip!.sourceRow + dr,
              targetCol - clip!.sourceCol + dc,
            )
          : undefined;
        switch (options.mode) {
          case 'values':
          case 'values-and-formats':
            after = {
              v: sourceCell.v,
              t: sourceCell.t,
              w: sourceCell.w,
              ...(options.mode === 'values-and-formats' ? { s: cloneStyle(sourceCell.s), z: sourceCell.z } : {}),
            };
            break;
          case 'formats':
            after = before
              ? { ...before, s: cloneStyle(sourceCell.s), z: sourceCell.z }
              : cloneStyle(sourceCell.s) || sourceCell.z
                ? { v: null, t: 's', w: '', s: cloneStyle(sourceCell.s), z: sourceCell.z }
                : null;
            break;
          case 'formulas':
            after = before
              ? { ...before, f: offsetF, t: 'n' }
              : { v: null, t: 'n', f: offsetF };
            break;
          case 'formulas-and-formats':
            after = before
              ? { ...before, f: offsetF, s: cloneStyle(sourceCell.s), z: sourceCell.z }
              : { v: null, t: 'n', f: offsetF, s: cloneStyle(sourceCell.s), z: sourceCell.z };
            break;
          default:
            after = cloneCell(sourceCell);
            if (after?.f && offsetF) after.f = offsetF;
        }
        if (options.operation && options.operation !== 'none' && after) {
          const numeric = sourceCell.t === 'n' && typeof sourceCell.v === 'number' ? sourceCell.v : null;
          if (numeric != null) {
            const result = applyOperation(before, numeric);
            if (Number.isFinite(result)) {
              after = { ...after, v: result, t: 'n', w: String(result), f: undefined };
            }
          }
        }
        if (cellsEqual(before, after)) return;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      });
    });
    if (!entries.length) return null;
    commitEntries(entries, '选择性粘贴');
    return null;
  }

  /** 公式栏提交：默认修改选区左上角单元格，也可显式指定开始编辑时的坐标 */
  function commitCellText(text: string, viewRow?: number, viewCol?: number): void {
    const sheet = activeSheet.value;
    const sel = selection.value;
    const row = viewRow ?? sel?.y1;
    const col = viewCol ?? sel?.x1;
    if (!sheet || row == null || col == null) return;
    applyGridChanges([{ row, col, value: text }]);
    bumpRender();
  }

  function commitSelectionText(text: string): void {
    commitCellText(text);
  }

  /** 名称框跳转；支持 A1、A1:C3、B:B、B:D、2:5、全选 */
  function focusAddress(input: string): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return null;
    const parsed = parseSelectionInput(input, sheet);
    if (!parsed) return '请输入有效的单元格地址，例如 B12';
    if (parsed.error) return parsed.error;
    const target = parsed.selection;
    const rows = sheet.view.viewRows ? sheet.view.viewRows.length : Math.max(1, sheet.maxRow + 1);
    const cols = Math.max(1, sheet.maxCol + 1);
    if (target.x2 >= cols || target.y2 >= rows || target.x1 < 0 || target.y1 < 0) {
      return '地址超出当前表格范围';
    }
    selection.value = target;
    pendingFocus.value = {
      row: Math.min(target.y1, target.y2),
      col: Math.min(target.x1, target.x2),
      seq: (pendingFocus.value?.seq ?? 0) + 1,
      kind: target.kind,
      selection: target,
    };
    bumpRender();
    return null;
  }

  function focusSelection(x: number, y: number, kind: Selection['kind'] = 'cell'): void {
    selection.value = { x1: x, y1: y, x2: x, y2: y, kind };
    pendingFocus.value = {
      row: y,
      col: x,
      seq: (pendingFocus.value?.seq ?? 0) + 1,
      kind,
    };
  }

  function finishStructural(sheet: SheetModel): void {
    const wb = workbook.value;
    if (!wb) return;
    sheet.structural = true;
    clearSheetTracking(sheet.id);
    // 插入/删除会平移公式引用，立即刷新受影响公式的缓存值；保存时 Excel 仍会重算
    for (const change of recalculateWorkbook(wb)) {
      const target = wb.sheets.find((item) => item.id === change.sheetId);
      if (target) setCellRaw(target, change.row, change.col, change.after);
    }
    dirty.value = true;
    selection.value = clampSelectionToSheet(sheet, selection.value);
    bumpRender();
  }

  /** 结构操作后保留原选区，只把超出新表格范围的坐标夹回边界内 */
  function clampSelectionToSheet(sheet: SheetModel, sel: Selection | null): Selection | null {
    if (!sel) return null;
    const maxCol = Math.max(0, sheet.maxCol);
    const maxRow = Math.max(0, sheet.maxRow);
    const clamp = (value: number, max: number): number =>
      Math.min(max, Math.max(0, Math.round(value)));
    const x1 = clamp(Math.min(sel.x1, sel.x2), maxCol);
    const x2 = clamp(Math.max(sel.x1, sel.x2), maxCol);
    const y1 = clamp(Math.min(sel.y1, sel.y2), maxRow);
    const y2 = clamp(Math.max(sel.y1, sel.y2), maxRow);
    return { ...sel, x1, y1, x2, y2 };
  }

  function insertRowAt(
    at: number | undefined,
    where: 'above' | 'below',
    countInput?: number,
  ): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    const sel = selection.value;
    let index = at ?? 0;
    let count = 1;
    if (at == null && sel) {
      const rect = selectionRect(sel);
      // 整列/全表选择时不要按“所有行”插入；只有整行选择才按选中行数插入
      count = sel.kind === 'column' || sel.kind === 'all' ? 1 : rect.bottom - rect.top + 1;
      index = where === 'above' ? rect.top : rect.bottom + 1;
    } else if (at == null) {
      index = 0;
    } else {
      index = where === 'above' ? at : at + 1;
    }
    if (countInput != null) count = Math.max(1, Math.min(1000, Math.round(countInput)));
    const op = insertRows(sheet, index, count);
    if (!op) return null;
    const action: HistoryAction = {
      label: op.label,
      undo: () => {
        op.undo();
        finishStructural(sheet);
      },
      redo: () => {
        op.redo();
        finishStructural(sheet);
      },
    };
    history.push(action);
    syncHistory();
    finishStructural(sheet);
    return null;
  }

  function deleteRowAt(at: number | undefined, countInput?: number): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    const sel = selection.value;
    let index = at ?? 0;
    let count = 1;
    if (at == null && sel) {
      const rect = selectionRect(sel);
      // 整行/全表选择时只删所点行，避免误删整张表
      index = rect.top;
      count = sel.kind === 'row' ? rect.bottom - rect.top + 1 : 1;
    }
    if (countInput != null) count = Math.max(1, Math.min(1000, Math.round(countInput)));
    const op = deleteRows(sheet, index, count);
    if (op) {
      const action: HistoryAction = {
        label: op.label,
        undo: () => {
          op.undo();
          finishStructural(sheet);
        },
        redo: () => {
          op.redo();
          finishStructural(sheet);
        },
      };
      history.push(action);
      syncHistory();
      finishStructural(sheet);
    }
    return null;
  }

  function insertColAt(
    at: number | undefined,
    where: 'left' | 'right',
    countInput?: number,
  ): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    const sel = selection.value;
    let index = at ?? 0;
    let count = 1;
    if (at == null && sel) {
      const rect = selectionRect(sel);
      // 整行/全表选择时不要按“所有列”插入；只有整列选择才按选中列数插入
      count = sel.kind === 'row' || sel.kind === 'all' ? 1 : rect.right - rect.left + 1;
      index = where === 'left' ? rect.left : rect.right + 1;
    } else if (at == null) {
      index = 0;
    } else {
      index = where === 'left' ? at : at + 1;
    }
    if (countInput != null) count = Math.max(1, Math.min(1000, Math.round(countInput)));
    const op = insertCols(sheet, index, count);
    if (!op) return null;
    const action: HistoryAction = {
      label: op.label,
      undo: () => {
        op.undo();
        finishStructural(sheet);
      },
      redo: () => {
        op.redo();
        finishStructural(sheet);
      },
    };
    history.push(action);
    syncHistory();
    finishStructural(sheet);
    return null;
  }

  function deleteColAt(at: number | undefined, countInput?: number): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    const sel = selection.value;
    let index = at ?? 0;
    let count = 1;
    if (at == null && sel) {
      const rect = selectionRect(sel);
      // 整行/全表选择时只删所点列，避免误删整张表
      index = rect.left;
      count = sel.kind === 'column' ? rect.right - rect.left + 1 : 1;
    }
    if (countInput != null) count = Math.max(1, Math.min(1000, Math.round(countInput)));
    const op = deleteCols(sheet, index, count);
    if (op) {
      const action: HistoryAction = {
        label: op.label,
        undo: () => {
          op.undo();
          finishStructural(sheet);
        },
        redo: () => {
          op.redo();
          finishStructural(sheet);
        },
      };
      history.push(action);
      syncHistory();
      finishStructural(sheet);
    }
    return null;
  }

  function mergeSelection(): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    if (isDelimited.value) return 'CSV / TSV 不支持合并单元格';
    const range = selectionModelRange();
    if (!range) return '请先选择要合并的单元格';
    const area = (range.bottom - range.top + 1) * (range.right - range.left + 1);
    if (area <= 1) return '请选择至少两个单元格';
    if (mergesInRange(sheet, range).length) return '选区内已有合并单元格，请先拆分';
    const op = mergeCellsRange(sheet, range);
    if (!op) return null;
    history.push(op);
    syncHistory();
    recalcDirty();
    bumpRender();
    return null;
  }

  function insertCellsAt(shift: 'right' | 'down', countInput?: number): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    if (isDelimited.value) return 'CSV / TSV 不支持插入单元格';
    const base = selectionModelRange();
    if (!base) return '请先选择要插入的位置';
    const range = { ...base };
    const count = countInput == null ? 1 : Math.max(1, Math.min(1000, Math.round(countInput)));
    if (shift === 'down') range.bottom = Math.max(range.bottom, range.top + count - 1);
    else range.right = Math.max(range.right, range.left + count - 1);
    if (mergesInRange(sheet, range).length) return '选区包含合并单元格，请先拆分';
    const op = insertCells(sheet, range, shift);
    if (!op) return '插入单元格失败';
    history.push(op);
    syncHistory();
    finishStructural(sheet);
    return null;
  }

  function deleteCellsAt(shift: 'up' | 'left', countInput?: number): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    if (isDelimited.value) return 'CSV / TSV 不支持删除单元格';
    const base = selectionModelRange();
    if (!base) return '请先选择要删除的单元格';
    const range = { ...base };
    const count = countInput == null ? 1 : Math.max(1, Math.min(1000, Math.round(countInput)));
    if (shift === 'up') range.bottom = Math.max(range.bottom, range.top + count - 1);
    else range.right = Math.max(range.right, range.left + count - 1);
    if (mergesInRange(sheet, range).length) return '选区包含合并单元格，请先拆分';
    const op = deleteCells(sheet, range, shift);
    if (!op) return '删除单元格失败';
    history.push(op);
    syncHistory();
    finishStructural(sheet);
    return null;
  }

  function splitSelection(): string | null {
    const sheet = activeSheet.value;
    if (!sheet) return '没有打开的文件';
    if (sheet.protection) return '工作表已保护，请先撤销工作表保护';
    if (viewActive.value) return '请先清除排序/筛选';
    if (isDelimited.value) return 'CSV / TSV 不支持合并单元格';
    const range = selectionModelRange();
    if (!range) return '请先选择要拆分的单元格';
    const op = unmergeCellsRange(sheet, range);
    if (!op) return '选区内没有合并的单元格';
    history.push(op);
    syncHistory();
    recalcDirty();
    bumpRender();
    return null;
  }

  /* ------------------------------------------------------------------ */
  /* 编辑增强：自动求和、填充                                             */
  /* ------------------------------------------------------------------ */

  function autoSum(): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择要放置求和结果的单元格';
    const rect = selectionRect(sel);
    const modelRow = modelRowAt(sheet, rect.top);
    if (modelRow < 0) return '当前单元格无效';
    const col = rect.left;
    const isNumeric = (cell: CellModel | null): boolean =>
      !!cell && cell.t === 'n' && typeof cell.v === 'number';
    const above: CellModel[] = [];
    for (let r = modelRow - 1; r >= 0; r -= 1) {
      const cell = getCell(sheet, r, col);
      if (!isNumeric(cell)) break;
      above.unshift(cell!);
    }
    let cells = above;
    let axis: 'col' | 'row' = 'col';
    if (!cells.length) {
      const left: CellModel[] = [];
      for (let c = col - 1; c >= 0; c -= 1) {
        const cell = getCell(sheet, modelRow, c);
        if (!isNumeric(cell)) break;
        left.unshift(cell!);
      }
      cells = left;
      axis = 'row';
    }
    if (!cells.length) return '未找到上方或左侧的连续数值';
    const start = axis === 'col' ? modelRow - cells.length : col - cells.length;
    const end = axis === 'col' ? modelRow - 1 : col - 1;
    const ref =
      axis === 'col'
        ? `${columnName(col)}${start + 1}:${columnName(col)}${end + 1}`
        : `${columnName(start)}${modelRow + 1}:${columnName(end)}${modelRow + 1}`;
    const before = getCell(sheet, modelRow, col);
    const after: CellModel = { v: null, t: 'n', w: '', f: `SUM(${ref})`, s: before?.s, z: before?.z };
    commitEntries([{ sheetId: sheet.id, row: modelRow, col, before, after }], '自动求和');
    return null;
  }

  function fillSelection(direction: 'down' | 'right' | 'up' | 'left'): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择填充区域';
    const rect = selectionRect(sel);
    const entries: CellChangeEntry[] = [];
    const vertical = direction === 'down' || direction === 'up';
    if (vertical ? rect.bottom - rect.top < 1 : rect.right - rect.left < 1) {
      return '请选择包含源单元格的至少两行或两列';
    }
    const sourceViewRow = direction === 'down' ? rect.top : rect.bottom;
    const sourceCol = direction === 'right' ? rect.left : rect.right;
    for (let y = rect.top; y <= rect.bottom; y += 1) {
      if (vertical && (direction === 'down' ? y === rect.top : y === rect.bottom)) continue;
      const modelRow = modelRowAt(sheet, y);
      if (modelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        if (!vertical && (direction === 'right' ? col === rect.left : col === rect.right)) continue;
        const srcRow = modelRowAt(sheet, sourceViewRow);
        const srcCol = vertical ? col : sourceCol;
        if (srcRow < 0) continue;
        const source = cloneCell(getCell(sheet, srcRow, srcCol));
        if (!source) continue;
        let after: CellModel = { ...source };
        if (source.f) {
          after.f = offsetFormula(source.f, modelRow - srcRow, col - srcCol);
        }
        const before = getCell(sheet, modelRow, col);
        if (cellsEqual(before, after)) continue;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      }
      if (!vertical) break;
    }
    if (!entries.length) return null;
    commitEntries(entries, '填充');
    return null;
  }

  /**
   * Excel 式双击填充柄：把选区内容按重复模式向下填到 lastViewRow（通常是相邻列数据的末尾）。
   * 与「填充向下」共用复制 + 公式相对平移的逻辑，但目标行由相邻列数据决定。
   */
  function autoFillDown(lastViewRow: number): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择填充区域';
    if (sel.kind === 'column' || sel.kind === 'row' || sel.kind === 'all') return null;
    const rect = selectionRect(sel);
    if (lastViewRow <= rect.bottom) return null;
    const height = rect.bottom - rect.top + 1;
    const entries: CellChangeEntry[] = [];
    for (let y = rect.bottom + 1; y <= lastViewRow; y += 1) {
      const modelRow = modelRowAt(sheet, y);
      if (modelRow < 0) break;
      // 多行源区域向下填充时循环使用源区域里的行
      const srcViewRow = rect.top + ((y - rect.top) % height);
      const srcModelRow = modelRowAt(sheet, srcViewRow);
      if (srcModelRow < 0) continue;
      for (let col = rect.left; col <= rect.right; col += 1) {
        const source = cloneCell(getCell(sheet, srcModelRow, col));
        if (!source) continue;
        const after: CellModel = { ...source };
        if (source.f) after.f = offsetFormula(source.f, modelRow - srcModelRow, 0);
        const before = getCell(sheet, modelRow, col);
        if (cellsEqual(before, after)) continue;
        entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
      }
    }
    if (!entries.length) return null;
    commitEntries(entries, '自动填充');
    return null;
  }

  function fillSeries(step: number): string | null {
    const guard = requireEditable();
    if (guard) return guard;
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return '请先选择序列区域';
    const rect = selectionRect(sel);
    const vertical = rect.bottom - rect.top >= rect.right - rect.left;
    const count = vertical ? rect.bottom - rect.top + 1 : rect.right - rect.left + 1;
    if (count < 2) return '请选择至少两个单元格';
    const firstCell = getCell(sheet, modelRowAt(sheet, rect.top), rect.left);
    const first = firstCell?.t === 'n' && typeof firstCell.v === 'number' ? firstCell.v : 0;
    const secondCell = vertical
      ? getCell(sheet, modelRowAt(sheet, rect.top + 1), rect.left)
      : getCell(sheet, modelRowAt(sheet, rect.top), rect.left + 1);
    const second = secondCell?.t === 'n' && typeof secondCell.v === 'number' ? secondCell.v : first + step;
    const delta = Number.isFinite(step) && step !== 0 ? step : second - first;
    const entries: CellChangeEntry[] = [];
    for (let k = 0; k < count; k += 1) {
      const viewRow = vertical ? rect.top + k : rect.top;
      const col = vertical ? rect.left : rect.left + k;
      const modelRow = modelRowAt(sheet, viewRow);
      if (modelRow < 0) continue;
      const before = getCell(sheet, modelRow, col);
      const value = first + delta * k;
      const after: CellModel = { v: value, t: 'n', w: String(value), s: before?.s, z: before?.z };
      if (cellsEqual(before, after)) continue;
      entries.push({ sheetId: sheet.id, row: modelRow, col, before, after });
    }
    if (!entries.length) return null;
    commitEntries(entries, '填充序列');
    return null;
  }

  function afterSave(targetPath: string, savedBytes: Uint8Array | null, savedAsXlsx: boolean): void {
    const wb = workbook.value;
    if (!wb) return;
    wb.filePath = targetPath;
    wb.fileName = fileNameOf(targetPath);
    wb.isUntitled = false;
    wb.sheetListChanged = false;
    if (savedAsXlsx) {
      wb.format = 'xlsx';
      wb.encoding = undefined;
      wb.delimiter = undefined;
      wb.lineEnding = undefined;
      wb.bom = undefined;
      wb.endsWithNewline = undefined;
      wb.lossyFeatures = [];
      sourceBytes.value = savedBytes;
    }
    for (const sheet of wb.sheets) {
      sheet.structural = false;
      sheet.isNew = false;
      sheet.mergesChanged = false;
      sheet.stateChanged = false;
      sheet.protectionChanged = false;
      sheet.originalName = sheet.name;
    }
    wb.removedSheets = [];
    history.clear();
    clearTracking();
    syncHistory();
    dirty.value = false;
    syncActiveTab();
    captureActiveSnapshot();
    bumpRender();
    void addRecent(targetPath).then((list) => {
      recentFiles.value = list;
    });
  }

  /** .xls 原位保存后更新文档状态（BIFF8 为整本重建，样式/保护等会丢失，保存前已提示） */
  function afterSaveXls(targetPath: string, savedBytes: Uint8Array): void {
    const wb = workbook.value;
    if (!wb) return;
    wb.filePath = targetPath;
    wb.fileName = fileNameOf(targetPath);
    wb.isUntitled = false;
    wb.format = 'xls';
    wb.encoding = undefined;
    wb.delimiter = undefined;
    wb.lineEnding = undefined;
    wb.bom = undefined;
    wb.endsWithNewline = undefined;
    wb.lossyFeatures = [];
    wb.sheetListChanged = false;
    sourceBytes.value = savedBytes;
    for (const sheet of wb.sheets) {
      sheet.structural = false;
      sheet.isNew = false;
      sheet.mergesChanged = false;
      sheet.stateChanged = false;
      sheet.protectionChanged = false;
      sheet.protection = null;
      sheet.originalName = sheet.name;
    }
    wb.removedSheets = [];
    history.clear();
    clearTracking();
    syncHistory();
    dirty.value = false;
    syncActiveTab();
    captureActiveSnapshot();
    bumpRender();
    void addRecent(targetPath).then((list) => {
      recentFiles.value = list;
    });
  }

  function saveAsFormatOf(path: string, wb: WorkbookModel): 'xlsx' | 'xls' | 'csv' | 'tsv' {
    const ext = path.split('.').pop()?.toLowerCase();
    if (ext === 'xlsx' || ext === 'xls' || ext === 'csv' || ext === 'tsv') return ext;
    if (wb.format === 'xls') return 'xls';
    if (wb.format === 'csv') return 'csv';
    if (wb.format === 'tsv') return 'tsv';
    return 'xlsx';
  }

  /** 另存为 CSV/TSV 后，把当前文档切换为对应分隔符文件（仅适用于原本就是分隔符格式或同族转换） */
  function afterSaveDelimited(
    targetPath: string,
    format: 'csv' | 'tsv',
    bytes: Uint8Array,
    encoding: string,
    bom: boolean,
  ): void {
    const wb = workbook.value;
    if (!wb) return;
    wb.filePath = targetPath;
    wb.fileName = fileNameOf(targetPath);
    wb.isUntitled = false;
    wb.format = format;
    wb.encoding = encoding;
    wb.delimiter = format === 'tsv' ? '\t' : ',';
    wb.lineEnding = wb.lineEnding ?? '\n';
    wb.bom = bom;
    wb.endsWithNewline = wb.endsWithNewline ?? false;
    wb.sheetListChanged = false;
    wb.lossyFeatures = [];
    sourceBytes.value = bytes;
    for (const sheet of wb.sheets) {
      sheet.structural = false;
      sheet.isNew = false;
      sheet.mergesChanged = false;
      sheet.stateChanged = false;
      sheet.protectionChanged = false;
      sheet.originalName = sheet.name;
    }
    wb.removedSheets = [];
    history.clear();
    clearTracking();
    syncHistory();
    dirty.value = false;
    syncActiveTab();
    captureActiveSnapshot();
    bumpRender();
    void addRecent(targetPath).then((list) => {
      recentFiles.value = list;
    });
  }

  async function saveToPath(targetInput: string, backup = true): Promise<SaveResult> {
    const wb = workbook.value;
    if (!wb) throw new Error('没有打开的文件');
    if (saving.value) throw new Error('正在保存，请稍候');
    const targetFormat = saveAsFormatOf(targetInput, wb);
    const target = ensureExtension(targetInput, targetFormat);
    saving.value = true;
    loadingText.value = '正在保存…';
    try {
      let bytes: Uint8Array;
      let result: SaveResult;
      if (targetFormat === 'xlsx') {
        loadingText.value = '正在生成 xlsx…';
        const converting = wb.format !== 'xlsx';
        const request = buildSaveXlsxRequest(
          wb,
          converting ? null : sourceBytes.value,
          [...dirtyKeys.values()],
          [...dirtyDimensions.values()],
          [...dirtyStyles.values()],
          converting,
        );
        const buffer = await saveXlsxWorkbook(request);
        bytes = new Uint8Array(buffer);
        loadingText.value = '正在写入文件…';
        result = await saveFileBytes(target, bytes, 'binary', backup);
        afterSave(target, bytes, true);
      } else if (targetFormat === 'xls') {
        loadingText.value = '正在生成 xls…';
        const wasXls = wb.format === 'xls';
        bytes = exportWorkbookAsXls(wb);
        loadingText.value = '正在写入文件…';
        result = await saveFileBytes(target, bytes, 'binary', backup);
        if (wasXls || wb.isUntitled) {
          // 旧版 .xls 保存后继续编辑同一个文件；未保存文档首次保存时也就地转为 xls
          // 从已存在的 xlsx/csv/tsv 导出为 xls 时保持当前文档不变
          afterSaveXls(target, bytes);
        }
      } else {
        loadingText.value = '正在生成文本…';
        const converting = wb.format === 'xlsx' || wb.format === 'xls';
        const encoding = converting ? 'utf-8' : (wb.encoding ?? 'utf-8');
        const bom = converting ? true : (wb.bom ?? false);
        const text = serializeDelimited(wb, targetFormat);
        bytes = new TextEncoder().encode(bom ? `\uFEFF${text}` : text);
        loadingText.value = '正在写入文件…';
        result = await saveFileBytes(target, bytes, encoding, backup);
        if (!converting) afterSaveDelimited(target, targetFormat, bytes, encoding, bom);
      }
      return result;
    } finally {
      saving.value = false;
      loadingText.value = '';
    }
  }

  async function saveInPlace(backup = true): Promise<SaveResult> {
    const wb = workbook.value;
    if (!wb) throw new Error('没有打开的文件');
    if (wb.isUntitled || !wb.filePath) throw new Error('请先另存为');
    return saveToPath(wb.filePath, backup);
  }

  function find(query: string, backwards = false): { row: number; col: number } | null {
    const sheet = activeSheet.value;
    if (!sheet || !query) return null;
    const rows = sheet.view.viewRows;
    const viewRowCount = rows ? rows.length : Math.max(1, sheet.maxRow + 1);
    const colCount = Math.max(1, sheet.maxCol + 1);
    if (viewRowCount <= 0) return null;
    const total = viewRowCount * colCount;
    const q = query.toLowerCase();
    let start = 0;
    if (selection.value) start = selection.value.y1 * colCount + selection.value.x1 + (backwards ? -1 : 1);
    for (let k = 0; k < total; k += 1) {
      const offset = backwards ? -k : k;
      const idx = ((start + offset) % total + total) % total;
      const vy = Math.floor(idx / colCount);
      const col = idx % colCount;
      const modelRow = rows ? rows[vy] : vy;
      if (modelRow < 0) continue;
      const cell = getCell(sheet, modelRow, col);
      const text = showFormulas.value && cell?.f ? `=${cell.f}` : displayForCell(cell);
      if (text.toLowerCase().includes(q)) {
        const found = { row: vy, col };
        selection.value = { x1: col, y1: vy, x2: col, y2: vy, kind: 'cell' };
        pendingFocus.value = { row: vy, col, seq: (pendingFocus.value?.seq ?? 0) + 1 };
        findHit.value = { row: vy, col, seq: (findHit.value?.seq ?? 0) + 1 };
        return found;
      }
    }
    return null;
  }

  function clearFindHit(): void {
    const hit = findHit.value;
    findHit.value = null;
    // 关闭查找时，如果当前选区仍是查找命中的单元格，一并取消选中效果
    const sel = selection.value;
    if (
      hit &&
      sel &&
      sel.x1 === hit.col &&
      sel.x2 === hit.col &&
      sel.y1 === hit.row &&
      sel.y2 === hit.row
    ) {
      selection.value = null;
      pendingFocus.value = null;
    }
  }

  function setStyleTruncated(value: boolean): void {
    styleTruncated.value = value;
  }

  function selectionDetails() {
    const sheet = activeSheet.value;
    const sel = selection.value;
    if (!sheet || !sel) return null;
    const modelRow = modelRowAt(sheet, sel.y1);
    const cell = modelRow >= 0 ? getCell(sheet, modelRow, sel.x1) : null;
    return {
      viewAddress: cellName(sel.y1, sel.x1),
      modelAddress: modelRow >= 0 ? cellName(modelRow, sel.x1) : '',
      modelRow,
      col: sel.x1,
      display: displayForCell(cell),
      raw: rawValueText(cell),
      formula: cell?.f ?? '',
      type: cell?.t ?? 's',
      numberFormat: cell?.z ?? '',
      numberValue: cell?.t === 'n' && typeof cell.v === 'number' ? cell.v : null,
      isDate: isDateFormat(cell?.z),
      sheetName: sheet.name,
      rows: Math.max(0, sheet.maxRow + 1),
      cols: Math.max(0, sheet.maxCol + 1),
    };
  }

  function buildCurrentView() {
    const sheet = activeSheet.value;
    if (!sheet) return null;
    return buildView(sheet, { showFormulas: showFormulas.value });
  }

  async function initRecent(): Promise<void> {
    recentFiles.value = await loadRecent();
  }

  async function forgetRecent(path: string): Promise<void> {
    recentFiles.value = await removeRecent(path);
  }

  async function backupsForCurrent(): Promise<BackupEntry[]> {
    const wb = workbook.value;
    if (!wb || !wb.filePath) return [];
    return listBackups(wb.filePath);
  }

  async function restoreBackupAndReload(id: string): Promise<void> {
    const wb = workbook.value;
    if (!wb || !wb.filePath) throw new Error('没有打开的文件');
    const path = wb.filePath;
    await restoreBackup(id);
    await replaceActiveWorkbook(path);
  }

  const saveInfo = computed(() => {
    const wb = workbook.value;
    return {
      format: (wb?.format ?? 'xlsx') as FileFormat,
      isXls: wb?.format === 'xls',
      isCsv: wb?.format === 'csv' || wb?.format === 'tsv',
      fileName: wb?.fileName ?? '',
      lossyFeatures: wb?.lossyFeatures ?? [],
      structuralCount: structuralSheetCount.value,
      dirtyCells: dirtyCellCount.value,
      dirty: dirty.value,
      protected: !!activeSheet.value?.protection,
    };
  });

  watch(
    [dirty, renderVersion, () => workbook.value?.fileName, () => workbook.value?.filePath],
    () => syncActiveTab(),
  );

  return {
    // state
    workbook,
    sourceBytes,
    dirty,
    loading,
    saving,
    loadingText,
    renderVersion,
    cellVersion,
    selection,
    showFormulas,
    zoom,
    showGridlines,
    formatDialogSeq,
    recentFiles,
    pendingFocus,
    lastError,
    styleTruncated,
    undoCount,
    redoCount,
    dirtyCellCount,
    dirtyDimensionCount,
    dialogRequest,
    formatPainter,
    clipboardState,
    docTabs,
    activeDocId,
    // computed
    activeSheet,
    activeSheetId,
    viewActive,
    isDelimited,
    canSheetOps,
    canStructureOps,
    isSheetProtected,
    canEdit,
    mergeInfo,
    wrapActive,
    activeStyle,
    selectionText,
    structuralSheetCount,
    hasLossyRisk,
    title,
    saveInfo,
    // documents
    newDocument,
    nextNewDocumentName,
    openWorkbook,
    closeDocument,
    closeAllDocuments,
    closeWorkbook,
    switchDocument,
    activateDocument,
    isDocumentDirty,
    dirtyDocumentIds,
    renameCurrentDocument,
    replaceActiveWorkbook,
    // actions
    setActiveSheet,
    setSelection,
    applyGridChanges,
    undo,
    redo,
    addSheet,
    renameSheet,
    deleteSheet,
    moveOrCopySheet,
    setSheetState,
    hideSheet,
    unhideSheet,
    visibleSheets,
    protectSheet,
    unprotectSheet,
    applySort,
    setHeaderRows,
    toggleHeaderRows,
    setFilters,
    addFilter,
    removeFilter,
    updateFilter,
    clearSort,
    clearView,
    quickFilterBySelection,
    toggleFormulas,
    toggleGridlines,
    toggleWrap,
    toggleWrapStyle,
    setSelectionAlignment,
    setSelectionNumberFormat,
    adjustSelectionDecimals,
    openDialog,
    closeDialog,
    setZoom,
    zoomIn,
    zoomOut,
    resetZoom,
    openFormatDialog,
    commitSelectionText,
    commitCellText,
    focusAddress,
    focusSelection,
    resizeColumn,
    resizeRow,
    selectedDimension,
    setSelectedRowHeight,
    setSelectedColWidth,
    insertRowAt,
    deleteRowAt,
    insertColAt,
    deleteColAt,
    mergeSelection,
    splitSelection,
    insertCellsAt,
    deleteCellsAt,
    // styles
    toggleStyleFacet,
    setFontSize,
    adjustFontSize,
    setFontName,
    setFontColor,
    setFillColor,
    setBorders,
    clearSelectionContent,
    clearSelectionFormats,
    clearSelectionAll,
    startFormatPainter,
    cancelFormatPainter,
    applyFormatPainter,
    isFormatPainterActive,
    applyStyleToSelection: applySelectionTransform,
    // clipboard / editing
    copySelection,
    cutSelection,
    pasteInternal,
    pasteText,
    pasteSpecial,
    writeClipboardText,
    readClipboardText,
    autoSum,
    fillSelection,
    autoFillDown,
    fillSeries,
    // saving
    saveToPath,
    saveInPlace,
    find,
    clearFindHit,
    findHit,
    setStyleTruncated,
    selectionDetails,
    buildCurrentView,
    initRecent,
    forgetRecent,
    backupsForCurrent,
    restoreBackupAndReload,
    suggestedSavePath,
    detectHeaderRows,
    refreshSheetView,
    cloneSheet,
    currentFormat: computed(() => workbook.value?.format ?? null),
  };
});