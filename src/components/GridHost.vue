<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue';
import jspreadsheet from 'jspreadsheet-ce';
import { useMessage } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { buildView, modelRowAt } from '../lib/model/view';
import { displayForCell } from '../lib/format';
import { getCell } from '../lib/model/workbook';
import { cellName } from '../lib/utils';
import { viewRowCount } from '../lib/selection';
import type { SheetModel } from '../lib/types';

const store = useAppStore();
const message = useMessage();
const wrapRef = ref<HTMLDivElement | null>(null);
const hostRef = ref<HTMLDivElement | null>(null);
const overlay = ref<string[]>([]);
let instance: any = null;
let suppress = false;
let mounted = false;
let rebuilding = false;
let rebuildToken = 0;
let lastZoomWheel = 0;
let headerAnchor: { kind: 'column' | 'row'; index: number } | null = null;
let preservedMenuSelection: NonNullable<typeof store.selection> | null = null;
let painterAnchor: { row: number; col: number } | null = null;
let formulaPick: {
  mode: 'cell' | 'bar';
  editor: HTMLInputElement | HTMLTextAreaElement;
  anchor: { row: number; col: number };
  end: { row: number; col: number };
} | null = null;
let outsideRows = 0;
let outsideCols = 0;
let renderedExtraCols = 0;
let markScheduled = false;
let scrollEl: HTMLElement | null = null;
let lazyScrollEnabled = false;
let lazyScrollState: {
  first: number;
  last: number;
  atTop: boolean;
  atBottom: boolean;
} | null = null;
let resizeObserver: ResizeObserver | null = null;
let resizeTimer = 0;
let lastViewportWidth = 0;

/** 在已使用区域之外预显示的空白行列数，可直接编辑，保存时再纳入表格 */
const EXTRA_ROWS = 50;
/** 额外列至少保留 20 列；宽屏下还会继续补足，避免右侧出现大片空白 */
const EXTRA_COLS = 20;
/** jss 行号列宽度（含边框），用于估算表格总宽 */
const ROW_HEADER_WIDTH = 58;
const SCROLLBAR_WIDTH = 12;
const DEFAULT_COL_WIDTH = 100;
const MAX_EXTRA_COLS = 200;

interface MenuItem {
  key?: string;
  label?: string;
  shortcut?: string;
  divider?: boolean;
  disabled?: boolean;
}

interface MenuState {
  show: boolean;
  x: number;
  y: number;
  role: 'cell' | 'column' | 'row';
  viewRow: number;
  col: number;
}

const menu = ref<MenuState>({
  show: false,
  x: 0,
  y: 0,
  role: 'cell',
  viewRow: 0,
  col: 0,
});

const emptyResult = computed(() => overlay.value.includes('没有匹配的行'));

interface RawChange {
  x: string | number;
  y: string | number;
  value: unknown;
}

function normalizeStyles(styles: Record<string, string>): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [key, value] of Object.entries(styles)) {
    out[key] = value.endsWith(';') ? value : `${value};`;
  }
  return out;
}

function detachScroll(): void {
  scrollEl?.removeEventListener('scroll', handleContentScroll);
  scrollEl = null;
  lazyScrollEnabled = false;
  lazyScrollState = null;
}

/**
 * jss 的懒加载窗口始终只有 100 行：滚到底部时补 30 行、顶部时补 30 行。
 * 但它在拼接窗口后会把 scrollTop 直接减/加一屏，造成“滚到底继续往下就跳回上面”的现象。
 * 这里记录滚动前是否在边界、窗口首尾行号；检测到窗口向前/向后扩展后，把滚动位置重新钉在边界，
 * 让懒加载表现成连续的滚动。
 */
function handleContentScroll(): void {
  scheduleMarkOutside();
  if (!lazyScrollEnabled || !scrollEl) return;
  const tbody = hostRef.value?.querySelector('.jss_content tbody');
  const rows = tbody?.children;
  if (!rows?.length) return;
  const first = Number((rows[0] as HTMLElement).dataset.y);
  const last = Number((rows[rows.length - 1] as HTMLElement).dataset.y);
  if (!Number.isFinite(first) || !Number.isFinite(last)) return;
  const maxTop = scrollEl.scrollHeight - scrollEl.clientHeight;
  const prev = lazyScrollState;
  if (prev && prev.atBottom && last > prev.last) {
    if (scrollEl.scrollTop < maxTop - 2) scrollEl.scrollTop = maxTop;
  } else if (prev && prev.atTop && first < prev.first) {
    if (scrollEl.scrollTop > 2) scrollEl.scrollTop = 0;
  }
  const top = scrollEl.scrollTop;
  lazyScrollState = {
    first,
    last,
    atTop: top <= 2,
    atBottom: top >= maxTop - 2,
  };
}

function destroyGrid(): void {
  detachScroll();
  const element = hostRef.value;
  if (!element) {
    instance = null;
    return;
  }
  try {
    jspreadsheet.destroy(element as any, true);
  } catch {
    // 忽略销毁失败，下面直接清空容器
  }
  element.innerHTML = '';
  instance = null;
}

/**
 * 给已使用区域之外的行列加暗色标记。
 * jss 只渲染可视区域，因此每次滚动后按当前 DOM 重新标记；进入使用区域后 class 自动移除。
 */
function markOutsideCells(): void {
  const element = hostRef.value;
  if (!element) return;
  element.querySelectorAll<HTMLTableCellElement>('tbody td[data-x]').forEach((td) => {
    const x = Number(td.dataset.x);
    const y = Number(td.dataset.y);
    td.classList.toggle('qs-outside', x >= outsideCols || y >= outsideRows);
  });
  element.querySelectorAll<HTMLTableCellElement>('thead td[data-x]').forEach((td) => {
    td.classList.toggle('qs-outside', Number(td.dataset.x) >= outsideCols);
  });
  element.querySelectorAll<HTMLTableCellElement>('tbody td.jss_row[data-y]').forEach((td) => {
    td.classList.toggle('qs-outside', Number(td.dataset.y) >= outsideRows);
  });
}

function scheduleMarkOutside(): void {
  if (markScheduled) return;
  markScheduled = true;
  window.requestAnimationFrame(() => {
    markScheduled = false;
    markOutsideCells();
    applyFindHit();
  });
}

/** 查找命中的单元格显示独立高亮；关闭查找后移除 */
function applyFindHit(): void {
  const element = hostRef.value;
  if (!element) return;
  element.querySelectorAll<HTMLElement>('td.qs-find-hit').forEach((td) => {
    td.classList.remove('qs-find-hit');
  });
  const hit = store.findHit;
  if (!hit) return;
  const td = element.querySelector<HTMLElement>(
    `tbody td[data-x="${hit.col}"][data-y="${hit.row}"]`,
  );
  td?.classList.add('qs-find-hit');
}

function handleSelection(
  _sheet: unknown,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
): void {
  if (rebuilding) return;
  if (![x1, y1, x2, y2].every((v) => typeof v === 'number' && Number.isFinite(v))) return;
  if (x1 < 0 || y1 < 0) return;
  // jspreadsheet 恢复选区时不带 kind；同一区域时保留整列/整行/全表的语义
  const prev = store.selection;
  const same =
    prev &&
    Math.min(prev.x1, prev.x2) === Math.min(x1, x2) &&
    Math.max(prev.x1, prev.x2) === Math.max(x1, x2) &&
    Math.min(prev.y1, prev.y2) === Math.min(y1, y2) &&
    Math.max(prev.y1, prev.y2) === Math.max(y1, y2);
  store.setSelection({ x1, y1, x2, y2, kind: same ? prev.kind : 'cell' });
}

function gridDims(): { rows: number; cols: number } {
  const sheet = store.activeSheet;
  return {
    rows: sheet ? Math.max(1, viewRowCount(sheet)) : 1,
    cols: sheet ? Math.max(1, sheet.maxCol + 1) : 1,
  };
}

function commitHeaderSelection(target: NonNullable<typeof store.selection>): void {
  store.setSelection(target);
  if (instance) {
    try {
      instance.updateSelectionFromCoords(target.x1, target.y1, target.x2, target.y2);
    } catch {
      // 超出视图范围时忽略
    }
  }
  store.setSelection(target);
}

function selectHeader(kind: 'column' | 'row', index: number, extend: boolean): void {
  const dims = gridDims();
  const anchor =
    extend && headerAnchor && headerAnchor.kind === kind ? headerAnchor.index : index;
  headerAnchor = { kind, index: anchor };
  const lo = Math.min(anchor, index);
  const hi = Math.max(anchor, index);
  if (kind === 'column') {
    commitHeaderSelection({
      x1: lo,
      y1: 0,
      x2: Math.min(hi, dims.cols - 1),
      y2: dims.rows - 1,
      kind: 'column',
    });
  } else {
    commitHeaderSelection({
      x1: 0,
      y1: lo,
      x2: dims.cols - 1,
      y2: Math.min(hi, dims.rows - 1),
      kind: 'row',
    });
  }
}

function selectAll(): void {
  const dims = gridDims();
  headerAnchor = null;
  commitHeaderSelection({
    x1: 0,
    y1: 0,
    x2: dims.cols - 1,
    y2: dims.rows - 1,
    kind: 'all',
  });
}

function isNearResizeEdge(event: MouseEvent, cell: HTMLElement, axis: 'x' | 'y'): boolean {
  const rect = cell.getBoundingClientRect();
  if (axis === 'x') return rect.right - event.clientX <= 6;
  return rect.bottom - event.clientY <= 6;
}

function cellAtPoint(clientX: number, clientY: number): { row: number; col: number; td: HTMLElement } | null {
  const element = document.elementFromPoint(clientX, clientY) as HTMLElement | null;
  const td = element?.closest('tbody td[data-x][data-y]') as HTMLElement | null;
  if (!td || !hostRef.value?.contains(td)) return null;
  const col = Number(td.dataset.x);
  const row = Number(td.dataset.y);
  if (!Number.isFinite(col) || !Number.isFinite(row)) return null;
  return { row, col, td };
}

/** 当前是否正在编辑以 = 开头的公式（网格编辑器或公式栏） */
function activeFormulaEditor(): {
  mode: 'cell' | 'bar';
  editor: HTMLInputElement | HTMLTextAreaElement;
} | null {
  const active = document.activeElement;
  if (active instanceof HTMLTextAreaElement && active.classList.contains('formula-bar__input')) {
    return active.value.trimStart().startsWith('=') ? { mode: 'bar', editor: active } : null;
  }
  if (
    (active instanceof HTMLInputElement || active instanceof HTMLTextAreaElement) &&
    active.parentElement?.tagName === 'TD' &&
    hostRef.value?.contains(active) &&
    active.value.trimStart().startsWith('=')
  ) {
    return { mode: 'cell', editor: active };
  }
  return null;
}

function visualSelection(
  start: { row: number; col: number },
  end: { row: number; col: number },
): void {
  const x1 = Math.min(start.col, end.col);
  const x2 = Math.max(start.col, end.col);
  const y1 = Math.min(start.row, end.row);
  const y2 = Math.max(start.row, end.row);
  store.setSelection({ x1, y1, x2, y2, kind: 'cell' });
  try {
    instance?.updateSelectionFromCoords(x1, y1, x2, y2);
  } catch {
    // 忽略
  }
}

/** 把视图坐标范围转换为模型坐标的 A1 / A1:B2 引用 */
function pickedReference(
  start: { row: number; col: number },
  end: { row: number; col: number },
): string {
  const sheet = store.activeSheet;
  const startRow = sheet ? modelRowAt(sheet, start.row) : start.row;
  const endRow = sheet ? modelRowAt(sheet, end.row) : end.row;
  const row1 = startRow < 0 ? start.row : startRow;
  const row2 = endRow < 0 ? end.row : endRow;
  const top = Math.min(row1, row2);
  const bottom = Math.max(row1, row2);
  const left = Math.min(start.col, end.col);
  const right = Math.max(start.col, end.col);
  const first = cellName(top, left);
  const last = cellName(bottom, right);
  return first === last ? first : `${first}:${last}`;
}

function insertIntoEditor(
  editor: HTMLInputElement | HTMLTextAreaElement,
  text: string,
): void {
  const value = editor.value;
  const start = editor.selectionStart ?? value.length;
  const end = editor.selectionEnd ?? start;
  editor.value = `${value.slice(0, start)}${text}${value.slice(end)}`;
  editor.dispatchEvent(new Event('input', { bubbles: true }));
  editor.focus();
  try {
    editor.setSelectionRange(start + text.length, start + text.length);
  } catch {
    // 某些输入类型不支持 setSelectionRange
  }
}

function onGridMouseMove(event: MouseEvent): void {
  if (!painterAnchor && !formulaPick) return;
  const cell = cellAtPoint(event.clientX, event.clientY);
  if (!cell) return;
  if (painterAnchor) {
    visualSelection(painterAnchor, { row: cell.row, col: cell.col });
    return;
  }
  if (formulaPick) {
    formulaPick.end = { row: cell.row, col: cell.col };
    visualSelection(formulaPick.anchor, formulaPick.end);
  }
}

function onGridMouseUp(): void {
  if (painterAnchor) {
    painterAnchor = null;
    const error = store.applyFormatPainter();
    if (error) message.warning(error);
    else message.success('已应用格式');
    return;
  }
  if (!formulaPick) return;
  const pick = formulaPick;
  formulaPick = null;
  if (!pick.editor.isConnected) return;
  const ref = pickedReference(pick.anchor, pick.end);
  if (pick.mode === 'bar') {
    document.dispatchEvent(new CustomEvent('qs-insert-formula-ref', { detail: ref }));
    pick.editor.focus();
  } else {
    insertIntoEditor(pick.editor, ref);
  }
}

function onGridMouseDownCapture(event: MouseEvent): void {
  if (event.button === 2) {
    // 右键：jspreadsheet 会在 mousedown 时把多格选区折叠成单击的单元格，
    // 导致右键菜单里的合并/取消合并/插入删除单元格全部置灰。这里在捕获阶段
    // 阻止事件继续传给 jss，并记住点击位置的原有选区，供 contextmenu 复用。
    const target = event.target as HTMLElement | null;
    const cell = target?.closest('tbody td[data-x][data-y]') as HTMLElement | null;
    if (cell) {
      const col = Number(cell.dataset.x);
      const row = Number(cell.dataset.y);
      const sel = store.selection;
      const rect = sel
        ? {
            left: Math.min(sel.x1, sel.x2),
            right: Math.max(sel.x1, sel.x2),
            top: Math.min(sel.y1, sel.y2),
            bottom: Math.max(sel.y1, sel.y2),
          }
        : null;
      const inSelection =
        !!sel &&
        !!rect &&
        col >= rect.left &&
        col <= rect.right &&
        row >= rect.top &&
        row <= rect.bottom;
      preservedMenuSelection = inSelection ? { ...sel } : null;
      if (inSelection) event.stopPropagation();
    }
    return;
  }
  if (event.button !== 0) return;
  const target = event.target as HTMLElement | null;
  if (!target) return;

  const selectAllCell = target.closest('.jss_selectall');
  if (selectAllCell) {
    event.preventDefault();
    event.stopPropagation();
    selectAll();
    return;
  }

  const headerCell = target.closest('thead td[data-x]') as HTMLElement | null;
  if (headerCell) {
    if (isNearResizeEdge(event, headerCell, 'x')) return;
    const col = Number(headerCell.dataset.x);
    if (!Number.isFinite(col)) return;
    event.preventDefault();
    event.stopPropagation();
    selectHeader('column', col, event.shiftKey || event.metaKey || event.ctrlKey);
    return;
  }

  const rowHeader = target.closest('td.jss_row[data-y]') as HTMLElement | null;
  if (rowHeader) {
    if (isNearResizeEdge(event, rowHeader, 'y')) return;
    const row = Number(rowHeader.dataset.y);
    if (!Number.isFinite(row)) return;
    event.preventDefault();
    event.stopPropagation();
    selectHeader('row', row, event.shiftKey || event.metaKey || event.ctrlKey);
    return;
  }

  const cell = target.closest('tbody td[data-x][data-y]') as HTMLElement | null;
  if (!cell) return;
  const col = Number(cell.dataset.x);
  const row = Number(cell.dataset.y);
  if (!Number.isFinite(col) || !Number.isFinite(row)) return;
  headerAnchor = null;

  if (store.formatPainter) {
    // 格式刷：按下时记录起点，拖动可扩展为整个区域，松开后再统一应用
    event.preventDefault();
    event.stopPropagation();
    painterAnchor = { row, col };
    visualSelection(painterAnchor, painterAnchor);
    return;
  }

  // Excel 式公式引用点选：编辑 "=" 公式时，点击/拖动其它单元格把引用插入编辑器，
  // 阻止默认行为可避免 jss 在 mousedown 时提交公式。
  const editing = activeFormulaEditor();
  if (editing) {
    const editingTd = editing.editor.parentElement;
    if (editing.mode === 'bar' || editingTd !== cell) {
      event.preventDefault();
      event.stopPropagation();
      formulaPick = {
        mode: editing.mode,
        editor: editing.editor,
        anchor: { row, col },
        end: { row, col },
      };
      visualSelection(formulaPick.anchor, formulaPick.end);
      return;
    }
  }
}

function handleAfterChanges(_sheet: unknown, changes: RawChange[]): void {
  if (suppress || !changes?.length) return;
  const normalized = changes
    .map((change) => ({
      row: Number(change.y),
      col: Number(change.x),
      value: change.value == null ? '' : String(change.value),
    }))
    .filter((change) => Number.isFinite(change.row) && Number.isFinite(change.col) && change.row >= 0 && change.col >= 0);
  if (!normalized.length) return;

  store.applyGridChanges(normalized);

  const sheet = store.activeSheet;
  if (!sheet || !instance) return;
  const updates = normalized.map((change) => {
    const modelRow = modelRowAt(sheet, change.row);
    const cell = modelRow >= 0 ? getCell(sheet, modelRow, change.col) : null;
    return { x: change.col, y: change.row, value: displayForCell(cell) };
  });
  suppress = true;
  try {
    instance.setValue(updates, true);
  } catch {
    // 显示归一化失败不影响模型
  }
  window.setTimeout(() => {
    suppress = false;
  }, 0);
}

function handleColumnResize(
  _sheet: unknown,
  colIndex: number | number[],
  newWidth: number | number[],
): void {
  if (suppress) return;
  const cols = Array.isArray(colIndex) ? colIndex : [colIndex];
  const widths = Array.isArray(newWidth) ? newWidth : [newWidth];
  cols.forEach((col, i) => {
    const px = parseFloat(String(widths[i] ?? widths[0]));
    if (Number.isFinite(px)) store.resizeColumn(Number(col), px);
  });
}

function handleRowResize(_sheet: unknown, rowIndex: number, newHeight: number): void {
  if (suppress) return;
  const px = parseFloat(String(newHeight));
  if (Number.isFinite(px)) store.resizeRow(Number(rowIndex), px);
}

function onZoomWheel(event: WheelEvent): void {
  if (!(event.metaKey || event.ctrlKey)) return;
  event.preventDefault();
  const now = performance.now();
  if (now - lastZoomWheel < 90) return;
  lastZoomWheel = now;
  if (event.deltaY === 0) return;
  if (event.deltaY < 0) store.zoomIn();
  else store.zoomOut();
}

function isTypingTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  const tag = target.tagName.toLowerCase();
  if (tag === 'input' || tag === 'textarea' || tag === 'select') return true;
  return target.isContentEditable;
}

function onDocumentCopy(event: ClipboardEvent): void {
  if (isTypingTarget(event.target)) return;
  if (!store.workbook || !store.selection) return;
  const error = store.copySelection(false);
  if (error) return;
  event.preventDefault();
  event.clipboardData?.setData('text/plain', store.readClipboardText() ?? '');
}

function onDocumentCut(event: ClipboardEvent): void {
  if (isTypingTarget(event.target)) return;
  if (!store.workbook || !store.selection) return;
  const error = store.cutSelection();
  if (error) return;
  event.preventDefault();
  event.clipboardData?.setData('text/plain', store.readClipboardText() ?? '');
}

function onDocumentPaste(event: ClipboardEvent): void {
  if (isTypingTarget(event.target)) return;
  if (!store.workbook || !store.selection) return;
  const text = event.clipboardData?.getData('text/plain') ?? '';
  if (!text) return;
  event.preventDefault();
  const internal = store.readClipboardText();
  const error =
    internal != null && internal === text ? store.pasteInternal() : store.pasteText(text);
  if (error) message.warning(error);
}

const menuRef = ref<HTMLDivElement | null>(null);

function closeMenu(): void {
  if (menu.value.show) menu.value = { ...menu.value, show: false };
}

function selectForMenu(kind: 'cell' | 'column' | 'row', viewRow: number, col: number): void {
  const dims = gridDims();
  if (kind === 'column') {
    headerAnchor = { kind: 'column', index: col };
    commitHeaderSelection({ x1: col, y1: 0, x2: col, y2: dims.rows - 1, kind: 'column' });
    return;
  }
  if (kind === 'row') {
    headerAnchor = { kind: 'row', index: viewRow };
    commitHeaderSelection({ x1: 0, y1: viewRow, x2: dims.cols - 1, y2: viewRow, kind: 'row' });
    return;
  }
  headerAnchor = null;
  const current = store.selection;
  const rect = current
    ? {
        left: Math.min(current.x1, current.x2),
        right: Math.max(current.x1, current.x2),
        top: Math.min(current.y1, current.y2),
        bottom: Math.max(current.y1, current.y2),
      }
    : null;
  if (
    !rect ||
    !current ||
    current.kind === 'column' ||
    current.kind === 'row' ||
    current.kind === 'all' ||
    col < rect.left ||
    col > rect.right ||
    viewRow < rect.top ||
    viewRow > rect.bottom
  ) {
    commitHeaderSelection({ x1: col, y1: viewRow, x2: col, y2: viewRow, kind: 'cell' });
  }
}

function onGridContextMenu(event: MouseEvent): void {
  const target = event.target as HTMLElement | null;
  if (!target || isTypingTarget(target)) return;
  event.preventDefault();
  event.stopPropagation();

  let role: MenuState['role'] = 'cell';
  let viewRow = 0;
  let col = 0;

  const allCell = target.closest('.jss_selectall');
  if (allCell) {
    selectAll();
    role = 'cell';
  } else {
    const headerCell = target.closest('thead td[data-x]') as HTMLElement | null;
    const rowHeader = target.closest('td.jss_row[data-y]') as HTMLElement | null;
    if (headerCell) {
      role = 'column';
      col = Number(headerCell.dataset.x);
    } else if (rowHeader) {
      role = 'row';
      viewRow = Number(rowHeader.dataset.y);
    } else {
      const cell = target.closest('tbody td[data-x][data-y]') as HTMLElement | null;
      if (!cell) return;
      role = 'cell';
      col = Number(cell.dataset.x);
      viewRow = Number(cell.dataset.y);
    }
    if (!Number.isFinite(col)) col = 0;
    if (!Number.isFinite(viewRow)) viewRow = 0;
    const preserved = role === 'cell' ? preservedMenuSelection : null;
    if (preserved) {
      // 右键落在原选区内：保持多格/合并区域选区，不折叠成单击单元格
      headerAnchor = null;
      store.setSelection(preserved);
      try {
        instance?.updateSelectionFromCoords(preserved.x1, preserved.y1, preserved.x2, preserved.y2);
      } catch {
        // 忽略
      }
    } else {
      selectForMenu(role, viewRow, col);
    }
  }
  preservedMenuSelection = null;

  const width = 236;
  const height = 360;
  const x = Math.max(4, Math.min(event.clientX, window.innerWidth - width - 4));
  const y = Math.max(4, Math.min(event.clientY, window.innerHeight - height - 4));
  menu.value = { show: true, x, y, role, viewRow, col };
  // 单元格菜单项较多，渲染后若底部溢出则整体上移
  void nextTick(() => {
    const el = menuRef.value;
    if (!el || !menu.value.show) return;
    const rect = el.getBoundingClientRect();
    if (rect.bottom > window.innerHeight - 4) {
      menu.value.y = Math.max(4, window.innerHeight - rect.height - 4);
    }
  });
}

const menuOptions = computed<MenuItem[]>(() => {
  const editable = store.canEdit;
  const structural = store.canStructureOps;
  const hasClip = store.clipboardState.hasData;
  const role = menu.value.role;
  const items: MenuItem[] = [
    { key: 'cut', label: '剪切', shortcut: '⌘X', disabled: !editable },
    { key: 'copy', label: '复制', shortcut: '⌘C' },
    { key: 'paste', label: '粘贴', shortcut: '⌘V', disabled: !editable || !hasClip },
    { key: 'paste-special', label: '选择性粘贴…', disabled: !editable || !hasClip },
    { divider: true },
  ];

  if (role === 'cell') {
    items.push(
      { key: 'insert-cells', label: '插入单元格…', disabled: !structural },
      { key: 'delete-cells', label: '删除单元格…', disabled: !structural },
      { divider: true },
      { key: 'cell-insert-above', label: '在上方插入行…', disabled: !structural },
      { key: 'cell-insert-below', label: '在下方插入行…', disabled: !structural },
      { key: 'cell-insert-left', label: '在左侧插入列…', disabled: !structural },
      { key: 'cell-insert-right', label: '在右侧插入列…', disabled: !structural },
      { key: 'cell-delete-row', label: '删除行…', disabled: !structural },
      { key: 'cell-delete-col', label: '删除列…', disabled: !structural },
      { divider: true },
      { key: 'clear-contents', label: '清除内容', disabled: !editable },
      {
        key: 'clear-formats',
        label: '清除格式',
        disabled: !editable,
      },
      { key: 'clear-all', label: '清除全部', disabled: !editable },
      { divider: true },
      {
        key: 'merge',
        label: '合并单元格',
        disabled: !editable || !store.mergeInfo.canMerge,
      },
      {
        key: 'split',
        label: '取消合并',
        disabled: !editable || !store.mergeInfo.canSplit,
      },
      { divider: true },
      { key: 'sort-asc', label: '升序' },
      { key: 'sort-desc', label: '降序' },
      { key: 'sort-custom', label: '自定义排序…' },
      { key: 'filter-quick', label: '按所选值筛选' },
      { key: 'filter-clear', label: '清除筛选', disabled: !store.viewActive },
      { divider: true },
      { key: 'format-cells', label: '设置单元格格式…', shortcut: '⌘1', disabled: !editable },
      { key: 'row-height', label: '行高…', disabled: !editable },
      { key: 'col-width', label: '列宽…', disabled: !editable },
    );
  } else if (role === 'column') {
    items.push(
      { key: 'insert-left', label: '在左侧插入列…', disabled: !structural },
      { key: 'insert-right', label: '在右侧插入列…', disabled: !structural },
      { key: 'delete-col', label: '删除选中列…', disabled: !structural },
      { divider: true },
      { key: 'clear-contents', label: '清除内容', disabled: !editable },
      { key: 'clear-formats', label: '清除格式', disabled: !editable },
      { divider: true },
      { key: 'sort-asc', label: '升序' },
      { key: 'sort-desc', label: '降序' },
      { key: 'sort-custom', label: '自定义排序…' },
      { key: 'filter-quick', label: '按所选值筛选' },
      { divider: true },
      { key: 'col-width', label: '列宽…', disabled: !editable },
      { key: 'format-cells', label: '设置单元格格式…', disabled: !editable },
    );
  } else {
    items.push(
      { key: 'insert-above', label: '在上方插入行…', disabled: !structural },
      { key: 'insert-below', label: '在下方插入行…', disabled: !structural },
      { key: 'delete-row', label: '删除选中行…', disabled: !structural },
      { divider: true },
      { key: 'clear-contents', label: '清除内容', disabled: !editable },
      { key: 'clear-formats', label: '清除格式', disabled: !editable },
      { divider: true },
      { key: 'row-height', label: '行高…', disabled: !editable },
      { key: 'format-cells', label: '设置单元格格式…', disabled: !editable },
    );
  }
  return items;
});

function onMenuSelect(item: MenuItem): void {
  if (!item.key || item.disabled) return;
  const { role, viewRow, col } = menu.value;
  const sel = store.selection;
  const cellRect = sel
    ? {
        top: Math.min(sel.y1, sel.y2),
        bottom: Math.max(sel.y1, sel.y2),
        left: Math.min(sel.x1, sel.x2),
        right: Math.max(sel.x1, sel.x2),
      }
    : { top: viewRow, bottom: viewRow, left: col, right: col };
  closeMenu();
  switch (item.key) {
    case 'cut': store.cutSelection(); break;
    case 'copy': store.copySelection(); break;
    case 'paste': {
      const error = store.pasteInternal();
      if (error) message.warning(error);
      break;
    }
    case 'paste-special': store.openDialog('paste-special'); break;
    case 'insert-cells': store.openDialog('insert-cells'); break;
    case 'delete-cells': store.openDialog('delete-cells'); break;
    case 'cell-insert-above':
      store.openDialog('insert-rows', { where: 'above', at: cellRect.top });
      break;
    case 'cell-insert-below':
      store.openDialog('insert-rows', { where: 'below', at: cellRect.bottom });
      break;
    case 'cell-insert-left':
      store.openDialog('insert-cols', { where: 'left', at: cellRect.left });
      break;
    case 'cell-insert-right':
      store.openDialog('insert-cols', { where: 'right', at: cellRect.right });
      break;
    case 'cell-delete-row':
      store.openDialog('delete-rows', {
        at: cellRect.top,
        count: cellRect.bottom - cellRect.top + 1,
      });
      break;
    case 'cell-delete-col':
      store.openDialog('delete-cols', {
        at: cellRect.left,
        count: cellRect.right - cellRect.left + 1,
      });
      break;
    case 'insert-left': store.openDialog('insert-cols', { where: 'left', at: col }); break;
    case 'insert-right': store.openDialog('insert-cols', { where: 'right', at: col }); break;
    case 'delete-col': store.openDialog('delete-cols', { at: col }); break;
    case 'insert-above': store.openDialog('insert-rows', { where: 'above', at: viewRow }); break;
    case 'insert-below': store.openDialog('insert-rows', { where: 'below', at: viewRow }); break;
    case 'delete-row': store.openDialog('delete-rows', { at: viewRow }); break;
    case 'clear-contents': store.clearSelectionContent(); break;
    case 'clear-formats': store.clearSelectionFormats(); break;
    case 'clear-all': store.clearSelectionAll(); break;
    case 'merge': store.mergeSelection(); break;
    case 'split': store.splitSelection(); break;
    case 'sort-asc':
      if (store.activeSheet) store.applySort(col, 'asc', store.activeSheet.view.headerRows);
      break;
    case 'sort-desc':
      if (store.activeSheet) store.applySort(col, 'desc', store.activeSheet.view.headerRows);
      break;
    case 'sort-custom': store.openDialog('sort'); break;
    case 'filter-quick': {
      const ok = store.quickFilterBySelection();
      if (!ok) message.warning('请先选择包含筛选值的单元格');
      break;
    }
    case 'filter-clear': store.setFilters([]); break;
    case 'format-cells': store.openFormatDialog(); break;
    case 'row-height':
      store.openDialog('size', { mode: 'row', initial: store.selectedDimension('row') ?? 24 });
      break;
    case 'col-width':
      store.openDialog('size', { mode: 'col', initial: store.selectedDimension('col') ?? 100 });
      break;
    default:
      break;
  }
  void role;
}

/** jspreadsheet 在点击网格外时会清掉选区高亮，这里按模型选区恢复，保持 Excel 的选中框 */
function restoreSelectionVisual(): void {
  if (!instance || !store.selection) return;
  const sel = store.selection;
  try {
    instance.updateSelectionFromCoords(sel.x1, sel.y1, sel.x2, sel.y2);
  } catch {
    // 选区超出当前视图时忽略
  }
}

function onDocumentMouseDown(event: MouseEvent): void {
  const target = event.target as Node | null;
  if (target && menuRef.value?.contains(target)) return;
  if (menu.value.show) closeMenu();
  if (target && wrapRef.value?.contains(target)) return;
  if (target && hostRef.value?.contains(target)) return;
  window.setTimeout(restoreSelectionVisual, 0);
}

function columnWidth(sheet: SheetModel, col: number): number {
  return Math.max(24, sheet.colWidths.get(col) ?? DEFAULT_COL_WIDTH);
}

/**
 * 额外空白列不只是固定的 20 列，还要铺满当前视口宽度。
 * 否则在 2K/4K 宽屏上，列数少的工作表右侧会出现整片白色空白。
 * 排序/筛选视图或大文件分页时不扩展，避免行/列映射失效。
 */
function extraColumnCount(view: ReturnType<typeof buildView>, sheet: SheetModel): number {
  if (view.hasView || view.rows > 20000) return 0;
  const wrapWidth = wrapRef.value?.clientWidth ?? 0;
  if (wrapWidth <= 0) return EXTRA_COLS;
  const available = wrapWidth / Math.max(0.25, store.zoom) - SCROLLBAR_WIDTH;
  let usedWidth = ROW_HEADER_WIDTH;
  for (let col = 0; col < view.cols; col += 1) usedWidth += columnWidth(sheet, col);
  const needed = Math.ceil(Math.max(0, available - usedWidth) / DEFAULT_COL_WIDTH);
  return Math.min(MAX_EXTRA_COLS, Math.max(EXTRA_COLS, needed));
}

function isEditingCell(): boolean {
  return !!hostRef.value?.querySelector('td input, td textarea');
}

/** 让预显示列数与当前宽度/缩放匹配；正在编辑单元格时不打断输入 */
function syncColumnsForViewport(): void {
  if (!mounted || !instance || rebuilding || isEditingCell()) return;
  const sheet = store.activeSheet;
  if (!sheet) return;
  const view = buildView(sheet, { showFormulas: store.showFormulas });
  if (extraColumnCount(view, sheet) === renderedExtraCols) return;
  const previousScroll = scrollEl
    ? { left: scrollEl.scrollLeft, top: scrollEl.scrollTop }
    : null;
  rebuild();
  if (!previousScroll) return;
  window.setTimeout(() => {
    if (!scrollEl) return;
    scrollEl.scrollLeft = previousScroll.left;
    scrollEl.scrollTop = previousScroll.top;
    scheduleMarkOutside();
  }, 0);
}

/** 窗口变宽后按需补列，避免右侧留白 */
function onGridResize(): void {
  if (!mounted || !instance || rebuilding) return;
  const width = wrapRef.value?.clientWidth ?? 0;
  // 只处理变宽：高度变化、出现滚动条等不会白白重建网格
  if (width <= lastViewportWidth) return;
  lastViewportWidth = width;
  window.clearTimeout(resizeTimer);
  resizeTimer = window.setTimeout(syncColumnsForViewport, 180);
}

function rebuild(): void {
  if (!mounted) return;
  const element = hostRef.value;
  if (!element) return;
  // jss 初始化/重绘时会派发一次 (0,0) 的 onselection，若不屏蔽会把选区打回 A1
  rebuilding = true;
  const token = ++rebuildToken;
  destroyGrid();
  const sheet = store.activeSheet;
  if (!sheet) {
    overlay.value = [];
    store.setStyleTruncated(false);
    rebuilding = false;
    return;
  }

  const view = buildView(sheet, { showFormulas: store.showFormulas });
  store.setStyleTruncated(view.stylesTruncated);

  const messages: string[] = [];
  if (view.emptyResult) messages.push('没有匹配的行');
  if (view.stylesTruncated) messages.push('样式单元格过多，已降级为纯值显示');
  if (view.rows > 20000) messages.push('大文件已启用分页显示（每页 500 行）');
  overlay.value = messages;

  // 已使用区域之外预显示空白行列，用户可直接点击编辑；有排序/筛选视图时不扩展，避免行映射失效
  const extraRows = view.hasView || view.rows > 20000 ? 0 : EXTRA_ROWS;
  const extraCols = extraColumnCount(view, sheet);
  renderedExtraCols = extraCols;
  const totalRows = view.rows + extraRows;
  const totalCols = view.cols + extraCols;
  outsideRows = view.rows;
  outsideCols = view.cols;

  const data = view.data.map((row) =>
    extraCols > 0 ? [...row, ...new Array(extraCols).fill('')] : row,
  );
  for (let i = 0; i < extraRows; i += 1) data.push(new Array(totalCols).fill(''));

  const columns = Array.from({ length: totalCols }, (_, col) => ({
    width: Math.max(24, sheet.colWidths.get(col) ?? 100),
    type: 'text' as const,
  }));

  const rows: Record<number, { height: number }> = {};
  if (view.viewRows) {
    view.viewRows.forEach((modelRow, y) => {
      const height = sheet.rowHeights.get(modelRow);
      if (height != null && y < view.rows) rows[y] = { height: Math.max(12, height) };
    });
  } else {
    for (const [row, height] of sheet.rowHeights) {
      if (row < view.rows) rows[row] = { height: Math.max(12, height) };
    }
  }

  const options = {
    // jspreadsheet 5 通过父级 config 派发事件，回调必须放在顶层
    onselection: handleSelection,
    onafterchanges: handleAfterChanges,
    onresizecolumn: handleColumnResize,
    onresizerow: handleRowResize,
    worksheets: [
      {
        data,
        columns,
        mergeCells: view.merges,
        style: normalizeStyles(view.styles),
        rows,
        minDimensions: [totalCols, Math.max(1, totalRows)],
        tableOverflow: true,
        tableHeight: '100%',
        tableWidth: '100%',
        lazyLoading: true,
        pagination: view.rows > 20000 ? 500 : undefined,
        defaultColWidth: 100,
        allowInsertRow: false,
        allowInsertColumn: false,
        allowDeleteRow: false,
        allowDeleteColumn: false,
        allowManualInsertRow: false,
        allowManualInsertColumn: false,
        allowRenameColumn: false,
        columnSorting: false,
        filters: false,
        parseFormulas: false,
        columnDrag: false,
        rowDrag: false,
        // CSV/TSV 也可拖拽调整行列尺寸（仅当前会话生效，保存为 csv 时不写入；
        // 另存为 xlsx 时会随完整模型写入）
        columnResize: !sheet.protection,
        rowResize: !sheet.protection,
        editable: !sheet.protection,
        search: false,
        toolbar: false,
        tabs: false,
      },
    ],
  };

  try {
    const sheets = jspreadsheet(element, options as any);
    instance = sheets?.[0] ?? null;
  } catch (err) {
    console.error('渲染表格失败', err);
    instance = null;
  }

  if (instance && store.selection) {
    const sel = store.selection;
    try {
      instance.updateSelectionFromCoords(sel.x1, sel.y1, sel.x2, sel.y2);
    } catch {
      // 选择区域超出范围时忽略
    }
  }
  // 等初始化期间的事件派发结束再恢复用户交互与选区，
  // 避免 pendingFocus 等延迟回调把“全选/多列选择”打回单个单元格
  window.setTimeout(() => {
    if (token === rebuildToken) {
      restoreSelectionVisual();
      applyFindHit();
      rebuilding = false;
    }
  }, 0);
  // jss 懒加载只渲染可视区域，滚动后补标记超出使用区域的暗色单元格；
  // 同时修正懒加载窗口切换时的滚动位置跳变
  scrollEl = element.querySelector<HTMLElement>('.jss_content');
  lazyScrollEnabled = view.rows > 100;
  lazyScrollState = null;
  scrollEl?.addEventListener('scroll', handleContentScroll, { passive: true });
  scheduleMarkOutside();
}

watch(
  () => store.renderVersion,
  () => {
    void nextTick(() => rebuild());
  },
);

watch(
  () => store.zoom,
  () => {
    // 缩放改变可视逻辑宽度：缩小补列，放大收回多余的预显示列
    void nextTick(() => syncColumnsForViewport());
  },
);

watch(
  () => store.findHit,
  (hit) => {
    if (!hit && !store.selection && instance) {
      try {
        instance.resetSelection();
      } catch {
        // 忽略
      }
    }
    void nextTick(() => window.requestAnimationFrame(applyFindHit));
  },
  { deep: true },
);

watch(
  () => store.pendingFocus,
  (focus) => {
    if (!focus || !instance) return;
    try {
      const pageSize = Number(instance.options?.pagination) || 0;
      if (pageSize > 0) instance.page(Math.floor(focus.row / pageSize));
      instance.updateSelectionFromCoords(focus.col, focus.row, focus.col, focus.row);
    } catch {
      // 忽略非关键的选择失败
    }
    // jss 的单格选择事件会把整列/整行/全表选择覆盖成 cell，这里恢复目标区域
    if (focus.selection) {
      const target = { ...focus.selection };
      setTimeout(() => {
        if (store.pendingFocus?.seq === focus.seq) store.setSelection(target);
      }, 0);
    }
  },
);

/**
 * 单元格编辑时按 Alt+Enter 换行。
 * jspreadsheet 默认只有开启 wordWrap 才用 textarea，且无 wrap 时 Alt+Enter 会直接提交；
 * 这里把正在编辑的 input 原地换成同样是编辑器子节点的 textarea（保留 onblur，提交逻辑不变），
 * 并在光标处插入换行，同时阻止 jss 的默认提交。
 */
function onGridKeyDownCapture(event: KeyboardEvent): void {
  const isEnter = event.key === 'Enter' || event.code === 'Enter';
  // Alt/Option+Enter 是 Excel 的换行键；同时接受 Shift+Enter，方便不同习惯
  if (!isEnter || (!event.altKey && !event.shiftKey)) return;
  const target = event.target as HTMLElement | null;
  if (!target || (target.tagName !== 'INPUT' && target.tagName !== 'TEXTAREA')) return;
  const td = target.parentElement;
  if (!td || td.tagName !== 'TD' || !wrapRef.value?.contains(td)) return;

  event.preventDefault();
  event.stopPropagation();

  if (target.tagName === 'TEXTAREA') {
    const area = target as HTMLTextAreaElement;
    const start = area.selectionStart ?? area.value.length;
    const end = area.selectionEnd ?? start;
    area.value = `${area.value.slice(0, start)}\n${area.value.slice(end)}`;
    area.dispatchEvent(new Event('input', { bubbles: true }));
    area.selectionStart = area.selectionEnd = start + 1;
    return;
  }

  const input = target as HTMLInputElement;
  const start = input.selectionStart ?? input.value.length;
  const end = input.selectionEnd ?? start;
  const area = document.createElement('textarea');
  area.className = input.className;
  area.value = `${input.value.slice(0, start)}\n${input.value.slice(end)}`;
  area.style.height = '100%';
  area.style.font = 'inherit';
  area.style.lineHeight = '1.3';
  area.style.whiteSpace = 'pre-wrap';
  area.style.resize = 'none';
  // 保留 jss 绑定的 blur 提交回调，然后解除原 input 的绑定，避免替换后重复触发
  area.onblur = input.onblur;
  input.onblur = null;
  input.replaceWith(area);
  area.focus();
  area.selectionStart = area.selectionEnd = start + 1;
}

function onDocumentKeyDown(event: KeyboardEvent): void {
  if (event.key !== 'Escape') return;
  if (menu.value.show) {
    closeMenu();
    return;
  }
  if (store.formatPainter) store.cancelFormatPainter();
}

onMounted(() => {
  mounted = true;
  wrapRef.value?.addEventListener('wheel', onZoomWheel, { passive: false });
  wrapRef.value?.addEventListener('mousedown', onGridMouseDownCapture, true);
  wrapRef.value?.addEventListener('contextmenu', onGridContextMenu, true);
  wrapRef.value?.addEventListener('keydown', onGridKeyDownCapture, true);
  document.addEventListener('mousedown', onDocumentMouseDown, true);
  document.addEventListener('mousemove', onGridMouseMove, true);
  document.addEventListener('mouseup', onGridMouseUp, true);
  document.addEventListener('copy', onDocumentCopy, true);
  document.addEventListener('cut', onDocumentCut, true);
  document.addEventListener('paste', onDocumentPaste, true);
  document.addEventListener('keydown', onDocumentKeyDown, true);
  if (typeof ResizeObserver !== 'undefined') {
    lastViewportWidth = wrapRef.value?.clientWidth ?? 0;
    resizeObserver = new ResizeObserver(onGridResize);
    if (wrapRef.value) resizeObserver.observe(wrapRef.value);
  }
  void nextTick(() => rebuild());
});

onBeforeUnmount(() => {
  mounted = false;
  window.clearTimeout(resizeTimer);
  resizeObserver?.disconnect();
  resizeObserver = null;
  wrapRef.value?.removeEventListener('wheel', onZoomWheel);
  wrapRef.value?.removeEventListener('mousedown', onGridMouseDownCapture, true);
  wrapRef.value?.removeEventListener('contextmenu', onGridContextMenu, true);
  wrapRef.value?.removeEventListener('keydown', onGridKeyDownCapture, true);
  document.removeEventListener('mousedown', onDocumentMouseDown, true);
  document.removeEventListener('mousemove', onGridMouseMove, true);
  document.removeEventListener('mouseup', onGridMouseUp, true);
  document.removeEventListener('copy', onDocumentCopy, true);
  document.removeEventListener('cut', onDocumentCut, true);
  document.removeEventListener('paste', onDocumentPaste, true);
  document.removeEventListener('keydown', onDocumentKeyDown, true);
  destroyGrid();
});
</script>

<template>
  <div
    ref="wrapRef"
    class="grid-host-wrap"
    style="position: relative; flex: 1; min-height: 0; display: flex; flex-direction: column"
  >
    <div
      ref="hostRef"
      class="grid-host"
      :class="{ 'grid-host--no-lines': !store.showGridlines, 'grid-host--painter': !!store.formatPainter }"
      :style="{ zoom: store.zoom }"
    />
    <div
      v-if="menu.show"
      ref="menuRef"
      class="grid-menu"
      :style="{ left: `${menu.x}px`, top: `${menu.y}px` }"
      @contextmenu.prevent
    >
      <template v-for="(item, index) in menuOptions" :key="item.key ?? `d${index}`">
        <div v-if="item.divider" class="grid-menu__divider" />
        <button
          v-else
          type="button"
          class="grid-menu__item"
          :disabled="item.disabled"
          @click="onMenuSelect(item)"
        >
          <span class="grid-menu__label">{{ item.label }}</span>
          <span v-if="item.shortcut" class="grid-menu__shortcut">{{ item.shortcut }}</span>
        </button>
      </template>
    </div>
    <div v-if="overlay.length" class="grid-overlay">
      <div class="grid-overlay__card" :class="{ 'grid-overlay__card--empty': emptyResult }">
        {{ overlay.join(' · ') }}
      </div>
    </div>
  </div>
</template>
<style scoped>
.grid-host--painter :deep(tbody td[data-x]) {
  cursor: copy;
}
.grid-host :deep(td.qs-find-hit) {
  background: #fff3b0 !important;
  box-shadow: inset 0 0 0 2px #e8a400;
}
.grid-menu {
  position: fixed;
  z-index: 2000;
  width: 220px;
  max-height: calc(100vh - 16px);
  overflow-y: auto;
  padding: 4px;
  border: 1px solid #d0d5dd;
  border-radius: 6px;
  background: #fff;
  box-shadow: 0 8px 24px rgba(15, 23, 42, 0.18);
  user-select: none;
}
.grid-menu__item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  width: 100%;
  height: 26px;
  padding: 0 8px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: #1f2937;
  font-size: 12px;
  text-align: left;
  cursor: pointer;
}
.grid-menu__item:hover:not(:disabled) {
  background: #e9f3ee;
}
.grid-menu__item:disabled {
  color: #a4abb2;
  cursor: default;
}
.grid-menu__shortcut {
  color: #8a929a;
  font-size: 11px;
}
.grid-menu__divider {
  height: 1px;
  margin: 4px 6px;
  background: #e5e7ea;
}
</style>
