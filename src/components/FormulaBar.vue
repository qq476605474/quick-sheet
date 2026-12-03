<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue';
import { useMessage } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { cellName } from '../lib/utils';

const store = useAppStore();
const message = useMessage();

const focused = ref(false);
const draft = ref('');
const addressFocused = ref(false);
const addressDraft = ref('');
const nameRef = ref<HTMLInputElement | null>(null);
const areaRef = ref<HTMLTextAreaElement | null>(null);
const editorHeight = ref(loadHeight());
const nameHeight = ref(loadNameHeight());
let suppressBlur = false;
let editTarget: { row: number; col: number } | null = null;
let baseline = '';
let dragStart: { y: number; height: number } | null = null;
let nameDragStart: { y: number; height: number } | null = null;

function clampHeight(value: number): number {
  return Math.min(240, Math.max(21, Math.round(value)));
}

function loadHeight(): number {
  if (typeof localStorage === 'undefined') return 21;
  const stored = Number(localStorage.getItem('qs.formulaEditorHeight'));
  if (Number.isFinite(stored) && stored > 0) return clampHeight(stored);
  // 兼容旧版：qs.formulaBarHeight 保存的是含上下内边距的总高度
  const legacy = Number(localStorage.getItem('qs.formulaBarHeight'));
  if (Number.isFinite(legacy) && legacy > 0) return clampHeight(legacy - 11);
  return 21;
}

function loadNameHeight(): number {
  if (typeof localStorage === 'undefined') return 21;
  const stored = Number(localStorage.getItem('qs.nameBoxHeight'));
  return Number.isFinite(stored) && stored > 0 ? clampHeight(stored) : 21;
}

const details = computed(() => {
  void store.cellVersion;
  void store.renderVersion;
  return store.selectionDetails();
});

const address = computed(() => {
  void store.renderVersion;
  return store.selectionText;
});

const content = computed(() => {
  const d = details.value;
  if (!d) return '';
  if (d.formula) return `=${d.formula}`;
  if (d.type === 'e') return d.display;
  if (d.type === 'n' && d.isDate) return d.display;
  return d.raw;
});

watch(
  content,
  (value) => {
    if (!focused.value) draft.value = value;
  },
  { immediate: true },
);

watch(
  address,
  (value) => {
    if (!addressFocused.value) addressDraft.value = value;
  },
  { immediate: true },
);

function beginEdit(): void {
  const sel = store.selection;
  if (!sel) return;
  if (store.isSheetProtected) {
    message.warning('工作表已保护，请先撤销工作表保护');
    return;
  }
  focused.value = true;
  editTarget = { row: sel.y1, col: sel.x1 };
  baseline = content.value;
}

function commit(): void {
  if (store.isSheetProtected) {
    focused.value = false;
    draft.value = content.value;
    return;
  }
  const target = editTarget;
  const next = draft.value;
  focused.value = false;
  if (!target || next === baseline) {
    draft.value = content.value;
    return;
  }
  suppressBlur = true;
  store.commitCellText(next, target.row, target.col);
  baseline = next;
  void nextTick(() => {
    suppressBlur = false;
    if (!focused.value) draft.value = content.value;
  });
}

function cancel(): void {
  focused.value = false;
  suppressBlur = true;
  draft.value = content.value;
  void nextTick(() => {
    suppressBlur = false;
  });
}

function insertAtCursor(text: string): void {
  const area = areaRef.value;
  if (!area || !focused.value) return;
  const start = area.selectionStart ?? draft.value.length;
  const end = area.selectionEnd ?? start;
  draft.value = `${draft.value.slice(0, start)}${text}${draft.value.slice(end)}`;
  void nextTick(() => {
    area.focus();
    area.selectionStart = area.selectionEnd = start + text.length;
  });
}

function onFormulaKeydown(event: KeyboardEvent): void {
  // Excel 用 Alt+Enter 在公式栏内换行；Shift+Enter 同样支持，便于不同习惯
  if (
    event.key === 'Enter' &&
    (event.altKey || event.shiftKey) &&
    !event.metaKey &&
    !event.ctrlKey
  ) {
    event.preventDefault();
    event.stopPropagation();
    insertAtCursor('\n');
    return;
  }
  if (event.key === 'Enter' && !event.shiftKey && !event.altKey && !event.metaKey && !event.ctrlKey) {
    event.preventDefault();
    event.stopPropagation();
    commit();
    (event.target as HTMLTextAreaElement).blur();
    return;
  }
  if (event.key === 'Escape') {
    event.preventDefault();
    event.stopPropagation();
    cancel();
    (event.target as HTMLTextAreaElement).blur();
  }
}

/** 网格里点选单元格时，把引用插入到公式栏当前光标处（Excel 式公式引用点选） */
function onInsertFormulaRef(event: Event): void {
  const text = (event as CustomEvent<string>).detail;
  if (!text || !focused.value) return;
  const area = areaRef.value;
  const start = area?.selectionStart ?? draft.value.length;
  const end = area?.selectionEnd ?? start;
  draft.value = `${draft.value.slice(0, start)}${text}${draft.value.slice(end)}`;
  void nextTick(() => {
    area?.focus();
    if (area) area.selectionStart = area.selectionEnd = start + text.length;
  });
}

function onFormulaBlur(): void {
  if (suppressBlur) return;
  commit();
}

function commitAddress(): void {
  const text = addressDraft.value.trim();
  if (!text) {
    addressDraft.value = address.value;
    return;
  }
  const error = store.focusAddress(text);
  if (error) {
    message.warning(error);
    return;
  }
  addressFocused.value = false;
  addressDraft.value = address.value;
}

function onAddressBlur(): void {
  addressFocused.value = false;
  addressDraft.value = address.value;
}

function startResize(event: PointerEvent): void {
  event.preventDefault();
  dragStart = { y: event.clientY, height: editorHeight.value };
  window.addEventListener('pointermove', onResizeMove);
  window.addEventListener('pointerup', stopResize, { once: true });
}

function onResizeMove(event: PointerEvent): void {
  if (!dragStart) return;
  editorHeight.value = clampHeight(dragStart.height + event.clientY - dragStart.y);
  try {
    localStorage.setItem('qs.formulaEditorHeight', String(editorHeight.value));
  } catch {
    // 忽略本地存储失败
  }
}

function stopResize(): void {
  dragStart = null;
  window.removeEventListener('pointermove', onResizeMove);
}

/** 名称框有独立的拖动高度，不随右侧公式编辑区一起拉伸 */
function startNameResize(event: PointerEvent): void {
  event.preventDefault();
  nameDragStart = { y: event.clientY, height: nameHeight.value };
  window.addEventListener('pointermove', onNameResizeMove);
  window.addEventListener('pointerup', stopNameResize, { once: true });
}

function onNameResizeMove(event: PointerEvent): void {
  if (!nameDragStart) return;
  nameHeight.value = clampHeight(nameDragStart.height + event.clientY - nameDragStart.y);
  try {
    localStorage.setItem('qs.nameBoxHeight', String(nameHeight.value));
  } catch {
    // 忽略本地存储失败
  }
}

function stopNameResize(): void {
  nameDragStart = null;
  window.removeEventListener('pointermove', onNameResizeMove);
}

function focusNameBox(): void {
  nameRef.value?.focus();
  nameRef.value?.select();
}

onMounted(() => {
  document.addEventListener('qs-focus-address', focusNameBox);
  document.addEventListener('qs-insert-formula-ref', onInsertFormulaRef as EventListener);
});

onBeforeUnmount(() => {
  document.removeEventListener('qs-focus-address', focusNameBox);
  document.removeEventListener('qs-insert-formula-ref', onInsertFormulaRef as EventListener);
  window.removeEventListener('pointermove', onResizeMove);
  window.removeEventListener('pointerup', stopResize);
  window.removeEventListener('pointermove', onNameResizeMove);
  window.removeEventListener('pointerup', stopNameResize);
});
</script>

<template>
  <div
    class="formula-bar"
    :style="{ height: `${Math.max(editorHeight, nameHeight) + 11}px` }"
  >
    <div class="formula-bar__name-area" :style="{ height: `${nameHeight}px` }">
      <input
        ref="nameRef"
        class="formula-bar__name"
        :value="addressDraft"
        spellcheck="false"
        placeholder="名称框"
        title="输入 A1、A1:C3、B:B、B:D、2:5 或“全选”后按回车跳转"
        @focus="addressFocused = true"
        @input="addressDraft = ($event.target as HTMLInputElement).value"
        @keydown.enter.stop.prevent="commitAddress"
        @keydown.esc.stop.prevent="onAddressBlur"
        @blur="onAddressBlur"
      />
      <div
        class="formula-bar__name-resizer"
        title="上下拖动调整名称框高度"
        @pointerdown="startNameResize"
      >
        <span />
      </div>
    </div>
    <div class="formula-bar__editor" :style="{ height: `${editorHeight}px` }">
      <span class="formula-bar__fx" title="编辑当前单元格内容">fx</span>
      <textarea
        ref="areaRef"
        class="formula-bar__input"
        :value="draft"
        spellcheck="false"
        :placeholder="store.isSheetProtected ? '工作表已保护，无法编辑' : details ? '' : '选择单元格以查看完整内容'"
        :title="store.isSheetProtected ? '工作表已保护' : details ? '回车提交，Esc 取消；Alt+Enter 换行' : ''"
        @focus="beginEdit"
        @input="draft = ($event.target as HTMLTextAreaElement).value"
        @keydown="onFormulaKeydown"
        @blur="onFormulaBlur"
      />
      <div class="formula-bar__resizer" title="上下拖动调整公式栏高度" @pointerdown="startResize">
        <span />
      </div>
    </div>
  </div>
</template>