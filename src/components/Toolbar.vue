<script setup lang="ts">
import { computed, ref, watch } from 'vue';
import { NButton, NDropdown, useDialog, useMessage } from 'naive-ui';
import type { DropdownOption } from 'naive-ui';
import { useAppStore } from '../stores/app';
import { columnName } from '../lib/utils';
import SortDialog from './SortDialog.vue';
import FilterDialog from './FilterDialog.vue';
import SheetRenameDialog from './SheetRenameDialog.vue';
import SizeDialog from './SizeDialog.vue';
import FormatDialog from './FormatDialog.vue';

const emit = defineEmits<{
  open: [];
  save: [];
  'save-as': [];
  find: [];
  backup: [];
  about: [];
}>();

const store = useAppStore();
const dialog = useDialog();
const message = useMessage();

const showSort = ref(false);
const showFilter = ref(false);
const showRename = ref(false);
const renameSheetId = ref('');
const showSize = ref(false);
const showFormat = ref(false);
const sizeMode = ref<'row' | 'col'>('row');
const sizeInitial = ref(24);

watch(
  () => store.formatDialogSeq,
  () => {
    showFormat.value = true;
  },
);

const sheet = computed(() => store.activeSheet);
const canEdit = computed(() => !!store.workbook);
const canStructure = computed(() => store.canStructureOps);
const canSheet = computed(() => store.canSheetOps);
const hasRows = computed(() => !!sheet.value && sheet.value.maxRow >= 0);
const hasCols = computed(() => !!sheet.value && sheet.value.maxCol >= 0);
const filterCount = computed(() => {
  const current = sheet.value;
  if (!current) return 0;
  return current.view.filters.length;
});
const viewCount = computed(() => {
  const current = sheet.value;
  if (!current) return 0;
  return current.view.filters.length + (current.view.sort ? 1 : 0);
});
const rowRange = computed(() => {
  const sel = store.selection;
  if (!sel) return { top: 0, bottom: 0, count: 1 };
  const top = Math.min(sel.y1, sel.y2);
  const bottom = Math.max(sel.y1, sel.y2);
  return { top, bottom, count: bottom - top + 1 };
});
const colRange = computed(() => {
  const sel = store.selection;
  if (!sel) return { left: 0, right: 0, count: 1 };
  const left = Math.min(sel.x1, sel.x2);
  const right = Math.max(sel.x1, sel.x2);
  return { left, right, count: right - left + 1 };
});
const canSetSize = computed(
  () => canEdit.value && !!store.selection && !store.isDelimited && !store.loading,
);
const canFormatMenu = computed(() => canEdit.value && !!store.selection && !store.loading);

const formatOptions = computed<DropdownOption[]>(() => [
  { label: '设置单元格格式…（⌘1）', key: 'format' },
  { type: 'divider', key: 'd0' },
  {
    label: '水平对齐',
    key: 'align-h',
    children: [
      { label: '常规', key: 'align-h-general' },
      { label: '左对齐', key: 'align-h-left' },
      { label: '居中', key: 'align-h-center' },
      { label: '右对齐', key: 'align-h-right' },
    ],
  },
  {
    label: '垂直对齐',
    key: 'align-v',
    children: [
      { label: '常规', key: 'align-v-general' },
      { label: '顶端对齐', key: 'align-v-top' },
      { label: '垂直居中', key: 'align-v-middle' },
      { label: '底端对齐', key: 'align-v-bottom' },
    ],
  },
  { type: 'divider', key: 'd1' },
  { label: '合并单元格', key: 'merge', disabled: !store.mergeInfo.canMerge },
  { label: '拆分单元格', key: 'split', disabled: !store.mergeInfo.canSplit },
]);

const rowOptions = computed<DropdownOption[]>(() => [
  { label: `在上方插入 ${rowRange.value.count} 行`, key: 'insert-above', disabled: !canStructure.value },
  { label: `在下方插入 ${rowRange.value.count} 行`, key: 'insert-below', disabled: !canStructure.value },
  { type: 'divider', key: 'd1' },
  {
    label: `删除选中的 ${rowRange.value.count} 行`,
    key: 'delete-row',
    disabled: !canStructure.value || !hasRows.value,
  },
]);

const colOptions = computed<DropdownOption[]>(() => [
  { label: `在左侧插入 ${colRange.value.count} 列`, key: 'insert-left', disabled: !canStructure.value },
  { label: `在右侧插入 ${colRange.value.count} 列`, key: 'insert-right', disabled: !canStructure.value },
  { type: 'divider', key: 'd1' },
  {
    label: `删除选中的 ${colRange.value.count} 列`,
    key: 'delete-col',
    disabled: !canStructure.value || !hasCols.value,
  },
]);

const sheetOptions = computed<DropdownOption[]>(() => [
  { label: '新建工作表', key: 'add', disabled: !canSheet.value },
  { label: '重命名当前工作表', key: 'rename', disabled: !canSheet.value },
  { type: 'divider', key: 'd1' },
  {
    label: '删除当前工作表',
    key: 'delete',
    disabled: !canSheet.value || (store.workbook?.sheets.length ?? 0) <= 1,
  },
]);

function warnIfError(err: string | null): void {
  if (err) message.warning(err);
}

function confirmDeleteRow(): void {
  if (!canStructure.value || !hasRows.value) return;
  const { top, count } = rowRange.value;
  const content =
    count > 1
      ? `确定删除第 ${top + 1} 至 ${top + count} 行？这些行中的内容会被移除。`
      : `确定删除第 ${top + 1} 行？该行中的内容会被移除。`;
  dialog.warning({
    title: '删除行',
    content,
    positiveText: '删除',
    negativeText: '取消',
    onPositiveClick() {
      warnIfError(store.deleteRowAt(undefined));
    },
  });
}

function confirmDeleteCol(): void {
  if (!canStructure.value || !hasCols.value) return;
  const { left, right, count } = colRange.value;
  const content =
    count > 1
      ? `确定删除 ${columnName(left)} 至 ${columnName(right)} 列？这些列中的内容会被移除。`
      : `确定删除 ${columnName(left)} 列？该列中的内容会被移除。`;
  dialog.warning({
    title: '删除列',
    content,
    positiveText: '删除',
    negativeText: '取消',
    onPositiveClick() {
      warnIfError(store.deleteColAt(undefined));
    },
  });
}

function onRowSelect(key: string | number): void {
  switch (String(key)) {
    case 'insert-above':
      warnIfError(store.insertRowAt(undefined, 'above'));
      break;
    case 'insert-below':
      warnIfError(store.insertRowAt(undefined, 'below'));
      break;
    case 'delete-row':
      confirmDeleteRow();
      break;
    default:
      break;
  }
}

function onColSelect(key: string | number): void {
  switch (String(key)) {
    case 'insert-left':
      warnIfError(store.insertColAt(undefined, 'left'));
      break;
    case 'insert-right':
      warnIfError(store.insertColAt(undefined, 'right'));
      break;
    case 'delete-col':
      confirmDeleteCol();
      break;
    default:
      break;
  }
}

function onFormatSelect(key: string | number): void {
  const action = String(key);
  if (action === 'format') {
    showFormat.value = true;
    return;
  }
  if (action.startsWith('align-h-')) {
    const value = action.slice('align-h-'.length) as 'general' | 'left' | 'center' | 'right';
    warnIfError(store.setSelectionAlignment({ horizontal: value }));
    return;
  }
  if (action.startsWith('align-v-')) {
    const value = action.slice('align-v-'.length) as 'general' | 'top' | 'middle' | 'bottom';
    warnIfError(store.setSelectionAlignment({ vertical: value }));
    return;
  }
  if (action === 'split') {
    warnIfError(store.splitSelection());
    return;
  }
  if (action !== 'merge') return;
  const overwrites = store.mergeInfo.overwrites;
  if (overwrites > 0) {
    dialog.warning({
      title: '合并单元格',
      content: `选区左上角以外的 ${overwrites} 个单元格有内容，合并后只保留左上角的值。是否继续？`,
      positiveText: '合并',
      negativeText: '取消',
      onPositiveClick() {
        warnIfError(store.mergeSelection());
      },
    });
    return;
  }
  warnIfError(store.mergeSelection());
}

function onSheetSelect(key: string | number): void {
  switch (String(key)) {
    case 'add':
      warnIfError(store.addSheet());
      break;
    case 'rename':
      renameSheetId.value = store.activeSheetId;
      showRename.value = true;
      break;
    case 'delete': {
      const current = sheet.value;
      if (!current) return;
      dialog.warning({
        title: '删除工作表',
        content: `确定删除工作表「${current.name}」？其中的内容会一并移除。`,
        positiveText: '删除',
        negativeText: '取消',
        onPositiveClick() {
          warnIfError(store.deleteSheet(current.id));
        },
      });
      break;
    }
    default:
      break;
  }
}

function openSize(mode: 'row' | 'col'): void {
  if (!canSetSize.value) return;
  sizeMode.value = mode;
  sizeInitial.value = store.selectedDimension(mode) ?? (mode === 'row' ? 24 : 100);
  showSize.value = true;
}

function applySize(value: number): void {
  const err =
    sizeMode.value === 'row'
      ? store.setSelectedRowHeight(value)
      : store.setSelectedColWidth(value);
  warnIfError(err);
}
</script>

<template>
  <div class="toolbar ribbon">
    <div class="toolbar__brand ribbon__brand">
      <span class="toolbar__logo">表</span>
      <span class="toolbar__name">轻表</span>
    </div>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button size="small" title="打开文件 (⌘O)" @click="emit('open')">打开</n-button>
        <n-button
          size="small"
          type="primary"
          :disabled="!canEdit || store.saving"
          title="保存 (⌘S)"
          @click="emit('save')"
        >
          保存
        </n-button>
        <n-button
          size="small"
          :disabled="!canEdit || store.saving"
          title="另存为 (⇧⌘S)"
          @click="emit('save-as')"
        >
          另存为
        </n-button>
      </div>
      <div class="ribbon__label">文件</div>
    </section>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button
          size="small"
          quaternary
          :disabled="!canEdit || store.undoCount === 0"
          title="撤销 (⌘Z)"
          @click="store.undo()"
        >
          ↶ 撤销
        </n-button>
        <n-button
          size="small"
          quaternary
          :disabled="!canEdit || store.redoCount === 0"
          title="重做 (⇧⌘Z)"
          @click="store.redo()"
        >
          ↷ 重做
        </n-button>
        <n-button size="small" quaternary :disabled="!canEdit" title="查找 (⌘F)" @click="emit('find')">
          查找
        </n-button>
      </div>
      <div class="ribbon__label">编辑</div>
    </section>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button
          size="small"
          :type="store.showFormulas ? 'primary' : 'default'"
          :quaternary="!store.showFormulas"
          :disabled="!canEdit"
          title="切换显示公式与计算结果"
          @click="store.toggleFormulas()"
        >
          公式
        </n-button>
        <n-button
          size="small"
          :type="store.wrapActive ? 'primary' : 'default'"
          :quaternary="!store.wrapActive"
          :disabled="!canEdit || !store.selection"
          title="对选中单元格自动换行（默认关闭）"
          @click="store.toggleWrap()"
        >
          自动换行
        </n-button>
        <n-button
          size="small"
          :type="store.showGridlines ? 'primary' : 'default'"
          :quaternary="!store.showGridlines"
          :disabled="!canEdit"
          title="显示或隐藏网格线（默认显示）"
          @click="store.toggleGridlines()"
        >
          网格线
        </n-button>
        <n-dropdown
          trigger="click"
          :options="formatOptions"
          :disabled="!canFormatMenu"
          @select="onFormatSelect"
        >
          <n-button
            size="small"
            quaternary
            :disabled="!canFormatMenu"
            title="数字格式、对齐与合并（⌘1 打开格式对话框）"
          >
            格式 ▾
          </n-button>
        </n-dropdown>
      </div>
      <div class="ribbon__label">视图</div>
    </section>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button size="small" quaternary :disabled="!canEdit" @click="showSort = true">排序</n-button>
        <n-button size="small" quaternary :disabled="!canEdit" @click="showFilter = true">
          筛选<template v-if="filterCount">（{{ filterCount }}）</template>
        </n-button>
        <n-button
          size="small"
          quaternary
          :disabled="!canEdit || viewCount === 0"
          @click="store.clearView()"
        >
          清除视图<template v-if="viewCount">（{{ viewCount }}）</template>
        </n-button>
      </div>
      <div class="ribbon__label">数据</div>
    </section>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button size="small" quaternary :disabled="!canSetSize" title="设置选中行的行高" @click="openSize('row')">
          行高…
        </n-button>
        <n-button size="small" quaternary :disabled="!canSetSize" title="设置选中列的列宽" @click="openSize('col')">
          列宽…
        </n-button>
        <n-dropdown
          trigger="click"
          :options="rowOptions"
          :disabled="!canStructure"
          @select="onRowSelect"
        >
          <n-button size="small" quaternary :disabled="!canStructure">行操作 ▾</n-button>
        </n-dropdown>
        <n-dropdown
          trigger="click"
          :options="colOptions"
          :disabled="!canStructure"
          @select="onColSelect"
        >
          <n-button size="small" quaternary :disabled="!canStructure">列操作 ▾</n-button>
        </n-dropdown>
        <n-dropdown
          trigger="click"
          :options="sheetOptions"
          :disabled="!canSheet"
          @select="onSheetSelect"
        >
          <n-button size="small" quaternary :disabled="!canSheet">工作表 ▾</n-button>
        </n-dropdown>
      </div>
      <div class="ribbon__label">行列</div>
    </section>

    <section class="ribbon__group">
      <div class="ribbon__items">
        <n-button size="small" quaternary :disabled="!canEdit" @click="emit('backup')">历史备份</n-button>
        <n-button size="small" quaternary @click="emit('about')">关于</n-button>
      </div>
      <div class="ribbon__label">其他</div>
    </section>
  </div>

  <SortDialog v-model:show="showSort" />
  <FilterDialog v-model:show="showFilter" />
  <SheetRenameDialog v-model:show="showRename" :sheet-id="renameSheetId" />
  <SizeDialog v-model:show="showSize" :mode="sizeMode" :initial="sizeInitial" @apply="applySize" />
  <FormatDialog v-model:show="showFormat" />
</template>